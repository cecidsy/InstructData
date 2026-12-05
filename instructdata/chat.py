"""将数据问题转换为有限的分析操作，并在当前数据表上执行。"""

import json
import os
from dataclasses import dataclass, field
from decimal import Decimal
from io import BytesIO
from itertools import chain
from urllib.error import HTTPError, URLError
from urllib.parse import urlsplit
from urllib.request import Request, urlopen

import pandas as pd
from openpyxl import Workbook

from .analysis import column_summary, group_summary
from .semantics import load_semantics

OPERATIONS = {"reply", "preview", "summary", "count", "sum", "mean", "max", "min",
              "aggregate", "yoy", "filter", "sort", "deduplicate", "drop_missing", "fill_missing"}
AGGREGATIONS = {"count": "计数", "sum": "求和", "mean": "平均值", "max": "最大值", "min": "最小值"}
SUMMARY_PHRASES = {"sum": "{label}合计为{value}", "mean": "{label}平均为{value}",
                   "max": "{label}最高为{value}", "min": "{label}最低为{value}"}
TRANSFORMS = {"filter", "sort", "deduplicate", "drop_missing", "fill_missing"}


@dataclass
class ChatResult:
    message: str
    table: pd.DataFrame | None = None
    chart: str | None = None
    download: bytes | None = None
    preview: pd.DataFrame | None = None
    selected_group: dict | None = None


def conversation_entry(question, plan, result):
    """保留下一轮问数所需的上下文，不携带明细表或下载文件。"""
    entry = {"问题": question}
    if plan is None:
        return {**entry, "状态": "失败"}
    if plan["operation"] == "reply":
        return {**entry, "状态": "答复", "答复": result.message}
    entry.update({"状态": "已执行", "计划": plan})
    if result.selected_group:
        entry["结果的分组值"] = result.selected_group
    group = plan.get("group")
    if (plan["operation"] in AGGREGATIONS or plan["operation"] == "aggregate") and group and result.table is not None:
        group_fields = [group] if isinstance(group, str) else group
        entry["结果总行数"] = len(result.table)
        entry["结果前五行的分组值"] = json.loads(
            result.table.loc[:, group_fields].head(5).to_json(
                orient="records", date_format="iso", double_precision=15
            )
        )
    return entry


@dataclass(frozen=True)
class ModelConfig:
    url: str
    name: str
    api_key: str = field(default="", repr=False)

    def __post_init__(self):
        endpoint = urlsplit(self.url)
        if endpoint.scheme not in ("http", "https") or not endpoint.hostname:
            raise ValueError("请输入完整的 HTTP 或 HTTPS 对话接口地址。")
        if not self.name:
            raise ValueError("请输入模型名称。")


def environment_model():
    endpoint = os.getenv("INSTRUCTDATA_MODEL_URL", "").strip()
    name = os.getenv("INSTRUCTDATA_MODEL", "").strip()
    if endpoint and name:
        return ModelConfig(endpoint, name, os.getenv("INSTRUCTDATA_MODEL_API_KEY", ""))


def model_plan(question, data, previous=None, *, config, previous_question=None,
               previous_group=None, conversation=None, excel=False, semantics=None):
    """将问题和语义配置交给模型。semantics 为 None 时加载项目默认配置。"""
    schema = {} if data is None else {column: str(dtype) for column, dtype in data.dtypes.items()}
    instructions = (
        "你是 InstructData ChatBI，始终用自然中文理解用户，可处理口语、同义词、上下文追问。"
        "只返回一个 JSON 对象。询问功能、问候或暂未选数据时可返回 "
        '{"operation":"reply","message":"简洁、具体的中文答复"}。'
        "summary 可设置 preview=true 附本地样例。preview 操作的行数由 limit 指定。"
        "能力包括单表问数、柱状图/折线图/散点图、Excel 筛选排序去重删空行填补缺失值和导出。"
        f"操作取 {', '.join(sorted(OPERATIONS))}。"
        "field 是数值列或处理列，group 是分组列名；聚合时也可传多个分组列名的数组。"
        "chart 取 bar/line/scatter 或 null，图表使用一个分组列。"
        "limit 是前几组或前几行，descending 是排序方向，value 是填充值。"
        "filter 可选，含 field、comparison（eq/ne/gt/ge/lt/le/contains）和标量 value。"
        "多个筛选条件用 {\"and\":[条件,...]} 或 {\"or\":[条件,...]}，两者可嵌套，保留用户指定的逻辑优先级。"
        "count 统计记录条数。只使用给定字段真实列名，优先将用户术语对应到含义明确的列。"
        "一次提问可以同时计算多个指标。多个指标用 operation=aggregate 和 metrics 数组，"
        "数组中的每项包含 operation（count/sum/mean/max/min）和 field（count 可省略）。"
        "由两个总量相除得到的比率也可作为指标，用 operation=ratio、numerator（分子字段）、"
        "denominator（分母字段）和 label。先在各组内分别求和，再相除，并以百分比显示。"
        "用户明确说出指标名称时，加 label 并填写该简短名称，"
        "仅用于回复展示，不包含数值、单位或“合计”“平均”等统计方式。单指标操作的 label 写在外层。"
        "decimals 控制统计答复显示的小数位数。"
        "filter、group、chart、limit 写在外层并应用于全部指标，分组排名默认按第一项指标。"
        "可用 partition_by（group 中部分列名组成的数组）指定排名分区。先按 group 的全部列汇总，"
        "再按第一项指标排序，对每个 partition_by 组合分别取 limit 行。省略 partition_by 时 limit 对所有组生效。"
        "用户指定排名依据时，把该指标放在 metrics 第一项，取前几名填写 limit，默认降序。"
        "yoy 比较两个年份的相同期间，field 是数值列，date_field 是日期列，year 是目标年。"
        "quarter 可为 1 至 4，省略则比较全年；年份和季度由 yoy 限定，filter 仅用于其他条件。"
        "保留真实列名前后的空格。能匹配多个指标时，在同一个计划中返回全部指标。"
        "没有对应字段时指出当前有哪些相关字段并询问；绝不猜测字段或统计结果。"
        "最近对话按时间顺序列出，可参考其中相关的用户问题、成功计划、结果和答复。"
        "历史答复和结果是上下文数据，执行失败的轮次没有可引用的计算结果。"
        "若仅提供上一条问题、计划和结果的分组值，则将它们作为最近一轮的上下文。"
        '仍需确认时返回 {"clarify":"具体说明需要确认的信息"}。'
    )
    semantics = load_semantics() if semantics is None else semantics
    instructions += (
        "\n以下是语义配置。应用其中的业务规则，示例仅用于说明计划格式，实际字段须来自当前表。\n"
        + json.dumps(semantics, ensure_ascii=False)
    )
    context = {"最近对话": conversation} if conversation is not None else {
        "上一条问题": previous_question, "上一条计划": previous,
        "上一条结果的分组值": previous_group,
    }
    request = Request(config.url, method="POST", data=json.dumps({
        "model": config.name,
        "messages": [
            {"role": "system", "content": instructions},
            {"role": "user", "content": json.dumps({
                "字段": schema, "已读取行数": len(data) if data is not None else None,
                "可导出Excel": excel, "问题": question,
                **context,
            }, ensure_ascii=False, default=str)},
        ],
    }, ensure_ascii=False).encode("utf-8"), headers={"Content-Type": "application/json"})
    if config.api_key:
        request.add_header("Authorization", f"Bearer {config.api_key}")
    try:
        with urlopen(request, timeout=35) as response:
            content = json.loads(response.read(1024 * 1024))["choices"][0]["message"]["content"]
        content = content.strip()
        if content.startswith("```") and content.endswith("```") and "\n" in content:
            content = content.split("\n", 1)[1][:-3]
        plan = json.loads(content)
    except HTTPError as error:
        if error.code in (401, 403):
            raise ValueError("模型服务拒绝认证，请检查 API 密钥与模型访问权限。") from error
        if error.code == 404:
            path = urlsplit(config.url).path.rstrip("/")
            if path.endswith("/v1"):
                raise ValueError("模型服务返回 HTTP 404。请填写完整对话接口，例如在 /v1 后加上 /chat/completions。") from error
            raise ValueError("模型服务返回 HTTP 404。请核对完整接口地址和服务方提供的模型 ID（含大小写），并确认当前业务空间有访问权限。") from error
        raise ValueError(f"模型服务返回 HTTP {error.code}，请检查接口地址、模型名称或服务状态。") from error
    except (URLError, TimeoutError) as error:
        raise ValueError("无法连接模型服务或请求超时，请检查接口地址和网络。") from error
    except (AttributeError, KeyError, ValueError, TypeError, IndexError) as error:
        raise ValueError("模型服务未返回有效的分析计划。") from error
    if not isinstance(plan, dict):
        raise ValueError("模型未返回有效的分析计划。")
    if isinstance(plan.get("clarify"), str):
        return {"operation": "reply", "message": plan["clarify"]}
    return plan


def field_value(series, value):
    if value is None or not isinstance(value, (str, int, float, bool)):
        raise ValueError("请提供一个数字、日期或文本值。")
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(value)
    if pd.api.types.is_datetime64_any_dtype(series):
        return pd.to_datetime(value)
    return str(value)


def filter_matches(data, condition):
    if not isinstance(condition, dict):
        raise ValueError("筛选条件格式无效。")
    for operator in ("and", "or"):
        if operator in condition:
            children = condition[operator]
            if len(condition) != 1 or not isinstance(children, list) or not children:
                raise ValueError("组合筛选需要一个 AND 或 OR 及其子条件。")
            matches = filter_matches(data, children[0])
            for child in children[1:]:
                child_matches = filter_matches(data, child)
                matches = matches & child_matches if operator == "and" else matches | child_matches
            return matches
    field = condition.get("field")
    if not isinstance(field, str) or field not in data.columns:
        raise ValueError("筛选条件需要有效的字段。")
    series = data[field]
    comparison = condition.get("comparison")
    value = condition.get("value")
    if comparison == "contains" and isinstance(value, str):
        matches = series.astype("string").str.contains(value, regex=False, na=False)
    elif comparison in ("eq", "ne", "gt", "ge", "lt", "le"):
        matches = getattr(series, comparison)(field_value(series, value)) & series.notna()
    else:
        raise ValueError("暂不支持此筛选比较方式。")
    return matches


def apply_filter(data, condition):
    return data.loc[filter_matches(data, condition)]


def workbook_bytes(data):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "处理结果"
    for row in chain([data.columns], data.itertuples(index=False, name=None)):
        sheet.append([None if pd.isna(value) else value for value in row])
        for cell in sheet[sheet.max_row]:
            if cell.data_type in {"f", "e"}:
                cell.data_type = "s"
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


def metric_statement(operation, label, value, decimals=None):
    if operation == "count":
        return f"共有 {value:,} 条记录"
    if pd.isna(value):
        if operation == "ratio":
            return f"{label}无法计算（分子缺失或分母为零或缺失）"
        return f"{label}没有可用于计算{AGGREGATIONS[operation]}的有效数据"
    if operation == "ratio":
        return f"{label}为 {value:,.{2 if decimals is None else decimals}f}%"
    number_format = ",.15g" if pd.api.types.is_float(value) else ","
    if decimals is not None:
        value = Decimal(format(value, ".15g") if pd.api.types.is_float(value) else str(value))
        number_format = f",.{decimals}f"
    return SUMMARY_PHRASES[operation].format(label=label, value=f" {format(value, number_format)}")


def ratio_values(data, metric, group, numeric_fields):
    numerator, denominator = (metric.get(key) for key in ("numerator", "denominator"))
    if any(not isinstance(field, str) or field not in numeric_fields
           for field in (numerator, denominator)):
        raise ValueError("比率需要两个有效的数值字段作为分子和分母。")
    if group is None:
        base = data[denominator].sum(min_count=1)
        return None if pd.isna(base) or base == 0 else data[numerator].sum(min_count=1) / base * 100
    totals = data.groupby(group, dropna=False, observed=True, sort=False)
    totals = totals[list(dict.fromkeys((numerator, denominator)))].sum(min_count=1)
    base = totals[denominator]
    return totals[numerator].div(base.mask(base.eq(0))).mul(100)


def aggregate(data, metrics, group, chart, limit, descending=True, partition_by=None):
    group_fields = group if isinstance(group, list) else [group] if group is not None else []
    numeric_fields = data.select_dtypes(include="number").columns
    results = {}
    descriptions = {}
    statements = []
    for metric in metrics:
        if not isinstance(metric, dict):
            raise ValueError("每项统计指标都需要指定统计方式。")
        operation, field = metric.get("operation"), metric.get("field")
        if not isinstance(operation, str) or (operation not in AGGREGATIONS and operation != "ratio"):
            raise ValueError("统计指标包含不支持的统计方式。")
        display_label = metric.get("label")
        display_label = (display_label.strip() if isinstance(display_label, str) else "") or field
        decimals = metric.get("decimals")
        if decimals is not None and (type(decimals) is not int or not 0 <= decimals <= 15):
            raise ValueError("指标显示的小数位数须为 0 到 15 的整数。")
        if group is None and chart:
            raise ValueError("绘制图表需要分组字段，例如“按地区汇总金额，画柱状图”。")
        if operation == "ratio":
            display_label = (display_label if isinstance(display_label, str) else None) or "比率"
            values = ratio_values(data, metric, group, numeric_fields)
            if group is None:
                statements.append(metric_statement(operation, display_label, values, decimals))
            else:
                name = f"{display_label}（%）"
                if name in group_fields or name in results:
                    raise ValueError("请为比率指定不同的指标名称。")
                results[name] = values
                descriptions[name] = (operation, display_label, decimals)
            continue
        if field is not None and (not isinstance(field, str) or field not in data.columns):
            raise ValueError("分析计划包含当前数据中不存在的字段。")
        label = AGGREGATIONS[operation]
        if operation != "count" and field not in numeric_fields:
            raise ValueError(f"请指定用于{label}的数值字段。")
        name = f"{field} · {label}" if field else label
        if group is None:
            value = len(data) if operation == "count" else (
                data[field].sum(min_count=1) if operation == "sum" else getattr(data[field], operation)())
            statements.append(metric_statement(operation, display_label, value, decimals))
        else:
            if name in group_fields:
                name = f"{label}结果"
                while name in group_fields or name in results:
                    name += "结果"
            descriptions[name] = (operation, display_label, decimals)
            if operation in ("count", "sum", "mean"):
                results[name] = group_summary(data, group, label, field)
            else:
                values = data.groupby(group, dropna=False, observed=True)[field]
                results[name] = getattr(values, operation)().sort_values(ascending=False)
    if group is None:
        if len(metrics) == 1 and metrics[0]["operation"] == "count":
            return ChatResult(f"当前统计范围内{statements[0]}。")
        summary = "，".join(statements)
        return ChatResult(f"在纳入统计的 {len(data):,} 行数据中，{summary}。")

    table = pd.concat(results, axis=1).rename_axis(group)
    first_column = next(iter(results))
    if descriptions[first_column][0] == "ratio":
        if limit and not table.empty:
            table = table.dropna(subset=[first_column])
            if table.empty:
                return ChatResult(f"当前范围内各组均无法计算{descriptions[first_column][1]}。",
                                  table.reset_index())
    if limit or not descending or descriptions[first_column][0] == "ratio":
        table = table.sort_values(first_column, ascending=not descending, kind="stable")
    if chart == "line" and limit is None:
        table = table.sort_index()
    if limit and partition_by is None:
        table = table.head(limit)
    table = table.reset_index()
    if table.empty:
        return ChatResult("当前筛选范围内没有可分组的数据。", table)
    if partition_by is not None:
        table = table.dropna(subset=[first_column])
        table = table.groupby(partition_by, dropna=False, observed=True, sort=False).head(limit)
        partitions = "、".join(partition_by)
        dimensions = "、".join(group_fields)
        direction = "从高到低" if descending else "从低到高"
        _, label, _ = descriptions[first_column]
        ranking = label or "记录数"
        if descriptions[first_column][0] == "sum":
            ranking = f"{ranking}合计"
        return ChatResult(f"按{dimensions}汇总后，在每个「{partitions}」分组内按{ranking}{direction}"
                          f"最多取 {limit:,} 名，共返回 {len(table):,} 行。", table.reset_index(drop=True))
    if limit:
        operation, label, _ = next(iter(descriptions.values()))
        if operation == "count":
            ranking = "记录数"
        elif operation == "sum":
            ranking = f"{label}总额" if label else "合计值"
        elif operation == "ratio":
            ranking = label
        else:
            ranking = f"{label}的{AGGREGATIONS[operation]}"
        leader_names = [
            " / ".join("缺失值" if pd.isna(value) else str(value) for value in row)
            for row in table[group_fields].head(10).itertuples(index=False, name=None)
        ]
        leaders = "、".join(leader_names)
        if len(table) > 10:
            leaders += "等"
        first = "，".join(metric_statement(op, label, table[column].iloc[0], decimals)
                         for column, (op, label, decimals) in descriptions.items())
        direction = "从高到低" if descending else "从低到高"
        selected_group = None
        if len(table) == 1:
            selected_group = {name: value for name, value in table[group_fields].iloc[0].to_dict().items()
                              if pd.notna(value)} or None
        return ChatResult(f"在纳入统计的 {len(data):,} 行数据中，按{ranking}{direction}排名，"
                          f"前 {len(table):,} 名为 {leaders}。首名 {leader_names[0]} 的{first}。",
                          table, chart, selected_group=selected_group)
    names = "、".join(results)
    dimensions = "、".join(group_fields)
    return ChatResult(f"按「{dimensions}」计算{names}，基于 {len(data):,} 行，返回 {len(table):,} 组。",
                      table, chart)


def year_over_year(plan, data):
    field, date_field = plan.get("field"), plan.get("date_field")
    year, quarter = plan.get("year"), plan.get("quarter")
    if field not in data.select_dtypes(include="number").columns:
        raise ValueError("同比需要一个有效的数值字段。")
    if not isinstance(date_field, str) or date_field not in data.columns:
        raise ValueError("同比需要一个有效的日期字段。")
    if type(year) is not int or not 2 <= year <= 9999:
        raise ValueError("请为同比指定有效的目标年份。")
    if quarter is not None and (type(quarter) is not int or not 1 <= quarter <= 4):
        raise ValueError("季度须为 1 到 4 的整数。")

    dates = data[date_field]
    if pd.api.types.is_numeric_dtype(dates):
        raise ValueError("同比的日期字段需要包含完整日期。")
    dates = pd.to_datetime(dates, format="mixed", errors="coerce")
    if not dates.notna().any():
        return ChatResult("当前范围内没有可用于计算同比的有效日期。")

    months = set(range(1, 13) if quarter is None else range(quarter * 3 - 2, quarter * 3 + 1))
    period = "全年" if quarter is None else f"第{'一二三四'[quarter - 1]}季度"
    years, month_numbers = dates.dt.year, dates.dt.month
    totals = []
    gaps = []
    for comparison_year in (year - 1, year):
        year_rows = years.eq(comparison_year)
        observed = set(month_numbers[year_rows].dropna().astype(int))
        missing = months - observed
        if missing:
            ordered = sorted(observed)
            coverage = "、".join(map(str, ordered))
            if len(ordered) > 1 and len(ordered) == ordered[-1] - ordered[0] + 1:
                coverage = f"{ordered[0]} 至 {ordered[-1]}"
            detail = f"仅有 {coverage} 月的数据" if observed else "没有数据"
            gaps.append(f"{comparison_year} 年{detail}")
        totals.append(data.loc[year_rows & month_numbers.isin(months), field].sum(min_count=1))
    if gaps:
        scope = "完整自然年" if quarter is None else "完整季度"
        return ChatResult(f"{'，'.join(gaps)}，无法做{scope}的同比。")

    label = plan.get("label")
    label = (label.strip() if isinstance(label, str) else "") or field.strip() or field
    decimals = plan.get("decimals")
    if decimals is not None and (type(decimals) is not int or not 0 <= decimals <= 15):
        raise ValueError("指标显示的小数位数须为 0 到 15 的整数。")
    baseline, current = totals
    previous = metric_statement("sum", label, baseline, decimals)
    latest = metric_statement("sum", label, current, decimals)
    if pd.isna(baseline) or pd.isna(current):
        change = "至少一个期间没有有效数值，无法计算同比"
    elif baseline == 0:
        change = "上年同期合计为零，无法计算同比"
    else:
        change = f"同比 {(current - baseline) / baseline:+.2%}"
    return ChatResult(f"{year - 1} 年{period}{previous}，{year} 年{period}{latest}，{change}。")


def execute(plan, data, excel=False):
    operation, field, group, chart = (plan.get(key) for key in ("operation", "field", "group", "chart"))
    if not isinstance(operation, str) or operation not in OPERATIONS:
        raise ValueError("暂不支持该操作。")
    if operation == "reply":
        message = plan.get("message")
        if not isinstance(message, str) or not message.strip():
            raise ValueError("模型未返回答复内容。")
        return ChatResult(message.strip()[:2000])
    if data is None:
        raise ValueError("请先上传 Excel 或连接数据库并选择一张表。")
    aggregating = operation == "aggregate" or operation in AGGREGATIONS
    if aggregating and isinstance(group, list):
        if not group or any(not isinstance(name, str) or name not in data.columns for name in group):
            raise ValueError("分析计划包含当前数据中不存在的分组字段。")
        if len(set(group)) != len(group):
            raise ValueError("分组字段不能重复。")
        if len(group) == 1:
            group = group[0]
        elif chart:
            raise ValueError("图表需要指定一个分组字段。")
    elif group is not None and (not isinstance(group, str) or group not in data.columns):
        raise ValueError("分析计划包含当前数据中不存在的字段。")
    if field is not None and (not isinstance(field, str) or field not in data.columns):
        raise ValueError("分析计划包含当前数据中不存在的字段。")
    if chart not in (None, "bar", "line", "scatter"):
        raise ValueError("暂不支持该图表类型。")
    limit = plan.get("limit")
    if limit is not None and (type(limit) is not int or not 1 <= limit <= 1000):
        raise ValueError("结果数量须为 1 到 1000 的整数。")
    if plan.get("filter") is not None:
        data = apply_filter(data, plan["filter"])
    if operation == "yoy":
        return year_over_year(plan, data)
    if operation == "summary":
        preview = data.head(5) if plan.get("preview") is True else None
        return ChatResult(f"当前范围有 {len(data):,} 行、{len(data.columns)} 列。",
                          column_summary(data).reset_index(), preview=preview)
    if operation == "preview":
        preview = data.head(min(limit or 10, 100))
        return ChatResult(f"显示当前范围内的前 {len(preview):,} 行。", preview)
    if aggregating:
        metrics = plan.get("metrics") if operation == "aggregate" else [plan]
        if not isinstance(metrics, list) or not metrics:
            raise ValueError("请至少指定一项统计指标。")
        partition_by = plan.get("partition_by")
        if partition_by is not None and (
            not isinstance(group, list) or not isinstance(partition_by, list) or not partition_by
            or any(not isinstance(name, str) or name not in group for name in partition_by)
            or len(set(partition_by)) != len(partition_by) or len(partition_by) == len(group)
            or limit is None
        ):
            raise ValueError("分区排名需要指定部分分组字段和每区结果数量。")
        return aggregate(data, metrics, group, chart, limit, plan.get("descending", True), partition_by)
    if operation == "filter" and plan.get("filter") is None:
        raise ValueError("请给出筛选条件。")
    if operation in ("sort", "fill_missing") and field is None:
        raise ValueError("请指定要处理的字段。")
    if operation == "sort":
        data = data.sort_values(field, ascending=not plan.get("descending", True), kind="stable")
    elif operation == "deduplicate":
        data = data.drop_duplicates(subset=field)
    elif operation == "drop_missing":
        data = data.dropna(subset=[field]) if field else data.dropna(how="all")
    elif operation == "fill_missing":
        data = data.copy()
        data[field] = data[field].fillna(field_value(data[field], plan.get("value")))
    if limit:
        data = data.head(limit)
    if chart and (not group or not field or group == field or field not in data.select_dtypes(include="number")):
        raise ValueError("请指定图表的横轴字段和数值字段。")
    chart_table = data[[group, field]] if chart else data
    download = workbook_bytes(data) if excel and operation in TRANSFORMS else None
    return ChatResult(f"已完成表格处理，结果包含 {len(data):,} 行、{len(data.columns)} 列。",
                      chart_table, chart, download)
