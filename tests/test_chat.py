import json
import unittest
from io import BytesIO
from unittest.mock import patch
from urllib.error import HTTPError

import pandas as pd
from openpyxl import load_workbook

from instructdata.chat import ChatResult, ModelConfig, conversation_entry, execute, model_plan


class ChatTests(unittest.TestCase):
    def setUp(self):
        self.data = pd.DataFrame({
            "region": ["华东", "华南", "华东", "西北"],
            "amount": [120, 80, 200, None],
        })

    def test_filter_then_aggregate_and_chart_follow_up(self):
        plan = {"operation": "sum", "field": "amount", "filter": {"field": "region", "comparison": "eq", "value": "华东"}}
        self.assertIn("320", execute(plan, self.data).message)
        chart = {"operation": "sum", "field": "amount", "group": "region", "chart": "bar"}
        result = execute(chart, self.data)
        self.assertEqual(result.chart, "bar")
        self.assertEqual(result.table.iloc[0].tolist(), ["华东", 320])
        follow_up = {**chart, "chart": "line"}
        self.assertEqual(execute(follow_up, self.data).chart, "line")

    def test_excel_fill_and_download(self):
        self.data["备注"] = ["=1+1", "保留", "", None]
        plan = {"operation": "fill_missing", "field": "amount", "value": 0}
        result = execute(plan, self.data, excel=True)
        workbook = load_workbook(BytesIO(result.download))
        self.assertEqual(workbook.active["B5"].value, 0)
        self.assertEqual(workbook.active["C2"].value, "=1+1")
        self.assertEqual(workbook.active["C2"].data_type, "s")
        self.assertTrue(pd.isna(self.data.loc[3, "amount"]))

    def test_model_plan_sums_sales_and_profit_in_one_reply(self):
        data = pd.DataFrame({" Sales": [120.25, 80], "Profit": [25, 10.5]})
        expected = {"operation": "aggregate", "metrics": [
            {"operation": "sum", "field": " Sales", "label": "销售额"},
            {"operation": "sum", "field": "Profit", "label": "利润"},
        ]}
        with patch("instructdata.chat.urlopen") as urlopen:
            body = {"choices": [{"message": {"content": json.dumps(expected)}}]}
            urlopen.return_value.__enter__.return_value.read.return_value = json.dumps(body).encode()
            plan = model_plan("全部数据的销售额和利润分别是多少？", data,
                              config=ModelConfig("https://example.test/chat", "test-model"))
        self.assertEqual(urlopen.call_count, 1)
        message = execute(plan, data).message
        self.assertEqual(message, "在纳入统计的 2 行数据中，销售额合计为 200.25，利润合计为 35.5。")

    def test_summary_without_display_label_and_with_no_valid_values(self):
        self.assertIn("amount平均为", execute({"operation": "mean", "field": "amount"}, self.data).message)
        empty = self.data.iloc[0:0]
        self.assertIn("销售额没有可用于计算求和的有效数据",
                      execute({"operation": "sum", "field": "amount", "label": "销售额"}, empty).message)
        self.assertEqual(execute({"operation": "count"}, empty).message, "当前统计范围内共有 0 条记录。")

    def test_grouped_metrics_share_filter_and_rank_by_first_metric(self):
        self.data["profit"] = [5, 30, 10, None]
        plan = {
            "operation": "aggregate",
            "metrics": [{"operation": "sum", "field": "amount"},
                        {"operation": "mean", "field": "profit"},
                        {"operation": "count"}],
            "group": "region", "limit": 1, "chart": "bar",
            "filter": {"field": "amount", "comparison": "ge", "value": 100},
        }
        result = execute(plan, self.data)
        self.assertEqual(result.chart, "bar")
        self.assertEqual(result.table.values.tolist(), [["华东", 320, 7.5, 2]])
        plan.pop("filter")
        result = execute(plan, self.data)
        self.assertEqual(result.table.values.tolist(), [["华东", 320, 7.5, 2]])
        plan["metrics"][1]["field"] = "missing"
        with self.assertRaisesRegex(ValueError, "不存在的字段"):
            execute(plan, self.data)

    def test_nested_filter_then_rank_by_grouped_profit(self):
        data = pd.DataFrame({
            "Year": [2014, 2014, 2014, 2014, 2013, 2014],
            "Discount Band": ["Medium", "High", "High", "Medium", "High", "Low"],
            "Product": ["Paseo", "Paseo", "Amarilla", "Montana", "Other", "Other"],
            "Profit": [40.085, 40, 70, 60, 900, 800],
            " Sales": [10, 20, 500, 700, 900, 800],
            "Units Sold": [1, 2, 50, 70, 90, 80],
        })
        plan = {
            "operation": "aggregate", "group": "Product", "limit": 3,
            "metrics": [
                {"operation": "sum", "field": "Profit", "label": "利润", "decimals": 2},
                {"operation": "sum", "field": " Sales", "label": "销售额"},
                {"operation": "sum", "field": "Units Sold", "label": "销量"},
            ],
            "filter": {"and": [
                {"field": "Year", "comparison": "eq", "value": 2014},
                {"or": [{"field": "Discount Band", "comparison": "eq", "value": "Medium"},
                        {"field": "Discount Band", "comparison": "eq", "value": "High"}]},
            ]},
        }
        result = execute(plan, data)
        self.assertEqual(result.table["Product"].tolist(), ["Paseo", "Amarilla", "Montana"])
        self.assertAlmostEqual(result.table["Profit · 求和"].iloc[0], 80.085)
        self.assertIn("按利润总额从高到低排名", result.message)
        self.assertIn("Paseo、Amarilla、Montana", result.message)
        self.assertIn("首名 Paseo 的利润合计为 80.08，销售额合计为 30，销量合计为 3", result.message)
        with self.assertRaisesRegex(ValueError, "组合筛选"):
            execute({**plan, "filter": {"or": []}}, data)

    def test_ratio_ranking_uses_group_totals_before_dividing(self):
        data = pd.DataFrame({
            "Country": ["A", "A", "B", "C", "B", "D"],
            "Year": [2014, 2014, 2014, 2014, 2013, 2014],
            " Sales": [100, 900, 100, 0, 100, None],
            "Profit": [90, 0, 40, 100, 0, 120],
        })
        ratio = {"operation": "ratio", "numerator": "Profit", "denominator": " Sales", "label": "利润率"}
        plan = {
            "operation": "aggregate", "group": "Country", "limit": 4,
            "metrics": [ratio, {"operation": "sum", "field": " Sales", "label": "销售额"},
                        {"operation": "sum", "field": "Profit", "label": "利润"}],
            "filter": {"field": "Year", "comparison": "eq", "value": 2014},
        }
        result = execute(plan, data)
        self.assertEqual(result.table.values.tolist(), [["B", 40, 100, 40], ["A", 9, 1000, 90]])
        self.assertIn("按利润率从高到低排名", result.message)
        self.assertIn("首名 B 的利润率为 40.00%", result.message)
        lowest = execute({**plan, "limit": 1, "descending": False}, data)
        self.assertEqual(lowest.table.values.tolist(), [["A", 9, 1000, 90]])
        self.assertIn("按利润率从低到高排名", lowest.message)
        self.assertIn("首名 A 的利润率为 9.00%", lowest.message)
        all_data = execute({"operation": "aggregate", "metrics": [ratio]}, data.iloc[:3])
        self.assertIn("利润率为 11.82%", all_data.message)
        self.assertIn("各组均无法计算利润率", execute(plan, data.iloc[[3, 5]]).message)

    def test_grouped_sum_can_rank_from_lowest(self):
        result = execute({"operation": "sum", "field": "amount", "group": "region",
                          "limit": 1, "descending": False}, self.data)
        self.assertEqual(result.table.values.tolist(), [["华南", 80]])
        self.assertIn("从低到高排名", result.message)

    def test_yoy_compares_matching_quarters_and_checks_full_year_coverage(self):
        data = pd.DataFrame({
            "Date": ["2013-09-01", "2013-10-01", "2013-11-01", "2013-12-01",
                     "2014-09-01", "2014-10-01", "2014-11-01", "2014-12-01"],
            " Sales": [1000, 30, 40, 30, 2000, 30, 55, 65],
        })
        plan = {"operation": "yoy", "field": " Sales", "date_field": "Date",
                "year": 2014, "quarter": 4, "label": "销售额", "decimals": 2}
        self.assertEqual(execute(plan, data).message,
                         "2013 年第四季度销售额合计为 100.00，2014 年第四季度销售额合计为 150.00，同比 +50.00%。")
        full_year = execute({**plan, "quarter": None}, data)
        self.assertIn("2013 年仅有 9 至 12 月的数据", full_year.message)
        self.assertIn("无法做完整自然年的同比", full_year.message)
        incomplete = execute(plan, data.drop(index=2))
        self.assertIn("无法做完整季度的同比", incomplete.message)
        data.loc[1:3, " Sales"] = 0
        self.assertIn("上年同期合计为零，无法计算同比", execute(plan, data).message)

    def test_top_product_per_country_ranks_after_aggregating_and_filtering(self):
        data = pd.DataFrame({
            "Country": ["A", "A", "A", "A", "B", "B", "C"],
            "Product": ["P1", "P1", "P2", "P2", "P1", "P2", "P1"],
            "Year": [2014, 2014, 2014, 2013, 2014, 2014, 2014],
            "Profit": [35, 35, 60, 900, 4, 5, None],
        })
        plan = {
            "operation": "aggregate", "group": ["Country", "Product"], "partition_by": ["Country"],
            "limit": 1, "metrics": [{"operation": "sum", "field": "Profit", "label": "利润"}],
            "filter": {"field": "Year", "comparison": "eq", "value": 2014},
        }
        result = execute(plan, data)
        self.assertEqual(result.table.columns.tolist(), ["Country", "Product", "Profit · 求和"])
        self.assertEqual(result.table.values.tolist(), [["A", "P1", 70], ["B", "P2", 5]])
        self.assertIn("共返回 2 行", result.message)
        self.assertEqual(execute({**plan, "partition_by": None}, data).table.values.tolist(), [["A", "P1", 70]])
        with self.assertRaisesRegex(ValueError, "分区排名"):
            execute({**plan, "partition_by": ["Year"]}, data)

    def test_follow_up_receives_the_selected_group_and_previous_plan(self):
        data = pd.DataFrame({
            "Country": ["France", "France", "Canada", "France"],
            "Year": [2014, 2014, 2014, 2013],
            "Product": ["Paseo", "Velo", "Velo", "Velo"],
            "Profit": [60, 20, 70, 1000],
        })
        year = {"field": "Year", "comparison": "eq", "value": 2014}
        first = {"operation": "sum", "field": "Profit", "group": "Country", "limit": 1, "filter": year}
        result = execute(first, data)
        self.assertEqual(result.selected_group, {"Country": "France"})
        expected = {**first, "group": "Product", "limit": 3, "filter": {"and": [
            year, {"field": "Country", "comparison": "eq", "value": "France"},
        ]}}
        with patch("instructdata.chat.urlopen") as urlopen:
            body = {"choices": [{"message": {"content": json.dumps(expected)}}]}
            urlopen.return_value.__enter__.return_value.read.return_value = json.dumps(body).encode()
            follow_up = model_plan("那这个国家贡献利润最多的三个产品呢？", data, first,
                                   config=ModelConfig("https://example.test/chat", "test-model"),
                                   previous_question="2014 年哪个国家总利润最高？",
                                   previous_group=result.selected_group)
        request = json.loads(urlopen.call_args.args[0].data)
        context = json.loads(request["messages"][1]["content"])
        self.assertEqual(context["上一条结果的分组值"], {"Country": "France"})
        self.assertEqual(context["上一条计划"]["filter"], year)
        self.assertNotIn("Canada", request["messages"][1]["content"])
        self.assertEqual(execute(follow_up, data).table.values.tolist(), [["Paseo", 60], ["Velo", 20]])

    def test_conversation_context_carries_prior_plans_and_ranked_results_only(self):
        ranked = {"operation": "sum", "field": "amount", "group": "region", "limit": 2}
        preview = {"operation": "preview"}
        context = [
            conversation_entry("销售额前两名？", ranked, execute(ranked, self.data)),
            conversation_entry("看看数据", preview, execute(preview, self.data)),
            conversation_entry("请澄清", {"operation": "reply"}, ChatResult("需要哪个年份？")),
            conversation_entry("执行失败的问题", None, ChatResult("内部报错")),
        ]
        with patch("instructdata.chat.urlopen") as urlopen:
            body = {"choices": [{"message": {"content": '{"operation":"count"}'}}]}
            urlopen.return_value.__enter__.return_value.read.return_value = json.dumps(body).encode()
            model_plan("第一个问题的第二名呢？", self.data, conversation=context,
                       config=ModelConfig("https://example.test/chat", "test-model"))
        messages = json.loads(urlopen.call_args.args[0].data)["messages"]
        payload = json.loads(messages[1]["content"])
        turns = payload["最近对话"]
        self.assertEqual(turns[0]["计划"], ranked)
        self.assertEqual(turns[0]["结果前五行的分组值"], [{"region": "华东"}, {"region": "华南"}])
        self.assertNotIn("结果前五行的分组值", turns[1])
        self.assertEqual(turns[2]["答复"], "需要哪个年份？")
        self.assertEqual(turns[3], {"问题": "执行失败的问题", "状态": "失败"})
        self.assertNotIn("内部报错", messages[1]["content"])

    def test_model_receives_schema_without_data_rows(self):
        with patch("instructdata.chat.urlopen") as urlopen:
            body = {"choices": [{"message": {"content": json.dumps({"operation": "count"})}}]}
            urlopen.return_value.__enter__.return_value.read.return_value = json.dumps(body).encode()
            plan = model_plan("几条记录？", self.data, config=ModelConfig("https://example.test/chat", "test-model"))
        self.assertEqual(plan, {"operation": "count"})
        request = urlopen.call_args.args[0]
        user_content = json.loads(request.data)["messages"][1]["content"]
        self.assertIn("region", user_content)
        self.assertNotIn("华东", user_content)
        with self.assertRaises(ValueError):
            execute({"operation": "run_sql"}, self.data)

    def test_source_semantics_replaces_default_guidance_without_changing_plan_protocol(self):
        semantics = {"rules": ["本数据源的收入对应 amount。"], "examples": []}
        with patch("instructdata.chat.urlopen") as urlopen:
            body = {"choices": [{"message": {"content": '{"operation":"sum","field":"amount"}'}}]}
            urlopen.return_value.__enter__.return_value.read.return_value = json.dumps(body).encode()
            plan = model_plan("收入合计", self.data, semantics=semantics,
                              config=ModelConfig("https://example.test/chat", "test-model"))
        messages = json.loads(urlopen.call_args.args[0].data)["messages"]
        self.assertIn("本数据源的收入对应 amount。", messages[0]["content"])
        self.assertNotIn("折扣等级为 Medium 或 High", messages[0]["content"])
        self.assertIn("400", execute(plan, self.data).message)

    def test_http_404_distinguishes_base_url_from_model_id(self):
        for path, hint in (("/v1", "/chat/completions"), ("/v1/chat/completions", "模型 ID")):
            url = f"https://example.test{path}"
            with self.subTest(path=path), patch(
                "instructdata.chat.urlopen", side_effect=HTTPError(url, 404, "Not Found", {}, None)
            ):
                with self.assertRaisesRegex(ValueError, hint):
                    model_plan("几条记录？", self.data, config=ModelConfig(url, "test-model"))

    def test_overview_and_general_reply(self):
        overview = execute({"operation": "summary", "preview": True}, self.data)
        self.assertTrue(overview.preview.equals(self.data))
        self.assertEqual(overview.table["字段"].tolist(), ["region", "amount"])
        self.assertEqual(execute({"operation": "reply", "message": "可以分析数据。"}, None).message, "可以分析数据。")
