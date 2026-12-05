"""Load the default planning guidance or pass source-specific guidance to the planner."""

import json
from pathlib import Path


DEFAULT_SEMANTICS = Path(__file__).with_name("default_semantics.json")


def load_semantics(path=DEFAULT_SEMANTICS):
    """Load a semantic configuration containing rules and optional plan examples."""
    try:
        with open(path, encoding="utf-8") as source:
            config = json.load(source)
    except (OSError, ValueError) as error:
        raise ValueError("无法读取语义配置，请检查文件路径和 JSON 格式。") from error
    if not isinstance(config, dict):
        raise ValueError("语义配置须为 JSON 对象。")
    return config
