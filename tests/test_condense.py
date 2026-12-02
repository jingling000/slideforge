"""Condensing long prose: the model is stubbed, the Markdown surgery is real."""

from __future__ import annotations

import json

import pytest

from slideforge import condense as cd
from slideforge.llm import LlmConfig, LlmError, parse_json_reply

CONFIG = LlmConfig(api_key="test-key")


def _reply(items):
    return json.dumps({"items": items}, ensure_ascii=False)


def test_long_paragraph_becomes_bullets(monkeypatch):
    md = (
        "---\ntitle: 复盘\n---\n\n"
        "## 背景\n\n"
        "上半年我们的增长明显放缓，主要原因有三个：第一是渠道 A 的投放成本上涨了三成，"
        "第二是渠道 B 的转化率从 12% 掉到了 7%，第三是新客的复购周期被拉长到了 90 天。"
        "与此同时，竞品在同一个季度把预算提高了两倍，抢走了我们一部分老客，"
        "所以下半年必须重新梳理渠道结构，把预算从低效渠道挪到高复购的渠道上。\n\n"
        "短句不动。\n"
    )
    seen = {}

    def fake_chat(config, messages, **kwargs):
        seen["prompt"] = messages[-1]["content"]
        return _reply([{"id": 1, "points": ["渠道 A 成本上涨三成", "渠道 B 转化率 12%→7%", "复购周期拉长到 90 天"]}])

    monkeypatch.setattr(cd, "chat", fake_chat)
    result = cd.condense_markdown(md, CONFIG)

    assert result.changed == 1
    assert "- 渠道 A 成本上涨三成" in result.markdown
    assert "- 渠道 B 转化率 12%→7%" in result.markdown
    assert "上半年我们的增长明显放缓" not in result.markdown
    assert "短句不动。" in result.markdown
    assert "## 背景" in result.markdown
    assert "title: 复盘" in result.markdown
    assert "[1] 上半年我们的增长" in seen["prompt"]


def test_code_table_image_and_list_are_left_alone(monkeypatch):
    md = (
        "# 标题\n\n"
        "| 指标 | 数值 |\n| --- | --- |\n| 转化 | 12% |\n\n"
        "```python\n" + "print('长' * 200)\n" + "```\n\n"
        "![](a.png)\n\n"
        "- " + "已经很长的列表项 " * 20 + "\n\n"
        "> " + "很长的引用 " * 40 + "\n"
    )
    called = {"n": 0}

    def fake_chat(*args, **kwargs):
        called["n"] += 1
        return _reply([])

    monkeypatch.setattr(cd, "chat", fake_chat)
    result = cd.condense_markdown(md, CONFIG)

    assert called["n"] == 0, "nothing eligible, so the model must not be called"
    assert result.markdown == md


def test_missing_id_keeps_the_original_paragraph(monkeypatch):
    long_text = "这是一段很长的说明文字，" * 20
    md = f"## 说明\n\n{long_text}\n\n另一段。" + "很长" * 80 + "\n"
    monkeypatch.setattr(cd, "chat", lambda *a, **k: _reply([{"id": 1, "points": ["只改了第一段"]}]))

    result = cd.condense_markdown(md, CONFIG)

    assert result.changed == 1
    assert result.skipped == 1
    assert "- 只改了第一段" in result.markdown
    assert "另一段。" + "很长" * 80 in result.markdown


def test_points_are_trimmed_and_cleaned(monkeypatch):
    md = "很长的段落，" * 40
    monkeypatch.setattr(
        cd,
        "chat",
        lambda *a, **k: _reply([{"id": 1, "points": ["- 结论是 A。", "\"" + "很" * 80 + "\""]}]),
    )
    result = cd.condense_markdown(md, CONFIG)
    lines = [ln for ln in result.markdown.splitlines() if ln.startswith("- ")]
    assert lines[0] == "- 结论是 A"
    assert lines[1].endswith("…")
    assert len(lines[1]) <= 47


def test_model_error_propagates(monkeypatch):
    md = "很长的段落，" * 40
    monkeypatch.setattr(cd, "chat", lambda *a, **k: (_ for _ in ()).throw(LlmError("401")))
    with pytest.raises(LlmError):
        cd.condense_markdown(md, CONFIG)


def test_json_fence_is_accepted():
    payload = '```json\n{"items": [{"id": 1, "points": ["a"]}]}\n```'
    assert parse_json_reply(payload)["items"][0]["points"] == ["a"]


def test_plain_prose_json_is_accepted():
    assert parse_json_reply('好的：{"items": []}')["items"] == []


def test_max_chars_threshold_is_respected():
    short = "只有三十个字左右的段落，不需要压缩。"
    md = f"{short}\n\n" + "长" * 60 + "\n"
    segments = cd.find_segments(md, max_chars=50)
    assert len(segments) == 1
    assert segments[0].text == "长" * 60
