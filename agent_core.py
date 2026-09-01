# -*- coding: utf-8 -*-
"""Agent harness：LLM通过Tool Use与Agent Loop自主编排确定性工具完成任务。

模型每轮输出结构化JSON，选择调用工具或给出最终答案；本模块负责工具注入、
执行、结果回传与步数限制，即Agent的harness层。工具全部是确定性程序，
数字永远由程序产出，模型只做规划与解读，保证Agent输出可追溯。
"""
import json
import re

MAX_STEPS = 6

SYSTEM_PROMPT = """你是企业智能办公平台的Agent助手，通过调用工具获取确定性数据，再据此回答问题或完成分析。可用工具：

{tools_spec}

输出协议：每轮只输出一个JSON，二选一：
调用工具：{{"thought": "为什么调这个工具", "tool": "工具名", "args": {{"参数": "值"}}}}
最终回答：{{"answer": "给用户的回答", "sources": ["参考来源，可省略"]}}

约束：所有数字必须来自工具返回，不得编造；工具不足以回答时直接说明；用简体中文，条理清晰。"""


def _tools_spec(tools):
    spec = []
    for name, t in tools.items():
        spec.append({"name": name, "desc": t.get("desc", ""), "args": t.get("args", {})})
    return json.dumps(spec, ensure_ascii=False, indent=1)


def _parse_obj(text):
    t = (text or "").strip()
    t = re.sub(r"^```(json)?", "", t)
    t = re.sub(r"```$", "", t).strip()
    start = t.find("{")
    end = t.rfind("}")
    if start < 0 or end <= start:
        return None
    try:
        return json.loads(t[start:end + 1])
    except ValueError:
        return None


def run_agent(question, llm_chat, tools, max_steps=MAX_STEPS):
    """执行一次Agent Loop，返回 {answer, sources, steps}；steps记录每步思考、工具、参数与结果，供前端透明展示"""
    messages = [
        {"role": "system", "content": SYSTEM_PROMPT.format(tools_spec=_tools_spec(tools))},
        {"role": "user", "content": question},
    ]
    steps = []
    for i in range(max_steps):
        content = llm_chat(messages, 0.2, task="agent")
        obj = _parse_obj(content)
        if not obj:
            return {"answer": content, "sources": [], "steps": steps}
        if obj.get("answer"):
            return {"answer": obj["answer"], "sources": obj.get("sources") or [], "steps": steps}
        tool = obj.get("tool")
        args = obj.get("args") or {}
        if tool not in tools:
            result = "工具%s不存在，可用：%s" % (tool, "、".join(tools.keys()))
        else:
            try:
                result = tools[tool]["fn"](args)
            except Exception as e:
                result = "工具执行失败：%s" % e
        preview = result if isinstance(result, str) else json.dumps(result, ensure_ascii=False)
        steps.append({"step": i + 1, "thought": obj.get("thought", ""), "tool": tool,
                      "args": args, "result": preview[:1200]})
        messages.append({"role": "assistant", "content": content})
        messages.append({"role": "user", "content": "工具返回：\n" + preview[:4000]})
    content = llm_chat(messages + [{"role": "user", "content": "已达到步数上限，请基于已获得的工具返回给出最终回答。"}], 0.2, task="agent")
    obj = _parse_obj(content)
    if obj and obj.get("answer"):
        return {"answer": obj["answer"], "sources": obj.get("sources") or [], "steps": steps}
    return {"answer": content, "sources": [], "steps": steps}
