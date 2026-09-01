# -*- coding: utf-8 -*-
"""企业智能办公平台独立服务（零依赖，标准库即可运行）
启动：python server.py   （默认 http://127.0.0.1:8899）
环境变量：PORT 端口；HOST 监听地址（内网共享用 HOST=0.0.0.0）
"""
import base64
import html
import math
import json
import os
import re
import secrets
import threading
import time
import zipfile
from datetime import datetime
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from urllib.parse import parse_qs, quote, urlparse

import attend_core
import audit_core
import sf_core
import office_core
import reception_core
import xlsx_reader
import agent_core

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "data")
SF_DATA_DIR = os.path.join(BASE_DIR, "sfdata")
ATTEND_DATA_DIR = os.path.join(BASE_DIR, "attenddata")
OFFICE_DATA_DIR = os.path.join(BASE_DIR, "officedata")
RECEPTION_DATA_DIR = os.path.join(BASE_DIR, "receptiondata")
CONFIG_PATH = os.path.join(BASE_DIR, "config.json")
PORT = int(os.environ.get("PORT", "8899"))
HOST = os.environ.get("HOST", "127.0.0.1")

os.makedirs(DATA_DIR, exist_ok=True)
os.makedirs(SF_DATA_DIR, exist_ok=True)
os.makedirs(ATTEND_DATA_DIR, exist_ok=True)
os.makedirs(OFFICE_DATA_DIR, exist_ok=True)
os.makedirs(RECEPTION_DATA_DIR, exist_ok=True)

# ---------------- 板块权限（访问码） ----------------
ACCESS_PATH = os.path.join(BASE_DIR, "access.json")
SESSIONS_PATH = os.path.join(BASE_DIR, "sessions.json")
SESSIONS = {}


def load_access():
    try:
        with open(ACCESS_PATH, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {"master": "demo2026", "protected": [
            {"id": "attend", "name": "考勤统计", "code": "attend-demo"},
            {"id": "office_supplies", "name": "办公用品领用", "code": "office-demo"},
            {"id": "audit_supplies", "name": "接待物品领用", "code": "reception-demo"}]}


def _load_sessions():
    global SESSIONS
    try:
        with open(SESSIONS_PATH, encoding="utf-8") as f:
            SESSIONS = json.load(f)
    except (OSError, ValueError):
        SESSIONS = {}


def _save_sessions():
    try:
        with open(SESSIONS_PATH, "w", encoding="utf-8") as f:
            json.dump(SESSIONS, f)
    except OSError:
        pass


def required_module(path):
    """需授权业务的接口校验；通用业务返回 None（公开）"""
    if path.startswith("/api/attend/"):
        return "attend"
    if path.startswith("/api/office_supplies/"):
        return "office_supplies"
    if path.startswith("/api/audit_supplies/"):
        return "audit_supplies"
    return None


_load_sessions()


def load_config():
    try:
        with open(CONFIG_PATH, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def read_docx_text(path):
    try:
        with zipfile.ZipFile(path) as z:
            xml = z.read("word/document.xml").decode("utf-8", "ignore")
    except (OSError, KeyError):
        return ""
    paras = []
    for chunk in xml.split("</w:p>"):
        texts = re.findall(r"<w:t[^>]*>([^<]*)</w:t>", chunk)
        line = "".join(texts).strip()
        if line:
            paras.append(line)
    return "\n".join(paras)


def read_doc_text(path):
    """老版 Word .doc：粗略提取其中的中文/文本片段（标准库实现）"""
    try:
        with open(path, "rb") as f:
            raw = f.read()
    except OSError:
        return ""
    txt = raw.decode("utf-16-le", "ignore")
    chunks = re.findall(r"[\u4e00-\u9fff][\u4e00-\u9fff0-9A-Za-z（）()、。，；：《》“”．.%、#\-—\s]{3,}", txt)
    out = [c.strip() for c in chunks if len(c.strip()) >= 6]
    return "\n".join(out)


def read_xlsx_text(path):
    try:
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
            shared = []
            if "xl/sharedStrings.xml" in names:
                xs = z.read("xl/sharedStrings.xml").decode("utf-8", "ignore")
                shared = ["".join(re.findall(r"<t[^>]*>(.*?)</t>", si, re.S)) for si in re.findall(r"<si>(.*?)</si>", xs, re.S)]
            lines = []
            sheets = [n for n in sorted(names) if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n)][:6]
            for sh in sheets:
                xs = z.read(sh).decode("utf-8", "ignore")
                for row in re.findall(r"<row[^>]*>(.*?)</row>", xs, re.S)[:400]:
                    vals = []
                    for m in re.finditer(r"<c([^>]*)>(.*?)</c>", row, re.S):
                        attrs, inner = m.group(1), m.group(2)
                        vm = re.search(r"<v>(.*?)</v>", inner, re.S)
                        if vm:
                            v = vm.group(1)
                            if "t=\"s\"" in attrs and shared:
                                try:
                                    v = shared[int(v)]
                                except (ValueError, IndexError):
                                    pass
                            vals.append(html.unescape(v))
                        else:
                            tm = re.search(r"<t[^>]*>(.*?)</t>", inner, re.S)
                            if tm:
                                vals.append(html.unescape(tm.group(1)))
                    if vals:
                        lines.append(" | ".join(vals))
            return "\n".join(lines)
    except (OSError, KeyError, zipfile.BadZipFile):
        return ""


def read_pptx_text(path):
    try:
        with zipfile.ZipFile(path) as z:
            slides = [n for n in sorted(z.namelist()) if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]
            out = []
            for sl in slides:
                xs = z.read(sl).decode("utf-8", "ignore")
                texts = re.findall(r"<a:t>(.*?)</a:t>", xs, re.S)
                if texts:
                    out.append(" ".join(html.unescape(t) for t in texts))
            return "\n".join(out)
    except (OSError, KeyError, zipfile.BadZipFile):
        return ""


def kb_documents():
    kb_root = os.path.join(BASE_DIR, "kb")
    docs = []
    if not os.path.isdir(kb_root):
        return docs
    for root, _dirs, files in os.walk(kb_root):
        for fn in sorted(files):
            fp = os.path.join(root, fn)
            rel = os.path.relpath(fp, kb_root).replace(os.sep, "/")
            ext = os.path.splitext(fn)[1].lower()
            try:
                if ext == ".docx":
                    text = read_docx_text(fp)
                elif ext == ".doc":
                    text = read_doc_text(fp)
                elif ext in (".xls", ".xlsx"):
                    text = read_xlsx_text(fp)
                elif ext == ".pptx":
                    text = read_pptx_text(fp)
                elif ext == ".txt":
                    with open(fp, encoding="utf-8", errors="ignore") as f:
                        text = f.read()
                else:
                    text = ""
            except Exception:
                text = ""
            docs.append({"name": rel, "text": (text or "").strip()})
    return docs


FALLBACK_MODELS = ["qwen3.7-plus", "qwen3.7-plus-2026-05-26", "qwen3.7-max-2026-06-08", "glm-5.2", "qwen3.7-flash", "qwen3.7-flash-2026-07-15", "deepseek-v4-flash-0731", "qwen3.8-max", "qwen3.8-2.4t-a95b", "deepseek-v4-pro-0813", "kimi-k3", "qwen3.8-27b", "qwen3.8-flash"]

LLM_CALL_LOG = os.path.join(DATA_DIR, "llm_calls.jsonl")
_llm_log_lock = threading.Lock()


def _log_llm_call(entry):
    with _llm_log_lock:
        try:
            lines = []
            if os.path.exists(LLM_CALL_LOG):
                with open(LLM_CALL_LOG, encoding="utf-8") as f:
                    lines = f.readlines()
            lines.append(json.dumps(entry, ensure_ascii=False) + "\n")
            with open(LLM_CALL_LOG, "w", encoding="utf-8") as f:
                f.writelines(lines[-500:])
        except OSError:
            pass


def llm_stats():
    """聚合大模型调用日志：总量、成功率、平均耗时、降级次数、按任务/模型统计、最近失败"""
    entries = []
    try:
        with open(LLM_CALL_LOG, encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if line:
                    try:
                        entries.append(json.loads(line))
                    except ValueError:
                        pass
    except OSError:
        pass
    stats = {"total": len(entries), "ok": 0, "fail": 0, "fallback": 0,
             "avg_ms": 0, "by_task": {}, "by_model": {}, "recent_failures": []}
    lat = []
    for e in entries:
        if e.get("ok"):
            stats["ok"] += 1
        else:
            stats["fail"] += 1
        if e.get("fallback"):
            stats["fallback"] += 1
        if e.get("latency_ms"):
            lat.append(e["latency_ms"])
        task = e.get("task") or "other"
        t = stats["by_task"].setdefault(task, {"total": 0, "ok": 0})
        t["total"] += 1
        if e.get("ok"):
            t["ok"] += 1
        model = e.get("model") or "unknown"
        m = stats["by_model"].setdefault(model, {"total": 0, "ok": 0})
        m["total"] += 1
        if e.get("ok"):
            m["ok"] += 1
    if lat:
        stats["avg_ms"] = round(sum(lat) / len(lat))
    stats["recent_failures"] = [
        {"ts": e.get("ts"), "task": e.get("task"), "model": e.get("model"), "error": e.get("error")}
        for e in entries if not e.get("ok")][-5:]
    return stats


def llm_chat(messages, temperature=0.3, task="chat"):
    """调用大模型；主模型失败（模型不存在/额度问题）时按 FALLBACK_MODELS 依次降级，全程记录调用日志"""
    import urllib.request
    cfg = load_config()
    if not (cfg.get("llm_base_url") and cfg.get("llm_api_key")):
        raise RuntimeError("大模型尚未配置（config.json 中填写 llm_base_url / llm_api_key / llm_model）")
    models = [cfg.get("llm_model") or FALLBACK_MODELS[0]]
    models += [m for m in FALLBACK_MODELS if m not in models]
    t0 = time.time()
    tried = []
    last = "未知错误"
    for model in models:
        tried.append(model)
        req_body = json.dumps({"model": model, "messages": messages, "temperature": temperature}).encode("utf-8")
        url = cfg["llm_base_url"].rstrip("/") + "/chat/completions"
        req = urllib.request.Request(url, data=req_body, headers={"Content-Type": "application/json", "Authorization": "Bearer %s" % cfg["llm_api_key"]})
        try:
            with urllib.request.urlopen(req, timeout=180) as resp:
                rj = json.loads(resp.read().decode("utf-8"))
            content = rj["choices"][0]["message"]["content"]
            _log_llm_call({"ts": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "task": task,
                           "model": model, "ok": True, "fallback": len(tried) > 1,
                           "tried": tried, "latency_ms": int((time.time() - t0) * 1000)})
            return content
        except urllib.error.HTTPError as e:
            body = e.read().decode("utf-8", "ignore")[:300]
            last = "HTTP %s（模型 %s）：%s" % (e.code, model, body)
            if e.code in (400, 403, 404):
                continue
            break
        except Exception as e:
            last = "%s（模型 %s）" % (e, model)
            break
    _log_llm_call({"ts": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "task": task,
                   "model": tried[-1] if tried else "", "ok": False, "fallback": len(tried) > 1,
                   "tried": tried, "latency_ms": int((time.time() - t0) * 1000), "error": last[:300]})
    raise RuntimeError(last)


def kb_retrieve(retrieve_text):
    """轻量检索：字符n-gram加词频逆文档频率为知识库文档打分，返回上下文、来源与置信度"""
    docs = kb_documents()
    qclean = re.sub(r"[^\u4e00-\u9fff0-9A-Za-z]", "", retrieve_text)
    grams = set(qclean)
    grams.update(qclean[i:i + 2] for i in range(len(qclean) - 1))
    usable = [d for d in docs if d["text"]]
    df = {}
    for g in grams:
        df[g] = sum(1 for d in usable if g in d["text"] or g in d["name"])
    n_docs = max(len(usable), 1)
    scored = []
    for d in usable:
        score = 0.0
        tlen = max(len(d["text"]), 600)
        for g in grams:
            cnt = df.get(g, 0)
            if cnt == 0 or cnt >= 0.9 * n_docs:
                continue
            idf = math.log(1.0 + n_docs / cnt)
            score += (d["name"].count(g) * 5 + d["text"].count(g) * 1000.0 / tlen) * idf
        scored.append((score, d))
    scored.sort(key=lambda x: -x[0])
    best_score = scored[0][0] if scored else 0.0
    hits = [(sc, d) for sc, d in scored if sc > 0]
    top = [d for _sc, d in hits[:8]] or usable[:8]
    sources = [d["name"] for _sc, d in hits[:5]]
    confidence = best_score / max(len(grams), 1)
    ctx = "\n\n".join("【公司文件：%s】\n%s" % (d["name"], d["text"][:6000]) for d in top) or "（知识库暂无可读取的文本内容）"
    return {"ctx": ctx, "sources": sources, "confidence": confidence}


FEEDBACK_LOG = os.path.join(DATA_DIR, "feedback.jsonl")
_feedback_lock = threading.Lock()


def log_feedback(entry):
    with _feedback_lock:
        try:
            lines = []
            if os.path.exists(FEEDBACK_LOG):
                with open(FEEDBACK_LOG, encoding="utf-8") as f:
                    lines = f.readlines()
            lines.append(json.dumps(entry, ensure_ascii=False) + "\n")
            with open(FEEDBACK_LOG, "w", encoding="utf-8") as f:
                f.writelines(lines[-500:])
        except OSError:
            pass


def feedback_stats():
    """聚合用户反馈：点赞点踩与最近差评，形成收集到分析的数据闭环"""
    entries = []
    try:
        with open(FEEDBACK_LOG, encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if line:
                    try:
                        entries.append(json.loads(line))
                    except ValueError:
                        pass
    except OSError:
        pass
    up = sum(1 for e in entries if e.get("rating") == 1)
    down = sum(1 for e in entries if e.get("rating") == -1)
    rated = up + down
    return {"total": len(entries), "up": up, "down": down,
            "rate": round(up * 100.0 / rated) if rated else None,
            "recent_down": [e for e in entries if e.get("rating") == -1][-5:]}


def _compact(obj, limit=2500):
    s = json.dumps(obj, ensure_ascii=False)
    return s if len(s) <= limit else s[:limit] + "…（截断）"


def build_agent_tools():
    """把确定性业务能力注入为Agent工具：数字永远由程序产出，模型只做调度与解读"""
    def kb_search(args):
        r = kb_retrieve(args.get("q") or "")
        if r["confidence"] < 1.0:
            return "知识库中没有与该问题相关的资料。"
        return "参考来源：%s\n内容摘录：\n%s" % ("、".join(r["sources"]), r["ctx"][:3000])

    def travel_audit(args):
        month = (args.get("month") or "").strip()
        rec = load_month(month) if month else None
        if not rec:
            months = all_months()
            rec = months[-1] if months else None
        if not rec:
            return "暂无差旅审核数据，请先在差旅统计页运行审核。"
        emps = rec["result"].get("employees", {})
        brief = ["%s（%s，%.2f元）" % (e["name"], e["department"], e["total_amount"])
                 for e in list(emps.values())[:20]]
        return "%s月差旅审核结果：总体%s；异常：%s；逐人汇总：%s" % (
            rec["month"], rec["audit_summary"],
            "、".join(rec["result"].get("anomalies", [])) or "无", "、".join(brief))

    def attend_audit(args):
        month = (args.get("month") or "").strip()
        rec = attend_load_month(month) if month else None
        if not rec:
            months = attend_all_months()
            rec = months[-1] if months else None
        if not rec:
            return "暂无考勤统计数据。"
        return "%s月考勤统计数据：%s" % (rec.get("month", ""), _compact(rec))

    def sf_audit(args):
        month = (args.get("month") or "").strip()
        rec = sf_load_month(month) if month else None
        if not rec:
            months = sf_all_months()
            rec = months[-1] if months else None
        if not rec:
            return "暂无寄件核对数据。"
        return "%s月寄件核对数据：%s" % (rec.get("month", ""), _compact(rec))

    return {
        "kb_search": {"desc": "检索企业知识库（制度/档案/介绍），返回参考来源与内容摘录",
                      "args": {"q": "检索问题或关键词"}, "fn": kb_search},
        "travel_audit": {"desc": "获取差旅审核程序化结果（总体、异常、逐人汇总），month形如2026-08，留空取最新月",
                         "args": {"month": "可选"}, "fn": travel_audit},
        "attend_audit": {"desc": "获取考勤统计程序化结果，month形如2026-08，留空取最新月",
                         "args": {"month": "可选"}, "fn": attend_audit},
        "sf_audit": {"desc": "获取寄件核对程序化结果，month形如2026-08，留空取最新月",
                     "args": {"month": "可选"}, "fn": sf_audit},
    }


def parse_dept_csv(csv_text):
    lines = [l for l in (csv_text or "").split("\n") if l.strip()]
    if not lines:
        return []
    headers = lines[0].split(",")
    rows = []
    for line in lines[1:]:
        cols = line.split(",")
        row = {}
        for i, h in enumerate(headers):
            v = cols[i] if i < len(cols) else ""
            row[h] = v
        try:
            row["_total"] = float(row.get("合计", 0) or 0)
        except ValueError:
            row["_total"] = 0.0
        rows.append(row)
    return rows


def load_month(month):
    path = os.path.join(DATA_DIR, month + ".json")
    if not os.path.exists(path):
        return None
    with open(path, encoding="utf-8") as f:
        rec = json.load(f)
    rec["dept_rows"] = parse_dept_csv(rec.get("dept_csv", ""))
    return rec


def all_months():
    months = []
    for fn in sorted(os.listdir(DATA_DIR)):
        m = re.fullmatch(r"(\d{4}-\d{2})\.json", fn)
        if m:
            rec = load_month(m.group(1))
            if rec:
                months.append(rec)
    return months


def sf_load_month(month):
    path = os.path.join(SF_DATA_DIR, month + ".json")
    if not os.path.exists(path):
        return None
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def sf_all_months():
    months = []
    for fn in sorted(os.listdir(SF_DATA_DIR)):
        m = re.fullmatch(r"(\d{4}-\d{2})\.json", fn)
        if m:
            rec = sf_load_month(m.group(1))
            if rec:
                months.append(rec)
    return months


def attend_load_month(month):
    path = os.path.join(ATTEND_DATA_DIR, month + ".json")
    if not os.path.exists(path):
        return None
    with open(path, encoding="utf-8") as f:
        return json.load(f)


SALARY_PATH = os.path.join(ATTEND_DATA_DIR, "salary.json")


def load_salaries():
    try:
        with open(SALARY_PATH, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def attend_all_months():
    months = []
    for fn in sorted(os.listdir(ATTEND_DATA_DIR)):
        m = re.fullmatch(r"(\d{4}-\d{2})\.json", fn)
        if m:
            rec = attend_load_month(m.group(1))
            if rec:
                months.append(rec)
    return months


def office_all_months():
    recs = []
    for fn in sorted(os.listdir(OFFICE_DATA_DIR)):
        if fn.endswith(".json"):
            try:
                with open(os.path.join(OFFICE_DATA_DIR, fn), encoding="utf-8") as f:
                    recs.append(json.load(f))
            except (OSError, ValueError):
                pass
    return recs


def reception_all_months():
    recs = []
    for fn in sorted(os.listdir(RECEPTION_DATA_DIR)):
        if fn.endswith(".json"):
            try:
                with open(os.path.join(RECEPTION_DATA_DIR, fn), encoding="utf-8") as f:
                    recs.append(json.load(f))
            except (OSError, ValueError):
                pass
    return recs


class Handler(BaseHTTPRequestHandler):
    server_version = "OfficeAI/1.0"

    def log_message(self, fmt, *args):
        print("[%s] %s" % (datetime.now().strftime("%H:%M:%S"), fmt % args))

    def _json(self, obj, code=200):
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _read_body(self):
        length = int(self.headers.get("Content-Length", 0) or 0)
        return self.rfile.read(length) if length else b""

    def do_OPTIONS(self):
        self.send_response(204)
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET,POST,DELETE,OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.end_headers()

    def do_GET(self):
        path = urlparse(self.path).path
        mod = required_module(path)
        if mod and mod not in (self._session_groups() or []):
            self._json({"ok": False, "msg": "该业务需要授权，请输入访问码"}, 403)
            return
        if path in ("/", "/home", "/home.html"):
            self._serve_file(os.path.join(BASE_DIR, "home.html"), "text/html; charset=utf-8")
        elif path in ("/main", "/index.html"):
            self._serve_file(os.path.join(BASE_DIR, "index.html"), "text/html; charset=utf-8")
        elif path == "/bg.jpg":
            self._serve_file(os.path.join(BASE_DIR, "bg.jpg"), "image/jpeg")
        elif path == "/logo":
            self._serve_logo()
        elif path == "/api/all":
            months = all_months()
            self._json({"ok": True, "months": months})
        elif path == "/api/config":
            cfg = load_config()
            self._json({"ok": True, "llm_configured": bool(cfg.get("llm_base_url") and cfg.get("llm_api_key"))})
        elif path == "/api/llm/stats":
            self._json({"ok": True, "stats": llm_stats()})
        elif path == "/api/feedback/stats":
            self._json({"ok": True, "stats": feedback_stats()})
        elif path.startswith("/api/month/"):
            month = path[len("/api/month/"):]
            rec = load_month(month)
            if rec:
                self._json({"ok": True, "month": rec})
            else:
                self._json({"ok": False, "msg": "未找到该月份数据"}, 404)
        elif path in ("/sf", "/sf.html"):
            self._serve_file(os.path.join(BASE_DIR, "sf.html"), "text/html; charset=utf-8")
        elif path == "/api/sf/all":
            self._json({"ok": True, "months": sf_all_months()})
        elif path == "/api/sf/excel":
            months = sf_all_months()
            if not months:
                self._json({"ok": False, "msg": "暂无顺丰数据"}, 404)
                return
            body = sf_core.build_summary_xlsx(months)
            self.send_response(200)
            self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            self.send_header("Content-Disposition",
                             "attachment; filename=sf_summary.xlsx; "
                             "filename*=UTF-8''%E9%A1%BA%E4%B8%B0%E5%AF%84%E4%BB%B6%E6%B1%87%E6%80%BB.xlsx")
            self.send_header("Cache-Control", "no-store")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
        elif path.startswith("/api/sf/month/"):
            month = path[len("/api/sf/month/"):]
            rec = sf_load_month(month)
            if rec:
                self._json({"ok": True, "month": rec})
            else:
                self._json({"ok": False, "msg": "未找到该月份数据"}, 404)
        elif path == "/api/me":
            self._json({"ok": True, "unlocked": self._session_groups() or []})
        elif path == "/api/logout":
            t = self._cookie_token()
            if t and t in SESSIONS:
                del SESSIONS[t]
                _save_sessions()
            self.send_response(302)
            self.send_header("Set-Cookie", "hf_token=; Path=/; Max-Age=0")
            self.send_header("Location", "/")
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
        elif path in ("/attend", "/attend.html"):
            self._serve_file(os.path.join(BASE_DIR, "attend.html"), "text/html; charset=utf-8")
        elif path == "/api/attend/all":
            self._json({"ok": True, "months": attend_all_months()})
        elif path == "/api/attend/excel_detail":
            self._attend_excel("detail")
        elif path == "/api/attend/excel_summary":
            self._attend_excel("summary")
        elif path == "/api/attend/salary":
            self._json({"ok": True, "salaries": load_salaries()})
        elif path == "/api/attend/deduct":
            qs = parse_qs(urlparse(self.path).query)
            month = (qs.get("month") or [""])[0]
            rec = attend_load_month(month)
            if not rec:
                self._json({"ok": False, "msg": "未找到该月份数据"}, 404)
                return
            self._json({"ok": True, "rows": attend_core.compute_deductions(rec, load_salaries()),
                        "salaries": load_salaries()})
        elif path == "/api/attend/excel_deduct":
            self._attend_excel("deduct")
        elif path.startswith("/api/attend/month/"):
            month = path[len("/api/attend/month/"):]
            rec = attend_load_month(month)
            if rec:
                self._json({"ok": True, "month": rec})
            else:
                self._json({"ok": False, "msg": "未找到该月份数据"}, 404)
        elif path in ("/reception", "/reception.html"):
            self._serve_file(os.path.join(BASE_DIR, "reception.html"), "text/html; charset=utf-8")
        elif path == "/api/audit_supplies/all":
            months = reception_all_months()
            self._json({"ok": True, "months": months, "agg": reception_core.aggregate(months)})
        elif path == "/api/audit_supplies/excel":
            months = reception_all_months()
            if not months:
                self._json({"ok": False, "msg": "暂无接待物品数据"}, 404)
                return
            body = reception_core.build_xlsx(reception_core.aggregate(months))
            self.send_response(200)
            self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            self.send_header("Content-Disposition", 'attachment; filename="reception_summary.xlsx"')
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
        elif path in ("/office", "/office.html"):
            self._serve_file(os.path.join(BASE_DIR, "office.html"), "text/html; charset=utf-8")
        elif path == "/api/office_supplies/all":
            months = office_all_months()
            self._json({"ok": True, "months": months, "agg": office_core.aggregate(months)})
        elif path == "/api/office_supplies/excel":
            months = office_all_months()
            if not months:
                self._json({"ok": False, "msg": "暂无办公用品数据"}, 404)
                return
            body = office_core.build_xlsx(office_core.aggregate(months))
            self.send_response(200)
            self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            self.send_header("Content-Disposition", 'attachment; filename="office_summary.xlsx"')
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
        elif path == "/api/kb/list":
            kb_root = os.path.join(BASE_DIR, "kb")
            items = []
            if os.path.isdir(kb_root):
                for root, _dirs, files in os.walk(kb_root):
                    for fn in files:
                        fp = os.path.join(root, fn)
                        rel = os.path.relpath(fp, kb_root).replace(os.sep, "/")
                        items.append({"name": rel, "size": os.path.getsize(fp)})
                items.sort(key=lambda x: x["name"])
            self._json({"ok": True, "files": items})
        elif path == "/api/kb/file":
            q = parse_qs(urlparse(self.path).query)
            rel = (q.get("name") or [""])[0].replace("\\", "/")
            kb_root = os.path.join(BASE_DIR, "kb")
            fp = os.path.abspath(os.path.join(kb_root, rel))
            ok = rel and os.path.isfile(fp)
            try:
                ok = ok and os.path.commonpath([kb_root, fp]) == kb_root
            except ValueError:
                ok = False
            if not ok:
                self._json({"ok": False, "msg": "file not found"}, 404)
                return
            ctype_map = {".doc": "application/msword",
                         ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                         ".xls": "application/vnd.ms-excel",
                         ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                         ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                         ".pdf": "application/pdf",
                         ".txt": "text/plain; charset=utf-8"}
            ctype = ctype_map.get(os.path.splitext(fp)[1].lower(), "application/octet-stream")
            fn_q = quote(os.path.basename(fp))
            self.send_response(200)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Disposition", "attachment; filename*=UTF-8''" + fn_q)
            self.send_header("Content-Length", str(os.path.getsize(fp)))
            self.end_headers()
            with open(fp, "rb") as f:
                self.wfile.write(f.read())
        else:
            self._json({"ok": False, "msg": "not found"}, 404)

    def _cookie_token(self):
        c = self.headers.get("Cookie") or ""
        for part in c.split(";"):
            k, _, v = part.strip().partition("=")
            if k == "hf_token":
                return v
        return None

    def _session_groups(self):
        t = self._cookie_token()
        return SESSIONS.get(t) if t else None

    def _redirect(self, loc):
        self.send_response(302)
        self.send_header("Location", loc)
        self.send_header("Cache-Control", "no-store")
        self.end_headers()

    def _handle_unlock(self):
        data = json.loads(self._read_body().decode("utf-8") or "{}")
        code = (data.get("code") or "").strip()
        acc = load_access()
        add = []
        if code and code == acc.get("master", ""):
            add = [g["id"] for g in acc.get("protected", [])]
        else:
            for g in acc.get("protected", []):
                if code and code == g.get("code", ""):
                    add = [g["id"]]
                    break
        if not add:
            self._json({"ok": False, "msg": "访问码错误，请联系管理员开通权限"}, 403)
            return
        token = self._cookie_token()
        cur = SESSIONS.get(token) if token else None
        if not cur:
            token = secrets.token_hex(16)
            cur = []
        merged = sorted(set(cur) | set(add))
        SESSIONS[token] = merged
        _save_sessions()
        body = json.dumps({"ok": True, "unlocked": merged},
                          ensure_ascii=False).encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Set-Cookie", "hf_token=%s; Path=/; Max-Age=2592000" % token)
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _serve_logo(self):
        for fn in ("logo.png", "logo.jpg", "logo.jpeg"):
            fp = os.path.join(BASE_DIR, fn)
            if not os.path.exists(fp):
                continue
            with open(fp, "rb") as f:
                head = f.read(4)
            ctype = "image/png" if head == b"\x89PNG" else "image/jpeg"
            self._serve_file(fp, ctype)
            return
        self._json({"ok": False, "msg": "logo missing"}, 404)

    def _serve_file(self, path, ctype):
        try:
            with open(path, "rb") as f:
                body = f.read()
        except OSError:
            self._json({"ok": False, "msg": "file missing"}, 500)
            return
        self.send_response(200)
        self.send_header("Content-Type", ctype)
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_DELETE(self):
        path = urlparse(self.path).path
        mod = required_module(path)
        if mod and mod not in (self._session_groups() or []):
            self._json({"ok": False, "msg": "该业务需要授权，请输入访问码"}, 403)
            return
        if path.startswith("/api/month/"):
            month = path[len("/api/month/"):]
            if not re.fullmatch(r"\d{4}-\d{2}", month):
                self._json({"ok": False, "msg": "月份格式错误"}, 400)
                return
            fp = os.path.join(DATA_DIR, month + ".json")
            if os.path.exists(fp):
                os.remove(fp)
            self._json({"ok": True})
        elif path.startswith("/api/sf/month/"):
            month = path[len("/api/sf/month/"):]
            if not re.fullmatch(r"\d{4}-\d{2}", month):
                self._json({"ok": False, "msg": "月份格式错误"}, 400)
                return
            fp = os.path.join(SF_DATA_DIR, month + ".json")
            if os.path.exists(fp):
                os.remove(fp)
            self._json({"ok": True})
        elif path.startswith("/api/attend/month/"):
            month = path[len("/api/attend/month/"):]
            if not re.fullmatch(r"\d{4}-\d{2}", month):
                self._json({"ok": False, "msg": "月份格式错误"}, 400)
                return
            fp = os.path.join(ATTEND_DATA_DIR, month + ".json")
            if os.path.exists(fp):
                os.remove(fp)
            self._json({"ok": True})
        elif path.startswith("/api/office_supplies/month/"):
            month = path[len("/api/office_supplies/month/"):]
            if not re.fullmatch(r"\d{4}-\d{2}", month):
                self._json({"ok": False, "msg": "月份格式错误"}, 400)
                return
            fp = os.path.join(OFFICE_DATA_DIR, month + ".json")
            if os.path.exists(fp):
                os.remove(fp)
            self._json({"ok": True})
        elif path.startswith("/api/audit_supplies/month/"):
            month = path[len("/api/audit_supplies/month/"):]
            if not re.fullmatch(r"\d{4}-\d{2}", month):
                self._json({"ok": False, "msg": "月份格式错误"}, 400)
                return
            fp = os.path.join(RECEPTION_DATA_DIR, month + ".json")
            if os.path.exists(fp):
                os.remove(fp)
            self._json({"ok": True})
        else:
            self._json({"ok": False, "msg": "not found"}, 404)

    def do_POST(self):
        path = urlparse(self.path).path
        if path == "/api/unlock":
            try:
                self._handle_unlock()
            except Exception as e:
                self._json({"ok": False, "msg": "处理失败：%s" % e}, 500)
            return
        mod = required_module(path)
        if mod and mod not in (self._session_groups() or []):
            self._json({"ok": False, "msg": "该业务需要授权，请输入访问码"}, 403)
            return
        try:
            if path == "/api/audit":
                self._handle_audit()
            elif path == "/api/sf/audit":
                self._handle_sf_audit()
            elif path == "/api/attend/audit":
                self._handle_attend_audit()
            elif path == "/api/office_supplies/audit":
                self._handle_office_audit()
            elif path == "/api/audit_supplies/audit":
                self._handle_reception_audit()
            elif path == "/api/attend/salary":
                self._handle_attend_salary()
            elif path == "/api/attend/salary_import":
                self._handle_attend_salary_import()
            elif path == "/api/llm_report":
                self._handle_llm_report()
            elif path == "/api/kb/ask":
                self._handle_kb_ask()
            elif path == "/api/agent":
                self._handle_agent()
            elif path == "/api/feedback":
                self._handle_feedback()
            else:
                self._json({"ok": False, "msg": "not found"}, 404)
        except Exception as e:
            self._json({"ok": False, "msg": "处理失败：%s" % e}, 500)

    def _handle_audit(self):
        data = json.loads(self._read_body().decode("utf-8"))
        month = (data.get("month") or "").strip()
        if not re.fullmatch(r"\d{4}-\d{2}", month):
            self._json({"ok": False, "msg": "月份格式应为 YYYY-MM"}, 400)
            return
        bill_b64 = data.get("bill_b64") or ""
        appr_b64 = data.get("approval_b64") or ""
        if not bill_b64:
            self._json({"ok": False, "msg": "请上传携程账单 xlsx"}, 400)
            return
        bill_text = xlsx_reader.xlsx_to_markdown(base64.b64decode(bill_b64))
        appr_text = xlsx_reader.xlsx_to_markdown(base64.b64decode(appr_b64)) if appr_b64 else ""
        out = audit_core.main(bill_text, appr_text)
        result_obj = json.loads(out["result"])
        rec = {
            "month": month,
            "saved_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "dept_csv": out["dept_summary_csv"],
            "audit_summary": out["audit_summary"],
            "result": result_obj,
        }
        with open(os.path.join(DATA_DIR, month + ".json"), "w", encoding="utf-8") as f:
            json.dump(rec, f, ensure_ascii=False)
        rec["dept_rows"] = parse_dept_csv(out["dept_summary_csv"])
        self._json({"ok": True, "month": rec})

    def _handle_sf_audit(self):
        data = json.loads(self._read_body().decode("utf-8"))
        month = (data.get("month") or "").strip()
        bill_b64 = data.get("bill_b64") or ""
        appr_b64 = data.get("approval_b64") or ""
        if not bill_b64:
            self._json({"ok": False, "msg": "请上传顺丰账单 xlsx"}, 400)
            return
        if appr_b64:
            records, person_dept = sf_core.parse_approval(base64.b64decode(appr_b64))
        else:
            records, person_dept = [], {}
        res = sf_core.audit_month(base64.b64decode(bill_b64), records, person_dept,
                                  file_name=(data.get("bill_name") or ""), month_hint=month)
        rec = dict(res)
        rec["saved_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        rec["source"] = {"bill": data.get("bill_name") or "", "approval": data.get("approval_name") or ""}
        with open(os.path.join(SF_DATA_DIR, rec["month"] + ".json"), "w", encoding="utf-8") as f:
            json.dump(rec, f, ensure_ascii=False)
        self._json({"ok": True, "month": rec})

    def _handle_attend_audit(self):
        data = json.loads(self._read_body().decode("utf-8"))
        b64 = data.get("report_b64") or ""
        if not b64:
            self._json({"ok": False, "msg": "请上传打卡日报 xlsx"}, 400)
            return
        rows = attend_core.parse_report(base64.b64decode(b64))
        rec = attend_core.compute_month(rows)
        hint = (data.get("month_hint") or "").strip()
        if re.fullmatch(r"\d{4}-\d{2}", hint):
            rec["month"] = hint
        rec["saved_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        rec["source"] = data.get("file_name") or ""
        with open(os.path.join(ATTEND_DATA_DIR, rec["month"] + ".json"), "w", encoding="utf-8") as f:
            json.dump(rec, f, ensure_ascii=False)
        self._json({"ok": True, "month": rec})

    def _handle_reception_audit(self):
        data = json.loads(self._read_body().decode("utf-8"))
        b64 = data.get("file_b64") or ""
        if not b64:
            self._json({"ok": False, "msg": "请上传出库表 xls/xlsx"}, 400)
            return
        fname = data.get("file_name") or ""
        hint = (data.get("month_hint") or "").strip()
        month = hint if re.fullmatch(r"\d{4}-\d{2}", hint) else ""
        label = (data.get("label") or "").strip()
        if not month:
            m1 = re.search(r"(\d{4})\D{0,2}(\d{1,2})月", fname)
            if m1:
                month = "%s-%02d" % (m1.group(1), int(m1.group(2)))
        if not month:
            self._json({"ok": False, "msg": "请填写月份（如 2026-08）"}, 400)
            return
        if not label:
            label = "%d月" % int(month[5:7])
        rec = reception_core.parse_reception(base64.b64decode(b64), fname)
        rec["month"] = month
        rec["label"] = label
        rec["saved_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        rec["source"] = fname
        with open(os.path.join(RECEPTION_DATA_DIR, month + ".json"), "w", encoding="utf-8") as f:
            json.dump(rec, f, ensure_ascii=False)
        self._json({"ok": True, "month": month})

    def _handle_office_audit(self):
        data = json.loads(self._read_body().decode("utf-8"))
        b64 = data.get("file_b64") or ""
        if not b64:
            self._json({"ok": False, "msg": "请上传申购汇总表 xlsx"}, 400)
            return
        fname = data.get("file_name") or ""
        hint = (data.get("month_hint") or "").strip()
        month = hint if re.fullmatch(r"\d{4}-\d{2}", hint) else ""
        label = (data.get("label") or "").strip()
        if not month:
            m1 = re.search(r"(\d{4})\D{0,2}(\d{1,2})月", fname)
            if m1:
                month = "%s-%02d" % (m1.group(1), int(m1.group(2)))
        if not month:
            self._json({"ok": False, "msg": "请填写月份（如 2026-09）"}, 400)
            return
        if not label:
            m2 = re.search(r"(\d{1,2})-(\d{1,2})月", fname)
            label = ("%d-%d月" % (int(m2.group(1)), int(m2.group(2)))) if m2 else ("%d月" % int(month[5:7]))
        rec = office_core.parse_workbook(base64.b64decode(b64), fname)
        rec["month"] = month
        rec["label"] = label
        rec["saved_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        rec["source"] = fname
        with open(os.path.join(OFFICE_DATA_DIR, month + ".json"), "w", encoding="utf-8") as f:
            json.dump(rec, f, ensure_ascii=False)
        self._json({"ok": True, "month": month})

    def _attend_excel(self, kind):
        qs = parse_qs(urlparse(self.path).query)
        month = (qs.get("month") or [""])[0]
        rec = attend_load_month(month) if re.fullmatch(r"\d{4}-\d{2}", month or "") else None
        if not rec:
            self._json({"ok": False, "msg": "未找到该月份考勤数据"}, 404)
            return
        if kind == "detail":
            body = attend_core.build_detail_xlsx(rec)
        elif kind == "summary":
            body = attend_core.build_summary_xlsx(rec)
        else:
            body = attend_core.build_deduct_xlsx(rec, load_salaries())
        fname = {"detail": "考勤异常复核明细_%s.xlsx", "summary": "考勤异常汇总_%s.xlsx",
                 "deduct": "考勤扣款汇总_%s.xlsx"}[kind] % month
        self.send_response(200)
        self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        self.send_header("Content-Disposition",
                         "attachment; filename=attend_%s_%s.xlsx; filename*=UTF-8''%s" % (kind, month, quote(fname)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _handle_attend_salary_import(self):
        data = json.loads(self._read_body().decode("utf-8"))
        b64 = data.get("file_b64") or ""
        if not b64:
            self._json({"ok": False, "msg": "请选择基本工资名单文件"}, 400)
            return
        try:
            imported = attend_core.parse_salary_list(base64.b64decode(b64), data.get("file_name") or "")
        except ValueError as e:
            self._json({"ok": False, "msg": str(e)}, 200)
            return
        merged = load_salaries()
        merged.update(imported)
        with open(SALARY_PATH, "w", encoding="utf-8") as f:
            json.dump(merged, f, ensure_ascii=False, indent=2)
        self._json({"ok": True, "count": len(imported), "total": len(merged)})

    def _handle_attend_salary(self):
        data = json.loads(self._read_body().decode("utf-8"))
        sal = data.get("salaries") or {}
        clean = {}
        for k, v in sal.items():
            try:
                clean[str(k).strip()] = float(v)
            except (TypeError, ValueError):
                continue
        with open(SALARY_PATH, "w", encoding="utf-8") as f:
            json.dump(clean, f, ensure_ascii=False, indent=2)
        self._json({"ok": True, "count": len(clean)})

    def _handle_llm_report(self):
        import urllib.request
        cfg = load_config()
        if not (cfg.get("llm_base_url") and cfg.get("llm_api_key")):
            self._json({"ok": False, "msg": "未配置 LLM。在 config.json 中填写 llm_base_url / llm_api_key / llm_model 后重试。"}, 200)
            return
        data = json.loads(self._read_body().decode("utf-8") or "{}")
        month = (data.get("month") or "").strip()
        rec = load_month(month) if month else None
        if not rec:
            months = all_months()
            rec = months[-1] if months else None
        if not rec:
            self._json({"ok": False, "msg": "暂无审核数据"}, 400)
            return
        policy = ""
        if cfg.get("policy_docx_path"):
            policy = read_docx_text(cfg["policy_docx_path"])
        employees = rec["result"].get("employees", {})
        brief = []
        for emp in employees.values():
            segs = "; ".join("%s~%s %s [%s]" % (s["start_date"], s["end_date"], "、".join(s["cities"]), s["status"]) for s in emp["trip_segments"])
            brief.append("%s（%s，%.2f元）：%s" % (emp["name"], emp["department"], emp["total_amount"], segs))
        user_prompt = (
            "以下是 %s 月差旅审核程序化结果：\n%s\n\n异常提示：\n%s\n\n逐人行程：\n%s\n\n差旅制度全文：\n%s\n\n"
            "请依据制度逐人给出合规结论（交通/住宿/补贴是否超标、行程是否闭环、有无未审批出行），"
            "并输出审核报告。金额数字必须直接引用上述数据，不得自行计算。" % (
                rec["month"], rec["audit_summary"],
                "\n".join(rec["result"].get("anomalies", [])) or "无",
                "\n".join(brief), policy or "（未提供）"))
        try:
            text = llm_chat([
                {"role": "system", "content": "你是企业差旅报销合规审核助手，输出结构化审核报告，引用制度条款。"},
                {"role": "user", "content": user_prompt},
            ], 0.2, task="llm_report")
            self._json({"ok": True, "report": text})
        except Exception as e:
            self._json({"ok": False, "msg": "大模型调用失败：%s" % e}, 200)

    def _handle_kb_ask(self):
        import urllib.request
        cfg = load_config()
        if not (cfg.get("llm_base_url") and cfg.get("llm_api_key")):
            self._json({"ok": False, "msg": "大模型尚未配置（config.json 中填写 llm_base_url / llm_api_key / llm_model）"}, 200)
            return
        data = json.loads(self._read_body().decode("utf-8") or "{}")
        q = (data.get("q") or "").strip()
        history = data.get("history") or []
        if not q:
            self._json({"ok": False, "msg": "请输入问题"}, 200)
            return
        clean_hist = [h.get("content", "") for h in history[-2:]
                      if isinstance(h, dict) and h.get("role") == "user" and (h.get("content") or "").strip()]
        retrieve_text = q + " " + " ".join(clean_hist)
        r = kb_retrieve(q + " " + " ".join(clean_hist))
        if r["confidence"] < 1.0 and not history:
            self._json({"ok": True, "sources": [], "answer":
                        "公司知识库中暂无与该问题相关的资料，无法给出可靠回答。"
                        "可以换一种问法，或先将相关文件导入知识库后再提问。"})
            return
        sources = r["sources"]
        ctx = r["ctx"]
        messages = [{"role": "system", "content": "你是企业内部知识库AI助手。以下为公司知识库文件内容，请只依据这些内容回答员工的问题；用简体中文，条理清晰、简洁明了；如果资料中没有相关内容，直接说明“公司资料中暂无相关记载”，不要编造。\n\n公司知识库内容：\n" + ctx}]
        for h in history[-6:]:
            if isinstance(h, dict) and h.get("role") in ("user", "assistant") and (h.get("content") or "").strip():
                messages.append({"role": h["role"], "content": h["content"][:2000]})
        messages.append({"role": "user", "content": q})
        try:
            text = llm_chat(messages, 0.3, task="kb_ask")
            self._json({"ok": True, "answer": text, "sources": sources})
        except Exception as e:
            self._json({"ok": False, "msg": "大模型调用失败：%s" % e}, 200)



    def _handle_agent(self):
        cfg = load_config()
        if not (cfg.get("llm_base_url") and cfg.get("llm_api_key")):
            self._json({"ok": False, "msg": "未配置LLM，config.json中填写llm_base_url / llm_api_key / llm_model后使用Agent"}, 200)
            return
        data = json.loads(self._read_body().decode("utf-8") or "{}")
        q = (data.get("q") or "").strip()
        if not q:
            self._json({"ok": False, "msg": "请输入问题"}, 200)
            return
        try:
            r = agent_core.run_agent(q, llm_chat, build_agent_tools())
            self._json({"ok": True, "answer": r["answer"], "sources": r["sources"], "steps": r["steps"]})
        except Exception as e:
            self._json({"ok": False, "msg": "大模型调用失败：%s" % e}, 200)

    def _handle_feedback(self):
        data = json.loads(self._read_body().decode("utf-8") or "{}")
        rating = 1 if data.get("rating") == 1 else -1
        log_feedback({"ts": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                      "task": data.get("task") or "chat",
                      "q": (data.get("q") or "")[:200],
                      "rating": rating,
                      "comment": (data.get("comment") or "")[:200]})
        self._json({"ok": True})


def main():
    server = ThreadingHTTPServer((HOST, PORT), Handler)
    print("=" * 60)
    print("企业智能办公平台服务已启动：http://%s:%d" % (HOST, PORT))
    print("数据目录：%s" % DATA_DIR)
    print("按 Ctrl+C 停止")
    print("=" * 60)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n服务已停止")


if __name__ == "__main__":
    main()
