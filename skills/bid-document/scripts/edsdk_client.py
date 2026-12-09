# -*- coding: utf-8 -*-
"""
edsdk_client.py — editor_sdk 的统一调用客户端（bid-document scripts 共享）

约定（全部来自实测，勿凭想象修改）:
  - edsdk.py 位于 WorkBuddy 内置技能目录，HTTP 直连 127.0.0.1:39099-39108
  - open_file 对新文件可能返回流式文本（非 JSON），file_id 藏在 "file_id=..." 行且等于文件路径
  - 所有 begin/end/idx 都是 GCP（UTF-16 code unit）坐标，必须来自查询结果，禁止手算
  - doc_resolve_document_structure 只有 Paragraph/Heading/Table 节点，text 仅 preview，无 run 级信息
  - 编辑完必须 save_file + close_file（实例空闲 60 秒自动释放，旧实例 save 会静默失败）
"""
import subprocess, json, os, re, sys, glob

# ---- edsdk.py 自动发现（2026-10-17）----
# 教训：插件目录名随版本改名（tencent-local-office-edit → workbuddy-local-office-edit）
# 且缓存目录带版本后缀（5.8.3-wb.xxx），写死路径必然失效。按优先级自动发现：
#   1) 环境变量 EDSDK_PATH
#   2) 已知安装位置候选（含新旧目录名）
#   3) 用户级插件缓存 glob（按 mtime 取最新版本）
_ED_CANDIDATES = [
    r"D:/Program Files (x86)/WorkBuddy/resources/app.asar.unpacked/resources/plugins/workbuddy-builtin/skills/workbuddy-local-office-edit/edsdk.py",
    r"D:/Program Files (x86)/WorkBuddy/resources/app.asar.unpacked/resources/plugins/workbuddy-builtin/skills/tencent-local-office-edit/edsdk.py",
]
_ED_GLOBS = [
    os.path.expanduser("~/.workbuddy/plugins/cache/workbuddy-builtin/skill-workbuddy-local-office-edit/*/edsdk.py"),
    os.path.expanduser("~/.workbuddy/plugins/cache/workbuddy-builtin/skill-tencent-local-office-edit/*/edsdk.py"),
]


def find_edsdk():
    """自动发现 edsdk.py。优先环境变量 → 已知候选 → glob 缓存（取最新）。找不到返回 None。"""
    env = os.environ.get("EDSDK_PATH")
    if env and os.path.exists(env):
        return env
    for p in _ED_CANDIDATES:
        if os.path.exists(p):
            return p
    hits = []
    for pat in _ED_GLOBS:
        hits.extend(glob.glob(pat))
    if hits:
        hits.sort(key=lambda p: os.path.getmtime(p), reverse=True)
        return hits[0]
    return None


DEFAULT_ED = find_edsdk() or _ED_CANDIDATES[0]


class Edsdk:
    def __init__(self, ed_path=None):
        self.ed = ed_path or os.environ.get("EDSDK_PATH", DEFAULT_ED)

    def call(self, tool, args):
        p = subprocess.run(
            [sys.executable, self.ed, "call", tool, "--json", json.dumps(args, ensure_ascii=False)],
            capture_output=True, timeout=180)
        out = p.stdout.decode("utf-8", "ignore")
        try:
            return json.loads(out)
        except Exception:
            return {"_raw": out[:300], "_err": p.stderr.decode("utf-8", "ignore")[:200]}

    def open(self, doc_path):
        """open_file 并解析 file_id（含流式回包兼容）。失败返回 None。"""
        r = self.call("open_file", {"file_path": os.path.abspath(doc_path), "open_with_existing": True})
        fid = r.get("file_id")
        if not fid:
            m = re.search(r"file_id=([^\r\n]+)", r.get("_raw", ""))
            fid = m.group(1).strip() if m else None
        return fid

    def finish(self, fid, save=True):
        """收尾：save + close。返回 (saved, closed)。"""
        saved = closed = False
        if save:
            rs = self.call("save_file", {"file_id": fid})
            saved = not (rs.get("error") or rs.get("_err"))
        rc = self.call("close_file", {"file_id": fid})
        closed = not (rc.get("error") or rc.get("_err"))
        return saved, closed


def load_json(path):
    with open(path, encoding="utf-8-sig") as f:
        return json.load(f)


def emit(report, report_path, n_fail, n_skip):
    """统一输出：逐行日志已打印，末尾 REPORT_JSON 行 + 可选报告文件 + 退出码。"""
    js = json.dumps(report, ensure_ascii=False)
    print("REPORT_JSON: %s" % js)
    if report_path:
        with open(report_path, "w", encoding="utf-8") as f:
            f.write(js)
    sys.exit(2 if n_fail else (1 if n_skip else 0))
