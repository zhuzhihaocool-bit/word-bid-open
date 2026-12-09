#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""bid_state.py — 投标项目状态中枢（跨会话交接 + 模块库）

用法:
  python bid_state.py status                    # 看板：模块/状态/待决
  python bid_state.py slice M2                  # 输出本模块的「开场上下文包」（可直接粘贴）
  python bid_state.py set M2 doing              # 回写状态 todo|doing|blocked|done
  python bid_state.py note M2 "负责人仍未定"     # 追加待决问题
  python bid_state.py check                     # 一致性检查
  python bid_state.py profiles                  # 列出可用模块库
  python bid_state.py add-module M51 "澄清答疑"  # 给本项目加自定义模块

模块来源：项目 state.yaml 的 modules 为主，缺失字段由 project.profile 指向的
模块库（module_profiles/<name>.yaml，可 extends 继承）补齐；项目独有模块追加在后。
state.yaml 默认从当前目录向上查找 04-过程文档/state.yaml，也可 --state 指定。
"""
import argparse
import datetime as dt
import os
import re
import sys

try:
    import yaml
except ImportError:
    sys.exit("需要 pyyaml：pip install pyyaml")

VALID = ("todo", "doing", "blocked", "done")
MARK = {"done": "[OK]", "doing": "[..]", "blocked": "[!!]", "todo": "[  ]"}

SKILL_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PROFILE_DIR = os.path.join(SKILL_DIR, "module_profiles")


def dwidth(s):
    return sum(2 if ord(c) > 127 else 1 for c in str(s))


def pad(s, w):
    s = str(s)
    return s + " " * max(0, w - dwidth(s))


def find_state(explicit=None):
    if explicit:
        return os.path.abspath(explicit)
    cur = os.path.abspath(os.getcwd())
    while True:
        for rel in (os.path.join("04-过程文档", "state.yaml"), "state.yaml"):
            cand = os.path.join(cur, rel)
            if os.path.isfile(cand):
                return cand
        parent = os.path.dirname(cur)
        if parent == cur:
            sys.exit("未找到 state.yaml，请用 --state 指定，或在项目目录内运行")
        cur = parent


def _read_yaml(path):
    with open(path, encoding="utf-8") as f:
        return yaml.safe_load(f) or {}


def load(path):
    return _read_yaml(path)


def root_of(data, state_path):
    root = (data.get("project") or {}).get("root")
    if root and os.path.isdir(root):
        return root
    return os.path.dirname(os.path.dirname(state_path))


def abspath(root, rel):
    if not rel:
        return None
    return os.path.normpath(os.path.join(root, str(rel).replace("/", os.sep)))


# ---------------- 模块库（profile）----------------

def load_profile(name, _seen=None):
    """返回 (profile_dict, modules_list)；支持 extends 继承（防循环）"""
    if not name:
        return {}, []
    _seen = _seen or set()
    if name in _seen:
        sys.exit(f"模块库循环引用：{name}")
    _seen.add(name)
    p = os.path.join(PROFILE_DIR, f"{name}.yaml")
    if not os.path.isfile(p):
        sys.exit(f"模块库不存在：{p}（可用：{', '.join(list_profiles())}）")
    d = _read_yaml(p)
    mods = []
    if d.get("extends"):
        _, pmods = load_profile(str(d.get("extends")), _seen)
        mods.extend(pmods)
    mods.extend(d.get("modules") or [])
    return d, mods


def list_profiles():
    if not os.path.isdir(PROFILE_DIR):
        return []
    return [f[:-5] for f in sorted(os.listdir(PROFILE_DIR))
            if f.endswith(".yaml") and not f.startswith("_")]


def _idkey(m):
    """按编号数字排序：M0 → M1..M5 → M6 汇编 → M7 终审；无数字的排最后"""
    digits = re.findall(r"\d+", str(m.get("id")))
    return (0, int(digits[0])) if digits else (1, 0)


def merge_modules(data):
    """项目 modules 覆盖同名模块库项；模块库提供默认值，项目独有模块一并纳入。
    最终顺序按编号数字（编号即流程顺序），不按文件书写顺序。"""
    prof = (data.get("project") or {}).get("profile")
    _, tmods = load_profile(prof)
    tnorm = {str(m.get("id")).upper(): m for m in tmods}
    proj = data.get("modules") or []
    pmap = {str(m.get("id")).upper(): m for m in proj}
    merged = []
    for mid, tpl in tnorm.items():
        base = dict(tpl)
        if mid in pmap:
            base.update(pmap[mid])
        base["id"] = mid
        merged.append(base)
    for m in proj:
        mid = str(m.get("id")).upper()
        if mid not in tnorm:
            merged.append(dict(m))
    merged.sort(key=_idkey)
    return merged


def getmod(data, mid):
    mods = merge_modules(data)
    for m in mods:
        if str(m.get("id")).upper() == mid.upper():
            return m
    sys.exit(f"没有模块 {mid}；可选：{', '.join(str(m.get('id')) for m in mods)}")


def days_left(data):
    t = (data.get("project") or {}).get("open_time")
    if not t:
        return None
    try:
        s = str(t)
        if s.endswith("+08:00"):
            s = s[:-6]
        return (dt.datetime.fromisoformat(s) - dt.datetime.now()).days
    except Exception:
        return None


# ---------------- yaml 文本生成 ----------------

def _yscalar(v):
    s = str(v)
    if not s or re.search(r":\s|^\s*[-#\[\]{}&*!|>'\"%@`]|\s$", s):
        return '"' + s.replace("\\", "\\\\").replace('"', '\\"') + '"'
    return s


def render_module_block(mod, ind="  "):
    L = [f"{ind}- id: {mod.get('id')}\n",
         f"{ind}  name: {_yscalar(mod.get('name') or '')}\n",
         f"{ind}  agent: {_yscalar(mod.get('agent') or '未指派')}\n",
         f"{ind}  state: {mod.get('state') or 'todo'}\n"]
    for key in ("req_ids", "inputs", "outputs"):
        vals = mod.get(key) or []
        if vals:
            L.append(f"{ind}  {key}:\n")
            L.extend(f"{ind}    - {_yscalar(v)}\n" for v in vals)
        else:
            L.append(f"{ind}  {key}: []\n")
    ho = mod.get("handoff")
    L.append(f"{ind}  handoff: {_yscalar(ho) if ho else 'null'}\n")
    md = mod.get("must_do") or []
    if md:
        L.append(f"{ind}  must_do:\n")
        L.extend(f"{ind}    - {_yscalar(x)}\n" for x in md)
    else:
        L.append(f"{ind}  must_do: []\n")
    qs = mod.get("open_questions") or []
    if qs:
        L.append(f"{ind}  open_questions:\n")
        L.extend(f"{ind}    - {_yscalar(q)}\n" for q in qs)
    else:
        L.append(f"{ind}  open_questions: []\n")
    return L


def _insert_at_modules_end(lines, new_lines):
    """把新模块块插到 modules: 顶层块的末尾（下一个顶层键之前）"""
    start = None
    for i, ln in enumerate(lines):
        if re.match(r"^modules:\s*$", ln):
            start = i
            break
    if start is None:
        lines.append("\nmodules:\n")
        lines.extend(new_lines)
        return lines
    end = len(lines)
    for j in range(start + 1, len(lines)):
        if re.match(r"^\S", lines[j]) and not lines[j].startswith("#"):
            end = j
            break
    ins = end
    while ins > start + 1 and not lines[ins - 1].strip():
        ins -= 1
    out = lines[:ins]
    if out and not out[-1].endswith("\n"):
        out[-1] += "\n"
    out.extend(new_lines)
    if ins < len(lines):
        out.append("\n")
    out.extend(lines[ins:])
    return out


def _materialize(state_path, data, mid, fields=None):
    """把模块定义写入项目 state.yaml（模块库里的模块需物化后才能逐项改）"""
    mod = dict(getmod(data, mid))
    if fields:
        mod.update(fields)
    lines = open(state_path, encoding="utf-8").readlines()
    lines = _insert_at_modules_end(lines, render_module_block(mod))
    open(state_path, "w", encoding="utf-8").writelines(lines)


def _block_range(lines, mid):
    pat = re.compile(r"^\s*-\s*id:\s*" + re.escape(str(mid)) + r"\s*$", re.I)
    start = None
    for i, ln in enumerate(lines):
        if pat.match(ln.rstrip("\n")):
            start = i
            break
    if start is None:
        return None
    end = len(lines)
    for j in range(start + 1, len(lines)):
        if re.match(r"^\s*-\s*id:\s*\S+", lines[j]):
            end = j
            break
    return start, end


# ---------------- commands ----------------

def cmd_status(data, root):
    p = data.get("project") or {}
    dl = days_left(data)
    print(f"\n{pad('项目', 8)}{p.get('name')}  ({p.get('code')})")
    print(f"{pad('开标', 8)}{p.get('open_time')}" + (f"   距今 {dl} 天" if dl is not None else ""))
    print(f"{pad('评分', 8)}{p.get('scoring') or '—'}")
    print(f"{pad('模块库', 8)}{p.get('profile') or '（未指定，仅用项目自定义模块）'}")
    print()
    mods = merge_modules(data)
    print(pad("ID", 4) + pad("模块", 14) + pad("状态", 12) + "归口")
    print("-" * 72)
    for m in mods:
        st = str(m.get("state"))
        print(pad(m.get("id"), 4) + pad(m.get("name"), 14)
              + pad(MARK.get(st, "?") + " " + st, 12) + str(m.get("agent") or ""))
    print("-" * 72)
    open_q = [(m.get("id"), q) for m in mods for q in (m.get("open_questions") or [])]
    if open_q:
        print(f"\n待决 {len(open_q)} 项：")
        for mid, q in open_q:
            print(f"  {pad(mid, 4)}{q}")
    else:
        print("\n无待决项。")
    print()


def cmd_slice(data, root, mid):
    m = getmod(data, mid)
    p = data.get("project") or {}
    dl = days_left(data)
    L = [f"# 开场上下文包 · {m.get('id')} {m.get('name')}", ""]
    L.append(f"项目：{p.get('name')}（{p.get('code')}）｜开标 {p.get('open_time')}"
             + (f"，距今 {dl} 天" if dl is not None else ""))
    L.append(f"你负责：{m.get('id')} {m.get('name')}　归口：{m.get('agent')}")
    L.append(f"覆盖要求：{', '.join(str(x) for x in (m.get('req_ids') or [])) or '—'}")
    L.append("")
    L.append("## 必做（招标口径，逐条落实）")
    for x in m.get("must_do") or []:
        L.append(f"- {x}")
    L.append("")
    L.append("## 只读这些上下文（其余一律不读，尤其不要整篇读招标文件）")
    ins = m.get("inputs") or []
    if not ins:
        L.append("- （本模块未指定 inputs，请先在 state.yaml 补齐）")
    for rel in ins:
        fp = abspath(root, rel)
        mark = "存在" if (fp and os.path.exists(fp)) else "缺失"
        L.append(f"- [{mark}] {rel}")
    L.append("")

    ho = m.get("handoff")
    hp = abspath(root, ho) if ho else None
    if hp and os.path.isfile(hp):
        L.append(f"## 上次交接单（**先读这段**，它比 inputs 更省时间）　来源：{ho}")
        try:
            txt = open(hp, encoding="utf-8").read().strip()
        except Exception:
            txt = ""
        if txt:
            rows = txt.split("\n")
            if len(rows) > 120:
                rows = rows[:120] + ["…（已截断，全文见交接单文件）"]
            L.extend(rows)
        else:
            L.append("（交接单为空）")
        L.append("")

    sib = [x for x in merge_modules(data)
           if x.get("id") != m.get("id") and x.get("state") == "done" and (x.get("outputs") or [])]
    if sib:
        L.append("## 上游已完成产出（交叉引用口径时读这里，不要读对方过程稿）")
        for x in sib:
            for o in x.get("outputs") or []:
                L.append(f"- {x.get('id')} {x.get('name')} → {o}")
        L.append("")
    if m.get("open_questions"):
        L.append("## 待决（动手前先确认，或标注\"拟\"）")
        for q in m.get("open_questions"):
            L.append(f"- {q}")
        L.append("")
    L.append("## 收尾动作（本会话必须执行，否则下一会话接不上）")
    L.append(f"1. 写交接单：{m.get('handoff') or '（未设）'}")
    L.append("   内容：产出文件绝对路径 / 页数 / 覆盖的 req_ids / 未解决缺口 / 下一步")
    L.append(f"2. 回写状态：python bid_state.py set {m.get('id')} done")
    L.append(f"3. 未关闭的问题：python bid_state.py note {m.get('id')} \"...\"")
    print("\n".join(L))
    print()


def cmd_set(state_path, data, mid, st):
    if st not in VALID:
        sys.exit(f"状态只能是 {VALID}")
    getmod(data, mid)
    lines = open(state_path, encoding="utf-8").readlines()
    rg = _block_range(lines, mid)
    if not rg:
        _materialize(state_path, data, mid, {"state": st})
        print(f"{mid} 来自模块库，已物化到 state.yaml 并置为 {st}")
        return
    a, b = rg
    for i in range(a, b):
        if re.match(r"^\s{4}state:\s*", lines[i]):
            lines[i] = f"    state: {st}\n"
            open(state_path, "w", encoding="utf-8").writelines(lines)
            print(f"{mid} → {st}")
            return
    sys.exit(f"模块 {mid} 缺少 state: 字段")


def cmd_note(state_path, data, mid, text):
    lines = open(state_path, encoding="utf-8").readlines()
    rg = _block_range(lines, mid)
    if not rg:
        _materialize(state_path, data, mid, {"open_questions": [text]})
        print(f"{mid} 来自模块库，已物化并追加待决：{text}")
        return
    a, b = rg
    q = '"' + text.replace('"', "'") + '"'
    for i in range(a, b):
        if re.match(r"^\s{4}open_questions:\s*", lines[i]):
            if re.match(r"^\s{4}open_questions:\s*\[\]\s*$", lines[i]):
                lines[i] = "    open_questions:\n"
                lines.insert(i + 1, f"      - {q}\n")
            else:
                last = i
                for j in range(i + 1, b):
                    if re.match(r"^\s{6}-\s+", lines[j]):
                        last = j
                    elif lines[j].strip() and not lines[j].lstrip().startswith("-"):
                        break
                lines.insert(last + 1, f"      - {q}\n")
            open(state_path, "w", encoding="utf-8").writelines(lines)
            print(f"{mid} 追加待决：{text}")
            return
    sys.exit(f"模块 {mid} 缺少 open_questions: 字段（可用 set 物化后再试）")


def cmd_profiles(data):
    prof = (data.get("project") or {}).get("profile")
    print("\n可用模块库（module_profiles/）：")
    for name in list_profiles():
        d, mods = load_profile(name)
        mark = "  ← 本项目" if name == prof else ""
        ids = ", ".join(str(m.get("id")) for m in sorted(mods, key=_idkey))
        print(f"  {pad(name, 20)}{pad(d.get('display_name') or '', 20)}[{ids}]{mark}")
    print()


def cmd_add_module(state_path, mid, name, agent):
    lines = open(state_path, encoding="utf-8").readlines()
    if _block_range(lines, mid):
        sys.exit(f"模块 {mid} 已存在")
    mod = {"id": mid, "name": name, "agent": agent or "未指派", "state": "todo",
           "req_ids": [], "inputs": [], "outputs": [],
           "handoff": f"04-过程文档/modules/{mid}-{name}.md",
           "must_do": [], "open_questions": []}
    lines = _insert_at_modules_end(lines, render_module_block(mod))
    open(state_path, "w", encoding="utf-8").writelines(lines)
    print(f"已新增模块 {mid} {name}（请补 must_do / inputs 后再开工）")


def cmd_init(a):
    """在项目根生成 state.yaml 骨架（模块由 profile 展开，inputs/must_do 从库带出）"""
    root = os.path.abspath(a.root or os.getcwd())
    state_dir = os.path.join(root, "04-过程文档")
    state_path = os.path.join(state_dir, "state.yaml")
    if os.path.exists(state_path) and not a.force:
        sys.exit(f"已存在 {state_path}；要重建请加 --force（会覆盖现有进度）")
    prof = a.profile or "appraisal-library"
    _, mods = load_profile(prof)
    os.makedirs(os.path.join(state_dir, "modules"), exist_ok=True)

    name = a.name or os.path.basename(root.rstrip("\\/")) or "未命名项目"
    L = []
    L.append("# ============================================================")
    L.append("# 投标项目状态中枢（单一事实源）")
    L.append("# 规则：任何模块会话开场只读本文件 + 本模块 inputs；结束时回写本文件")
    L.append(f"# 维护：python bid_state.py status   |   模块库：{prof}")
    L.append("# 必须填：open_time / purchaser / main_docx，否则 check 无法判断期限与产物")
    L.append("# ============================================================")
    L.append("")
    L.append("project:")
    L.append(f"  name: {_yscalar(name)}")
    L.append(f"  code: {_yscalar(a.code or '')}")
    L.append(f"  profile: {prof}          # 模块库：module_profiles/{prof}.yaml")
    L.append(f"  purchaser: {_yscalar(a.purchaser or '')}")
    L.append("  agent: ''")
    L.append("  bidder: 某某资产评估土地房地产估价有限公司")
    L.append("  open_time: ''            # 例 2026-11-17T09:30:00+08:00")
    L.append("  validity_days: null")
    L.append("  quota: ''")
    L.append("  pricing: ''")
    L.append(f"  root: {root.replace(chr(92), '/')}")
    L.append("  main_docx: ''            # 主投标文件文件名")
    L.append("  requirement_matrix: 04-过程文档/要求矩阵.md")
    L.append("  scoring: ''              # 例 资信40 + 技术50 + 商务10 = 100")
    L.append("")
    L.append("# ------------------------------------------------------------")
    L.append("# 模块来自模块库，可在同名 id 下覆盖任意字段；项目独有模块用 add-module")
    L.append("# inputs 是本模块会话唯一允许读取的上下文，务必改成本项目真实路径")
    L.append("# ------------------------------------------------------------")
    L.append("modules:")
    for m in sorted(mods, key=_idkey):
        mod = dict(m)
        mod["state"] = "todo"
        mod["outputs"] = []
        mod["open_questions"] = []
        L.extend(render_module_block(mod))
        L.append("")
    with open(state_path, "w", encoding="utf-8") as f:
        f.write("".join(x.rstrip("\n") + "\n" for x in L))
    print(f"已生成 {state_path}")
    print(f"模块 {len(mods)} 个（profile: {prof}）；下一步：补 project.open_time / main_docx，"
          f"并把各模块 inputs 改成本项目真实路径")


def cmd_check(data, root):
    problems, warns = [], []
    for m in merge_modules(data):
        mid, st = m.get("id"), str(m.get("state"))
        outs = m.get("outputs") or []
        for o in outs:
            fp = abspath(root, o)
            if fp and not os.path.exists(fp):
                problems.append(f"{mid} 产出缺失：{o}")
        if st == "done" and not outs:
            warns.append(f"{mid} 标 done 但 outputs 为空（无交付物证据）")
        if st == "done" and m.get("open_questions"):
            warns.append(f"{mid} 标 done 但仍有 {len(m.get('open_questions'))} 项待决未关闭")
        ho = m.get("handoff")
        if st == "done" and ho and not os.path.exists(abspath(root, ho)):
            warns.append(f"{mid} 标 done 但交接单不存在：{ho}")
        if not m.get("must_do"):
            warns.append(f"{mid} 缺 must_do（本模块没有可验收的约束）")
    p = data.get("project") or {}
    main = p.get("main_docx")
    if main and not os.path.exists(abspath(root, main)):
        problems.append(f"主投标文件不存在：{main}")
    dl = days_left(data)
    if dl is not None and dl < 3:
        warns.append(f"距开标仅 {dl} 天，进入封版期（只做校验不做内容改动）")

    print("\n== 一致性检查 ==")
    if not problems and not warns:
        print("全部通过。")
    for x in problems:
        print("  [错误] " + x)
    for x in warns:
        print("  [提示] " + x)
    mods = merge_modules(data)
    done = sum(1 for m in mods if m.get("state") == "done")
    print(f"\n进度：{done}/{len(mods)} 模块完成\n")
    return 1 if problems else 0


def main():
    ap = argparse.ArgumentParser(description="投标项目状态中枢")
    ap.add_argument("cmd", choices=["status", "slice", "set", "note", "check",
                                    "profiles", "add-module", "init"])
    ap.add_argument("mid", nargs="?")
    ap.add_argument("value", nargs="?")
    ap.add_argument("--agent", default=None)
    ap.add_argument("--state", default=None)
    ap.add_argument("--profile", default=None, help="init 用：模块库名，默认 appraisal-library")
    ap.add_argument("--root", default=None, help="init 用：项目根，默认当前目录")
    ap.add_argument("--name", default=None, help="init 用：项目名")
    ap.add_argument("--code", default=None, help="init 用：项目编号")
    ap.add_argument("--purchaser", default=None, help="init 用：采购人")
    ap.add_argument("--force", action="store_true", help="init 用：覆盖已有 state.yaml")
    a = ap.parse_args()

    if a.cmd == "init":
        cmd_init(a)
        return

    sp = find_state(a.state)
    data = load(sp)
    root = root_of(data, sp)

    if a.cmd == "status":
        cmd_status(data, root)
    elif a.cmd == "slice":
        if not a.mid:
            sys.exit("用法：slice M2")
        cmd_slice(data, root, a.mid)
    elif a.cmd == "set":
        if not (a.mid and a.value):
            sys.exit("用法：set M2 done")
        cmd_set(sp, data, a.mid, a.value)
    elif a.cmd == "note":
        if not (a.mid and a.value):
            sys.exit('用法：note M2 "内容"')
        cmd_note(sp, data, a.mid, a.value)
    elif a.cmd == "profiles":
        cmd_profiles(data)
    elif a.cmd == "add-module":
        if not (a.mid and a.value):
            sys.exit('用法：add-module M51 "澄清答疑" --agent 归口')
        cmd_add_module(sp, a.mid, a.value, a.agent)
    elif a.cmd == "check":
        sys.exit(cmd_check(data, root))


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    main()
