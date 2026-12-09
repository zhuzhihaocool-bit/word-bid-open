# -*- coding: utf-8 -*-
"""
generate_doc.py — 声明式标书生成器（方案四核心）：manifest JSON + docxtpl 模板 → 完整 docx

范式转变：agent 不再逐点编辑 Word，只负责产出/维护 manifest（数据），
文档由模板一次性确定性渲染——微编辑次数归零，manifest 可人工 review、可 diff、跨项目复用。

用法（必须用 venv python，docxtpl 装在隔离环境）:
  <你的用户名>/.workbuddy/binaries/python/envs/default/Scripts/python.exe generate_doc.py \
      --template <jinja模板.docx> --manifest <manifest.json> --out <输出.docx> [--validate]

manifest.json = 自由结构的数据字典（直接作为 jinja2 上下文），推荐分块：
  {
    "project":  {"name": "...", "tender": "...", "no": "...", "open_date": "..."},
    "company":  {"name": "...", "address": "...", "legal": "...", "phone": "..."},
    "price":    {"amount": "40265", "amount_cn": "肆万零贰佰陆拾伍元整", "tax_included": true},
    "date":     {"y": "2026", "m": "10", "d": "15"},
    "price_items": [{"no": "1", "item": "评估服务费", "amount": "40265"}]
  }

模板制作规则（docxtpl/Jinja2 语法）:
  - 正文占位符：{{ project.name }}
  - 条件：{% if price.tax_included %}含税{% endif %}
  - 表格整行循环：行首单元格写 {%tr for p in price_items %}，行尾单元格写 {%tr endfor %}
  - 富文本保留格式：{%r ... %}；跨段落循环用 {%p ... %}（详见 docxtpl 文档）

安全设计:
  - jinja2 StrictUndefined：manifest 缺任何被模板引用的键 → 立即 FAIL（绝不静默留空）
  - 渲染后 zip 级自检（document.xml 可读）；--validate 自动追加 validate_doc.py 全套校验

注意：模板需一次性把下划线空白改造成 {{占位符}}（make_template 阶段完成一次即可）；
渲染输出是全新文件，不修改任何既有文档。
退出码: 0=成功；2=失败
"""
import os, sys, json, zipfile, argparse

# 强制 utf-8 输出（Windows 控制台 GBK 兼容）
sys.stdout.reconfigure(encoding="utf-8", errors="ignore")
sys.stderr.reconfigure(encoding="utf-8", errors="ignore")

HERE = os.path.dirname(os.path.abspath(__file__))


def zip_sanity(path):
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        if "word/document.xml" not in names:
            return False, "缺 word/document.xml"
        xml = z.read("word/document.xml").decode("utf-8", "ignore")
        if "{{" in xml or "{%" in xml:
            return False, "仍有未渲染的 jinja 标签（模板变量未在 manifest 中找到）"
        return True, "document.xml %dKB, 无残留标签" % (len(xml) // 1024)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--template", required=True, help="jinja 模板 docx")
    ap.add_argument("--manifest", required=True, help="数据 manifest json")
    ap.add_argument("--out", required=True, help="输出 docx 路径")
    ap.add_argument("--validate", action="store_true", help="渲染后自动跑 validate_doc.py 基础校验")
    a = ap.parse_args()

    from docxtpl import DocxTemplate
    from jinja2 import Environment, StrictUndefined

    with open(a.manifest, encoding="utf-8-sig") as f:
        manifest = json.load(f)

    tpl = DocxTemplate(a.template)
    env = Environment(undefined=StrictUndefined, keep_trailing_newline=True)
    try:
        tpl.render(manifest, jinja_env=env)
    except Exception as e:
        print("[FAIL] 渲染失败（多为 manifest 缺键，Strict 模式拒绝留空）: %r" % e)
        sys.exit(2)

    out_abs = os.path.abspath(a.out)
    os.makedirs(os.path.dirname(out_abs) or ".", exist_ok=True)
    tpl.save(out_abs)

    ok, msg = zip_sanity(out_abs)
    if not ok:
        print("[FAIL] 产物自检未过: %s" % msg)
        sys.exit(2)
    print("[PASS] 渲染完成: %s（%s）" % (out_abs, msg))

    if a.validate:
        import subprocess
        r = subprocess.run([sys.executable, os.path.join(HERE, "validate_doc.py"),
                            "--doc", out_abs], capture_output=True, timeout=120)
        out = r.stdout.decode("utf-8", "ignore")
        print(out)
        sys.exit(r.returncode)
    sys.exit(0)


if __name__ == "__main__":
    main()
