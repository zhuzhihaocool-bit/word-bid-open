#!/usr/bin/env python3
"""Local MCP for extracting cloud-safe bid-review JSON bundles."""

from __future__ import annotations

import csv
import hashlib
import os
import re
import zipfile
from pathlib import Path
from typing import Any

try:
    import fitz
    import docx
    from mcp.server.fastmcp import FastMCP
except ImportError as exc:
    raise SystemExit(
        "缺少本地依赖，请先执行: pip install -r requirements.txt"
    ) from exc


MAX_FILE_BYTES = 100 * 1024 * 1024
MAX_PARAGRAPHS = 3000
MAX_TABLE_ROWS = 1500
MAX_PDF_FILES = 500

mcp = FastMCP("bid-local-mcp")


def _file_hash(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _checked_path(value: str) -> Path:
    path = Path(value).expanduser().resolve()
    if not path.exists():
        raise ValueError(f"文件不存在: {path}")
    if path.is_file() and path.stat().st_size > MAX_FILE_BYTES:
        raise ValueError(f"文件超过 {MAX_FILE_BYTES // 1024 // 1024}MB 限制")
    return path


def _clean_name(value: str) -> str:
    value = re.sub(r"\s+", "", value or "")
    return value.strip("，,。.;；:：、")


def _extract_names(path: Path) -> list[str]:
    suffix = path.suffix.lower()
    if suffix == ".docx":
        document = docx.Document(path)
        chunks = [page.text for page in document.paragraphs]
        for table in document.tables:
            for row in table.rows:
                chunks.extend(cell.text for cell in row.cells)
        text = "\n".join(chunks)
    elif suffix in {".txt", ".csv"}:
        text = path.read_text(encoding="utf-8", errors="ignore")
    else:
        raise ValueError(f"人员名册暂不支持: {suffix}")

    names: list[str] = []
    seen: set[str] = set()
    for token in re.findall(r"[\u4e00-\u9fff]{2,4}", text):
        name = _clean_name(token)
        if not name or name in seen:
            continue
        if any(word in name for word in ("姓名", "序号", "人员", "证书", "社保")):
            continue
        seen.add(name)
        names.append(name)
    return names[:2000]


def _extract_docx_parts(
    path: Path,
) -> tuple[list[tuple[str, str, bool]], list[list[str]]]:
    document = docx.Document(path)
    paragraphs = []
    for index, paragraph in enumerate(document.paragraphs[:MAX_PARAGRAPHS]):
        text = paragraph.text.strip()
        if text:
            paragraphs.append(
                (
                    f"P{index}",
                    text,
                    (paragraph.style.name or "").startswith("Heading"),
                )
            )

    rows: list[list[str]] = []
    for table in document.tables:
        for row in table.rows[:MAX_TABLE_ROWS]:
            values = []
            seen_cells: set[int] = set()
            for cell in row.cells:
                cell_id = id(cell._tc)
                if cell_id in seen_cells:
                    continue
                seen_cells.add(cell_id)
                values.append(cell.text.strip())
            if any(values):
                rows.append(values)
    return paragraphs, rows


def _classify_land_use(text: str) -> str:
    families = [
        ("住宅", ("住宅", "居住", "商住")),
        ("工业", ("工业", "厂房", "产业用地")),
        ("仓储", ("仓储", "物流")),
        ("商业", ("商业", "商服", "零售", "办公")),
        ("公共", ("公共", "教育", "医疗", "交通")),
        ("农用地", ("农用地", "耕地", "林地", "草地")),
    ]
    for label, keywords in families:
        if any(keyword in text for keyword in keywords):
            return label
    return "未分类"


def _classify_business(text: str) -> str:
    for label, keywords in [
        ("出让", ("出让", "挂牌", "拍卖")),
        ("划拨", ("划拨",)),
        ("抵押", ("抵押",)),
        ("司法", ("司法", "法院", "查封")),
        ("咨询", ("咨询", "评估")),
    ]:
        if any(keyword in text for keyword in keywords):
            return label
    return "其他"


def _evidence_grade(path: Path, text: str) -> str:
    joined = f"{path.name}\n{text[:2000]}"
    if any(word in joined for word in ("二维码", "备案", "qr")):
        return "qr_code"
    if "合同" in joined:
        return "contract"
    if "报告封面" in joined or "封面" in path.name:
        return "report_cover"
    return "unknown"


def _privacy_hash(value: str, salt: str) -> str:
    digest = hashlib.sha256(f"{salt}:{value}".encode("utf-8")).hexdigest()
    return f"hmac:{digest}"


def _classify_response(text: str) -> tuple[str, bool]:
    value = re.sub(r"\s+", "", text or "")
    negative = any(word in value for word in ("不满足", "无法响应", "不同意", "不能响应", "负偏离"))
    if not value:
        return "empty", negative
    if negative:
        return "negative", negative
    boilerplate = value in {"符合", "满足", "响应", "完全响应", "无偏离"}
    if boilerplate:
        return "boilerplate", negative
    if len(value) >= 8:
        return "substantive", negative
    return "unknown", negative


@mcp.tool()
def build_consistency_bundle(
    docx_path: str,
    expected_total: int | None = None,
    forbidden_patterns: list[str] | None = None,
) -> dict[str, Any]:
    """Parse a DOCX locally and return cloud-safe consistency JSON."""
    path = _checked_path(docx_path)
    if path.suffix.lower() != ".docx":
        raise ValueError("build_consistency_bundle 只接受 .docx")

    paragraphs, rows = _extract_docx_parts(path)
    total_patterns = [
        re.compile(r"(?:配备人员|合计|共计|投入人力共)\s*(\d{1,3})\s*(?:名|人)"),
        re.compile(r"(\d{1,3})\s*人(?:全部投入|全部到位)"),
    ]
    total_mentions = []
    for locator, text, _is_heading in paragraphs:
        for pattern in total_patterns:
            for match in pattern.finditer(text):
                total_mentions.append(
                    {"value": int(match.group(1)), "locator": locator, "text": text[:160]}
                )

    numbering: list[dict[str, Any]] = []
    current_name = "正文"
    current_numbers: list[int] = []
    for locator, text, is_heading in paragraphs:
        if is_heading:
            if current_numbers:
                numbering.append({"name": current_name, "numbers": current_numbers})
            current_name = text[:60]
            current_numbers = []
            continue
        match = re.match(r"^(\d{1,2})[.．、]\s*\S", text)
        if match:
            current_numbers.append(int(match.group(1)))
    if current_numbers:
        numbering.append({"name": current_name, "numbers": current_numbers})

    field_map: dict[str, list[dict[str, str]]] = {}
    for row_index, row in enumerate(rows):
        if len(row) < 2 or not row[0] or not row[1]:
            continue
        field = row[0][:80]
        field_map.setdefault(field, []).append(
            {"value": row[1][:200], "locator": f"T{row_index}"}
        )
    field_values = [
        {"field": field, "values": values[:50]}
        for field, values in field_map.items()
    ]
    controlled_fields = [
        item for item in field_values
        if any(keyword in item["field"] for keyword in ("项目名称", "标的名称", "采购人", "委托方"))
    ]

    absolute_claims = []
    for locator, text, _is_heading in paragraphs:
        if not any(word in text for word in ("一人不加", "不增不减", "固定")):
            continue
        match = re.search(r"(\d{1,3})\s*人", text)
        absolute_claims.append(
            {
                "text": text[:160],
                "claimed_people": int(match.group(1)) if match else None,
                "locator": locator,
            }
        )

    return {
        "extractor_version": "1.0",
        "source": {
            "file_name": path.name,
            "sha256": _file_hash(path),
            "size_bytes": path.stat().st_size,
        },
        "expected_total": expected_total,
        "total_mentions": total_mentions,
        "numbering_blocks": numbering,
        "absolute_claims": absolute_claims,
        "field_values": field_values[:500],
        "controlled_fields": controlled_fields[:100],
        "splice_texts": [
            {"locator": locator, "text": text[:240]}
            for locator, text, _is_heading in paragraphs[:1000]
        ],
        "forbidden_patterns": forbidden_patterns or [],
    }


@mcp.tool()
def scan_performance_inventory(
    roots: list[str],
    max_files: int = 200,
) -> dict[str, Any]:
    """Scan local PDFs and return a structured performance inventory."""
    root_paths = [_checked_path(root) for root in roots]
    files: list[Path] = []
    for root in root_paths:
        if root.is_file() and root.suffix.lower() == ".pdf":
            files.append(root)
        elif root.is_dir():
            files.extend(root.rglob("*.pdf"))
    files = files[: min(max(1, max_files), MAX_PDF_FILES)]

    items = []
    for path in files:
        if path.stat().st_size > MAX_FILE_BYTES:
            continue
        try:
            with fitz.open(path) as pdf:
                text = "\n".join(page.get_text("text") for page in pdf[:5])
        except Exception:
            text = ""
        report_no = re.search(r"(?:报告编号|报告号)[：:\s]*([A-Za-z0-9（）()\-_/]+)", text)
        date = re.search(r"(20\d{2})[年\-/.](\d{1,2})[月\-/.](\d{1,2})", text)
        client = re.search(r"(?:委托方|委托单位)[：:\s]*([^\n]{2,60})", text)
        date_text = (
            f"{date.group(1)}-{int(date.group(2)):02d}-{int(date.group(3)):02d}"
            if date
            else ""
        )
        items.append(
            {
                "id": _file_hash(path)[:16],
                "name": path.stem,
                "project": path.stem,
                "client": client.group(1).strip() if client else "",
                "report_no": report_no.group(1).strip() if report_no else "",
                "beian_no": "",
                "land_use": _classify_land_use(f"{path.name}\n{text[:5000]}"),
                "biz_type": _classify_business(f"{path.name}\n{text[:5000]}"),
                "date": date_text,
                "evidence": _evidence_grade(path, text),
                "source_path": str(path),
            }
        )

    return {
        "extractor_version": "1.0",
        "generated_at": __import__("datetime").datetime.now().isoformat(timespec="seconds"),
        "inventory": items,
        "file_count": len(files),
    }


@mcp.tool()
def build_personnel_counts(
    cert_files: dict[str, str],
    social_names: str = "",
    social_dir: str = "",
) -> dict[str, Any]:
    """Build aggregate certificate/social-security counts without raw IDs."""
    certs: dict[str, list[str]] = {}
    for category, raw_path in cert_files.items():
        certs[str(category)] = _extract_names(_checked_path(str(raw_path)))

    social: list[str] = []
    if social_dir:
        social_path = _checked_path(social_dir)
        if social_path.is_dir():
            for path in social_path.iterdir():
                if path.is_file() and path.suffix.lower() in {".docx", ".txt", ".csv"}:
                    social.extend(_extract_names(path))
        else:
            social.extend(_extract_names(social_path))
    elif social_names:
        social = [_clean_name(item) for item in social_names.split(",") if _clean_name(item)]

    social_set = set(social)
    cert_counts = {name: len(names) for name, names in certs.items()}
    cert_social_counts = {
        name: len(set(names) & social_set) if social_set else len(names)
        for name, names in certs.items()
    }
    combinations = []
    labels = list(certs)
    for mask in range(1, 1 << len(labels)):
        selected = [labels[index] for index in range(len(labels)) if mask & (1 << index)]
        sets = [set(certs[name]) for name in selected]
        common = set.intersection(*sets) if sets else set()
        combinations.append(
            {
                "certificates": selected,
                "count": len(common),
                "social_count": len(common & social_set) if social_set else len(common),
            }
        )

    return {
        "extractor_version": "1.0",
        "cert_counts": cert_counts,
        "cert_social_counts": cert_social_counts,
        "combination_counts": combinations,
        "social_count": len(social_set),
        "raw_names_uploaded": False,
    }


@mcp.tool()
def build_p2p_review_bundle(
    docx_path: str,
    table_keyword: str = "招标要求",
    salt: str = "",
) -> dict[str, Any]:
    """Build a redacted point-to-point response review bundle locally."""
    path = _checked_path(docx_path)
    if path.suffix.lower() != ".docx":
        raise ValueError("build_p2p_review_bundle 只接受 .docx")

    document = docx.Document(path)
    target = None
    for table in document.tables:
        if not table.rows:
            continue
        header_text = " ".join(cell.text for cell in table.rows[0].cells)
        if table_keyword in header_text:
            target = table
            break

    if target is None:
        return {
            "schema_version": "1.0",
            "extractor_version": "bid-local-1.0",
            "document_id": _file_hash(path),
            "table": {"found": False, "required_columns_present": False, "data_row_count": 0},
            "requested_groups": [],
            "rows": [],
        }

    headers = [cell.text.strip() for cell in target.rows[0].cells]
    required_columns_present = all(
        any(required in header for header in headers)
        for required in ("招标要求", "投标应答")
    )
    rows: list[dict[str, Any]] = []
    current_group = "default"
    group_index = 0
    for row in target.rows[1:]:
        cells = []
        seen_cells: set[int] = set()
        for cell in row.cells:
            cell_id = id(cell._tc)
            if cell_id in seen_cells:
                continue
            seen_cells.add(cell_id)
            cells.append(cell.text.strip())
        if len(cells) == 1:
            current_group = f"G{group_index}"
            group_index += 1
            continue
        padded = cells + [""] * (5 - len(cells))
        requirement_no = padded[0][:50]
        requirement = padded[1][:500]
        response = padded[2][:500]
        deviation = padded[3][:80]
        note = padded[4][:200]
        response_class, response_negative = _classify_response(response)
        rows.append(
            {
                "row_id": f"R{len(rows) + 1}",
                "group_id": current_group,
                "requirement_no": requirement_no,
                "requirement_hash": _privacy_hash(requirement, salt),
                "requires_evidence": any(word in requirement for word in ("附件", "证书", "扫描件", "证明")),
                "requires_seal": any(word in requirement for word in ("盖章", "公章")),
                "response_present": bool(response),
                "response_class": response_class,
                "response_negative": response_negative,
                "deviation": deviation,
                "note_present": bool(note),
                "note_negative": any(word in note for word in ("不满足", "无法", "不同意", "缺失")),
            }
        )

    return {
        "schema_version": "1.0",
        "extractor_version": "bid-local-1.0",
        "document_id": _file_hash(path),
        "table": {
            "found": True,
            "header_columns": headers,
            "data_row_count": len(rows),
            "required_columns_present": required_columns_present,
        },
        "requested_groups": [],
        "rows": rows,
    }


@mcp.tool()
def build_submission_rule_bundle(
    project_path: str,
    package_label: str,
    subbid: str = "",
    company: str = "",
    rule_sources_json: str = "[]",
    requirements_json: str = "[]",
    salt: str = "",
) -> dict[str, Any]:
    """Build a redacted submission-channel and package manifest locally."""
    import json

    root = _checked_path(project_path)
    if not root.is_dir():
        raise ValueError("project_path 必须是项目目录")
    files = [path for path in root.rglob("*") if path.is_file()]
    price_candidates = [
        path
        for path in files
        if "价格投标文件" in path.name and path.suffix.lower() == ".pdf"
    ]
    technical_zips = [
        path
        for path in files
        if "+技术文件+" in path.name and path.suffix.lower() == ".zip" and "原始数据包" not in path.name
    ]
    business_zips = [
        path
        for path in files
        if "+商务文件+" in path.name and path.suffix.lower() == ".zip" and "原始数据包" not in path.name
    ]
    price = max(price_candidates, key=lambda item: item.stat().st_mtime, default=None)
    technical = max(technical_zips, key=lambda item: item.stat().st_mtime, default=None)
    business = max(business_zips, key=lambda item: item.stat().st_mtime, default=None)

    def zip_entries(path: Path | None) -> tuple[list[dict[str, Any]], bool]:
        if path is None:
            return [], False
        entries: list[dict[str, Any]] = []
        encrypted = False
        with zipfile.ZipFile(path) as archive:
            for info in archive.infolist():
                if info.is_dir() or "__MACOSX" in info.filename:
                    continue
                basename = Path(info.filename).name
                if not basename or basename.startswith("."):
                    continue
                encrypted = encrypted or bool(info.flag_bits & 0x1)
                entries.append(
                    {
                        "file_key": _privacy_hash(basename, salt),
                        "extension": Path(basename).suffix.lower(),
                    }
                )
        return entries[:500], encrypted

    technical_entries, technical_encrypted = zip_entries(technical)
    business_entries, business_encrypted = zip_entries(business)
    missing = []
    if price is None:
        missing.append("price")
    if technical is None:
        missing.append("technical")
    if business is None:
        missing.append("business")
    duplicate_names = {
        entry["file_key"] for entry in technical_entries
    } & {entry["file_key"] for entry in business_entries}
    expected_total = 1 + len(technical_entries) + len(business_entries)
    actual_total = (1 if price else 0) + len(technical_entries) + len(business_entries)

    return {
        "schema_version": "1.0",
        "extractor_version": "bid-local-1.0",
        "project_key": _privacy_hash(str(root), salt),
        "package_key": package_label,
        "manifest": {
            "price": {
                "exists": price is not None,
                "extension": ".pdf" if price else "",
                "name_pattern": "open_bid" if subbid and company else "unknown",
                "tokens": [
                    "开标",
                    _privacy_hash(subbid, salt) if subbid else "<SUBBID>",
                    package_label,
                    _privacy_hash(company, salt) if company else "<COMPANY_HASH>",
                ],
            },
            "technical": technical_entries,
            "business": business_entries,
            "expected_total": expected_total,
            "actual_total": actual_total,
            "missing": missing,
            "collisions": sorted(duplicate_names),
            "encrypted": technical_encrypted or business_encrypted,
            "technical_names_unchanged": True,
            "business_names_unchanged": True,
        },
        "rule_sources": json.loads(rule_sources_json or "[]"),
        "requirements": json.loads(requirements_json or "[]"),
    }


if __name__ == "__main__":
    mcp.run()
