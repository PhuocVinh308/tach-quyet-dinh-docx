#!/usr/bin/env python3
"""
Tách file Word (.docx) trộn thư (Mail Merge) thành từng file 1 trang,
gom vào thư mục theo từng ấp và đặt tên theo Số QĐ_Họ và tên.docx.

Giữ nguyên 100% định dạng gốc (font, bảng biểu, căn lề, chữ ký).
"""

import argparse
import copy
import os
import re
import sys
import unicodedata
import zipfile
from collections import Counter
from typing import Optional
from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W_NS}


def sanitize_filename(text: str) -> str:
    text = unicodedata.normalize("NFC", text).strip()
    text = re.sub(r'[\\/:*?"<>|]', "_", text)
    text = re.sub(r"\s+", " ", text)
    return text


def format_ap_folder(ap: str, capitalize: bool = True) -> str:
    ap = sanitize_filename(ap)
    if not ap:
        return "Chua_xac_dinh_ap"
    if capitalize and ap.lower().startswith("ấp "):
        ap = "Ấp " + ap[3:]
    elif capitalize and ap:
        ap = ap[0].upper() + ap[1:]
    return ap


def split_docx(
    src_path: str,
    out_dir: str,
    pattern: str = "{so_qd}_{ho_ten}",
    regex_qd: str = r"Số:\s*([0-9A-Za-z\-]+)\s*/\s*QĐ",
    regex_name: str = r"ông\s*\(bà\):?\s*([^,;]+)",
    regex_ap: str = r"cư\s+ngụ\s+tại\s+([^,]+)",
    auto_number_start: Optional[int] = None,
    group_by_ap: bool = True,
    make_zip: bool = False,
) -> dict:
    os.makedirs(out_dir, exist_ok=True)

    with zipfile.ZipFile(src_path, "r") as zin:
        other_files = {
            item.filename: zin.read(item.filename)
            for item in zin.infolist()
            if item.filename != "word/document.xml"
        }
        doc_xml_bytes = zin.read("word/document.xml")

    root = etree.fromstring(doc_xml_bytes)
    body = root.find("w:body", NS)
    if body is None:
        raise ValueError("Không tìm thấy thẻ w:body trong file DOCX.")

    sections = []
    current = []
    final_sectPr = None
    for child in list(body):
        if child.tag == f"{{{W_NS}}}sectPr":
            final_sectPr = child
            continue
        current.append(child)
        if child.tag == f"{{{W_NS}}}p":
            pPr = child.find("w:pPr", NS)
            if pPr is not None and pPr.find("w:sectPr", NS) is not None:
                sections.append(current)
                current = []
    if current:
        sections.append(current)

    template_root = etree.Element(root.tag, attrib=root.attrib, nsmap=root.nsmap)
    template_body = etree.SubElement(template_root, body.tag, attrib=body.attrib)

    re_qd = re.compile(regex_qd, re.IGNORECASE)
    re_name = re.compile(regex_name, re.IGNORECASE)
    re_ap = re.compile(regex_ap, re.IGNORECASE)

    created = 0
    missing_qd = 0
    ap_counts = Counter()
    used_paths = Counter()
    auto_counter = auto_number_start

    for idx, sec in enumerate(sections):
        txt = unicodedata.normalize(
            "NFC", "\n".join("".join(el.itertext()) for el in sec)
        )
        if not txt.strip():
            continue

        m_qd = re_qd.search(txt)
        m_name = re_name.search(txt)
        m_ap = re_ap.search(txt)

        qd = sanitize_filename(m_qd.group(1)) if m_qd else ""
        if not qd:
            missing_qd += 1
            if auto_counter is not None:
                qd = str(auto_counter)
                auto_counter += 1

        name = sanitize_filename(m_name.group(1)) if m_name else f"Trang_{idx + 1}"
        ap_folder = format_ap_folder(m_ap.group(1)) if m_ap else "Chua_xac_dinh_ap"

        template_body.clear()
        last_el = sec[-1]
        sectPr = None
        content_els = sec
        if last_el.tag == f"{{{W_NS}}}p":
            pPr = last_el.find("w:pPr", NS)
            if pPr is not None and pPr.find("w:sectPr", NS) is not None:
                sectPr = copy.deepcopy(pPr.find("w:sectPr", NS))
                content_els = sec[:-1]
        if sectPr is None and final_sectPr is not None:
            sectPr = copy.deepcopy(final_sectPr)

        for el in content_els:
            template_body.append(copy.deepcopy(el))

        # OOXML requires a trailing w:p after a w:tbl before w:sectPr
        template_body.append(etree.Element(f"{{{W_NS}}}p"))
        if sectPr is not None:
            template_body.append(sectPr)

        new_doc_xml = etree.tostring(
            template_root,
            xml_declaration=True,
            encoding="UTF-8",
            standalone=True,
        )

        folder_path = os.path.join(out_dir, ap_folder) if group_by_ap else out_dir
        os.makedirs(folder_path, exist_ok=True)

        if qd:
            filename = (
                pattern.replace("{so_qd}", qd).replace("{ho_ten}", name) + ".docx"
            )
        else:
            filename = f"{name}.docx"

        out_path = os.path.join(folder_path, filename)
        key = out_path.lower()
        used_paths[key] += 1
        if used_paths[key] > 1:
            stem = filename[:-5]
            filename = f"{stem} ({used_paths[key]}).docx"
            out_path = os.path.join(folder_path, filename)

        with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for fname, data in other_files.items():
                zout.writestr(fname, data)
            zout.writestr("word/document.xml", new_doc_xml)

        created += 1
        ap_counts[ap_folder if group_by_ap else "(root)"] += 1

    zip_path = None
    if make_zip:
        zip_path = out_dir.rstrip(os.sep) + ".zip"
        with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_STORED) as zf:
            for root_dir, _, files in os.walk(out_dir):
                for fname in sorted(files):
                    full = os.path.join(root_dir, fname)
                    rel = os.path.relpath(full, out_dir)
                    zf.write(full, rel)

    return {
        "created": created,
        "missing_qd": missing_qd,
        "ap_counts": dict(sorted(ap_counts.items())),
        "out_dir": out_dir,
        "zip_path": zip_path,
    }


def main():
    parser = argparse.ArgumentParser(
        description="Tách file DOCX trộn thư (Mail Merge) thành từng trang, gom thư mục theo ấp và đặt tên Số QĐ_Họ và tên."
    )
    parser.add_argument("input", help="Đường dẫn tới file .docx nguồn")
    parser.add_argument(
        "-o",
        "--output",
        help="Thư mục lưu kết quả (mặc định: tạo thư mục cùng tên file nguồn)",
    )
    parser.add_argument(
        "--pattern",
        default="{so_qd}_{ho_ten}",
        help="Mẫu tên file (mặc định: {so_qd}_{ho_ten})",
    )
    parser.add_argument(
        "--auto-number-start",
        type=int,
        default=None,
        help="Tự động đánh số QĐ bắt đầu từ số này nếu văn bản gốc trống Số QĐ",
    )
    parser.add_argument(
        "--no-group",
        action="store_true",
        help="Không chia thư mục theo ấp, lưu chung vào 1 thư mục",
    )
    parser.add_argument(
        "--zip",
        action="store_true",
        help="Nén toàn bộ thư mục kết quả thành file .zip",
    )
    args = parser.parse_args()

    if not os.path.isfile(args.input):
        print(f"Lỗi: Không tìm thấy file {args.input}", file=sys.stderr)
        sys.exit(1)

    out_dir = args.output
    if not out_dir:
        stem = os.path.splitext(os.path.basename(args.input))[0]
        out_dir = os.path.join(os.path.dirname(os.path.abspath(args.input)), f"{stem}_da_tach")

    result = split_docx(
        src_path=args.input,
        out_dir=out_dir,
        pattern=args.pattern,
        auto_number_start=args.auto_number_start,
        group_by_ap=not args.no_group,
        make_zip=args.zip,
    )

    print(f"Đã tách thành công {result['created']} quyết định -> {result['out_dir']}")
    if result["missing_qd"]:
        print(f"Lưu ý: Có {result['missing_qd']} quyết định trống Số QĐ trong văn bản gốc.")
    for ap, cnt in result["ap_counts"].items():
        print(f"  - {ap}: {cnt} file")
    if result["zip_path"]:
        print(f"Đã nén file ZIP: {result['zip_path']}")


if __name__ == "__main__":
    main()
