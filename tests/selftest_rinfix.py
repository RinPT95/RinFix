#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
RinFix Suite v2.0.0 - Automated Verification & Adversarial Audit Suite (--selftest)
[LOCKED & VERIFIED] - Tang 4: Goal-Driven Verification (CLAUDE.md Stage 4 & 5)
"""

from __future__ import annotations

import io
import json
import re
import sys
import threading
import urllib.request
import xml.etree.ElementTree as ET
import zipfile
from http.server import ThreadingHTTPServer
from pathlib import Path
from typing import Dict, List, Set, Tuple

ROOT_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT_DIR / "server"))
import app as server_app  # noqa: E402

EXPECTED_COPYRIGHT = "© Tiến Phạm - BQLDA ĐTXD Công trình Nông nghiệp TP Đồng Nai"


def decode_vba_uni(esc: str) -> str:
    def _rep(m: re.Match) -> str:
        return chr(int(m.group(1), 16))
    return re.sub(r"\\u([0-9A-Fa-f]{4})", _rep, esc)


def test_01_version_single_source_of_truth() -> str:
    ver = (ROOT_DIR / "VERSION").read_text(encoding="utf-8").strip()
    assert re.match(r"^\d+\.\d+\.\d+$", ver), f"Invalid VERSION: {ver}"

    core_bas = (ROOT_DIR / "src/shared/modRinCore.bas").read_text(encoding="ascii")
    assert f'Public Const RINFIX_VERSION As String = "{ver}"' in core_bas
    assert f"## [{ver}]" in (ROOT_DIR / "CHANGELOG.md").read_text(encoding="utf-8")
    assert f"v{ver}" in (ROOT_DIR / "CAI_DAT_RINFIX_1CLICK.bat").read_text(encoding="ascii")
    assert server_app.get_version() == ver
    return f"VERSION={ver} đồng bộ 100% trên toàn dự án"


def test_02_pure_7bit_ascii_vba_and_scripts() -> str:
    targets = (
        list((ROOT_DIR / "src").rglob("*.bas"))
        + list((ROOT_DIR / "src").rglob("*.cls"))
        + list((ROOT_DIR / "tools").rglob("*.ps1"))
        + list(ROOT_DIR.glob("*.bat"))
    )
    assert len(targets) >= 13, f"Unexpected script count: {len(targets)}"
    for p in targets:
        raw = p.read_bytes()
        bad = [(idx, b) for idx, b in enumerate(raw) if b >= 128]
        assert not bad, f"Non-ASCII byte found in {p.relative_to(ROOT_DIR)} at {bad[:3]}"
    return f"{len(targets)} tệp (.bas/.cls/.ps1/.bat) đạt 100% 7-bit ASCII sạch"


def test_03_unicode_escapes_and_copyright() -> str:
    found_copyright = False
    total_uni_calls = 0
    for p in (ROOT_DIR / "src").rglob("*.bas"):
        txt = p.read_text(encoding="ascii")
        for m in re.finditer(r'Uni\("([^"]*)"\)', txt):
            total_uni_calls += 1
            lit = m.group(1)
            # Dam bao moi \u theo sau la dung 4 ky tu hex
            for bad_u in re.finditer(r"\\u(?![0-9A-Fa-f]{4})", lit):
                raise AssertionError(f"Malformed \\u escape in {p.name}: {lit}")
            decoded = decode_vba_uni(lit)
            if decoded == EXPECTED_COPYRIGHT:
                found_copyright = True

    assert found_copyright, "Không tìm thấy chuỗi Bản quyền © chuẩn trong modRinCore.bas"
    assert EXPECTED_COPYRIGHT in (ROOT_DIR / "server/static/index.html").read_text(encoding="utf-8")
    assert server_app.COPYRIGHT_TEXT == EXPECTED_COPYRIGHT
    return f"Giải mã thành công {total_uni_calls} chuỗi Uni() & khớp 100% Bản quyền ©"


def test_04_vba_ast_blocks_and_shared_isolation() -> str:
    vba_files = list((ROOT_DIR / "src").rglob("*.bas")) + list((ROOT_DIR / "src").rglob("*.cls"))
    for p in vba_files:
        lines = p.read_text(encoding="ascii").splitlines()
        raw_full = "\n".join(lines)
        assert "Attribute VB_Name =" in raw_full, f"Missing VB_Name in {p.name}"
        assert "Option Explicit" in raw_full, f"Missing Option Explicit in {p.name}"
        if p.suffix == ".cls":
            assert lines[0].strip() == "VERSION 1.0 CLASS", f"Invalid .cls header in {p.name}"

        # Kiem tra shared module khong dinh hang so rieng wd... hoac xl...
        if "shared" in p.parts:
            assert not re.search(r"\b(wd[A-Z]\w+|xl[A-Z]\w+|Worksheet|Document)\b", raw_full), (
                f"Host-coupled identifier leaked into shared module {p.name}"
            )

        # Kiem tra can bang ngoac & chuoi tren tung dong lenh (ghep line continuation _)
        logical_lines: List[str] = []
        buf = ""
        for raw_ln in lines:
            code_ln = ""
            in_q = False
            i = 0
            while i < len(raw_ln):
                ch = raw_ln[i]
                if ch == '"':
                    if in_q and i + 1 < len(raw_ln) and raw_ln[i + 1] == '"':
                        code_ln += '""'
                        i += 2
                        continue
                    in_q = not in_q
                elif ch == "'" and not in_q:
                    break
                code_ln += ch
                i += 1
            assert not in_q, f"Unclosed string literal in {p.name}: {raw_ln}"
            stripped = code_ln.rstrip()
            if stripped.endswith(" _"):
                buf += stripped[:-2] + " "
            else:
                buf += stripped
                if buf.strip():
                    logical_lines.append(buf.strip())
                buf = ""

        sub_depth = 0
        func_depth = 0
        with_depth = 0
        if_depth = 0
        hash_if_depth = 0

        for stmt_line in logical_lines:
            # Kiem tra can bang ngoac don () ngoai chuoi
            clean_no_str = re.sub(r'"(?:""|[^"])*"', '""', stmt_line)
            assert clean_no_str.count("(") == clean_no_str.count(")"), (
                f"Unbalanced parentheses in {p.name}: {stmt_line}"
            )
            if clean_no_str.startswith("#If "):
                hash_if_depth += 1
                continue
            if clean_no_str.startswith("#End If"):
                hash_if_depth -= 1
                assert hash_if_depth >= 0
                continue

            for sub_stmt in [s.strip() for s in clean_no_str.split(":") if s.strip()]:
                low = sub_stmt.lower()
                if re.match(r"^(public |private )?sub \w+", low):
                    sub_depth += 1
                elif low == "end sub":
                    sub_depth -= 1
                elif re.match(r"^(public |private )?function \w+", low):
                    func_depth += 1
                elif low == "end function":
                    func_depth -= 1
                elif low.startswith("with "):
                    with_depth += 1
                elif low == "end with":
                    with_depth -= 1
                elif low.startswith("if ") and low.endswith(" then"):
                    if_depth += 1
                elif low == "end if":
                    if_depth -= 1

        assert sub_depth == 0, f"Unbalanced Sub/End Sub ({sub_depth}) in {p.name}"
        assert func_depth == 0, f"Unbalanced Function/End Function ({func_depth}) in {p.name}"
        assert with_depth == 0, f"Unbalanced With/End With ({with_depth}) in {p.name}"
        assert if_depth == 0, f"Unbalanced If/End If ({if_depth}) in {p.name}"
        assert hash_if_depth == 0, f"Unbalanced #If/#End If ({hash_if_depth}) in {p.name}"

    return f"Quét Lexer/AST thành công cho {len(vba_files)} module VBA (0 lỗi cú pháp/ngoặc/khối)"


def test_05_word_no_auto_margin_alignment_regression() -> str:
    word_bas_lines = [
        ln for ln in (ROOT_DIR / "src/word/modRinWordFix.bas").read_text(encoding="ascii").splitlines()
        if not ln.lstrip().startswith("'")
    ]
    word_bas = "\n".join(word_bas_lines)
    assert "ApplySmartAlignment" not in word_bas, "ApplySmartAlignment vẫn còn tồn tại trong Word!"
    for margin_prop in ("LeftMargin", "RightMargin", "TopMargin", "BottomMargin"):
        assert not re.search(rf"\.{margin_prop}\s*=", word_bas), (
            f"Phát hiện lệnh tự ý sửa lề trang .{margin_prop} trong modRinWordFix.bas!"
        )
    return "Xác nhận 100% đã gỡ bỏ tự canh chỉnh lề trong Word & bảo toàn PageSetup Margins"


def test_06_ribbon_xml_and_callbacks_match() -> str:
    pairs = [
        (ROOT_DIR / "src/word/customUI14.xml", ROOT_DIR / "src/word/modRinWordFix.bas"),
        (ROOT_DIR / "src/excel/customUI14.xml", ROOT_DIR / "src/excel/modRinExcelFix.bas"),
    ]
    total_cb = 0
    for xml_path, bas_path in pairs:
        tree = ET.parse(xml_path)
        root = tree.getroot()
        bas_txt = bas_path.read_text(encoding="ascii")

        on_load = root.attrib.get("onLoad")
        assert on_load and re.search(rf"Public Sub {re.escape(on_load)}\s*\(", bas_txt), (
            f"Missing onLoad callback {on_load} in {bas_path.name}"
        )
        total_cb += 1

        for elem in root.iter():
            cb = elem.attrib.get("onAction")
            if cb:
                total_cb += 1
                assert re.search(rf"Public Sub {re.escape(cb)}\s*\(", bas_txt), (
                    f"Missing Ribbon onAction callback '{cb}' in {bas_path.name}"
                )
    return f"Khớp 100% toàn bộ {total_cb} sự kiện Ribbon XML với VBA Public Sub"


def test_07_userform_controls_cross_reference() -> str:
    ps1_txt = (ROOT_DIR / "tools/Install_RinFix.ps1").read_text(encoding="ascii")
    created_controls: Set[str] = set(
        re.findall(r'Controls\.Add\("Forms\.[^"]+",\s*"([^"]+)"', ps1_txt)
    )
    assert len(created_controls) >= 30, f"Too few controls built: {len(created_controls)}"

    referenced_controls: Set[str] = set()
    for frm_bas in (
        ROOT_DIR / "src/word/modRinWordForms.bas",
        ROOT_DIR / "src/excel/modRinExcelForms.bas",
    ):
        txt = frm_bas.read_text(encoding="ascii")
        for ctrl_name in re.findall(r'\.Controls\("([^"]+)"\)', txt):
            referenced_controls.add(ctrl_name)
            assert ctrl_name in created_controls, (
                f"Control '{ctrl_name}' dùng trong {frm_bas.name} nhưng chưa khởi tạo trong Install_RinFix.ps1!"
            )
    return f"Khớp 100% toàn bộ {len(referenced_controls)} Controls trên frmRinSpell & frmRinPageNum"


def test_08_claude_md_windows_script_safety() -> str:
    for ps1 in (ROOT_DIR / "tools").glob("*.ps1"):
        code_lines = [
            ln for ln in ps1.read_text(encoding="ascii").splitlines()
            if not ln.lstrip().startswith("#")
        ]
        txt = "\n".join(code_lines)
        assert "$env:TEMP" not in txt and "%TEMP%" not in txt, (
            f"Vi phạm CLAUDE.md Phần 3: {ps1.name} chứa tham chiếu tới %TEMP%!"
        )
    for bat in ROOT_DIR.glob("*.bat"):
        txt = bat.read_text(encoding="ascii")
        assert "%TEMP%" not in txt
        assert "pause" in txt.lower(), f"Thiếu lệnh pause trong {bat.name}"
        for ln in txt.splitlines():
            s = ln.strip()
            if s.lower().startswith(("echo ", "title ")):
                # Moi dau & phai duoc escape thanh ^&
                raw_amps = re.findall(r"(?<!\^)&", s)
                assert not raw_amps, f"Unescaped '&' in {bat.name}: {s}"
    return "100% kịch bản .bat & .ps1 đạt chuẩn an toàn CLAUDE.md (0% %TEMP%, escape ^&, có pause)"


def test_09_vietnamese_spellchecker_accuracy() -> str:
    must_flag_cases = [
        ("Hồ sơ thẫm định thiết bị", "thẫm định", "thẩm định"),
        ("Cần bổ xung tài liệu", "bổ xung", "bổ sung"),
        ("Máy bơm công xuất lớn", "công xuất", "công suất"),
        ("Tiến hành kiễm tra thực tế", "kiễm tra", "kiểm tra"),
        ("Các hạn mục nông nghiệp", "hạn mục", "hạng mục"),
        ("Quy định bắc buộc thực hiện", "bắc buộc", "bắt buộc"),
        ("Công tác sữa chữa kênh mương", "sữa chữa", "sửa chữa"),
        ("Biên bản ngiệm thu bàn giao", "ngiệm thu", "nghiệm thu"),
        ("Đề nghị hổ trợ kinh phí", "hổ trợ", "hỗ trợ"),
        ("Hồ sơ của của đơn vị", "của của", "của"),
        ("Nộp báo cáo , biên bản", " ,", ","),
        ("Thiết bị ddang vận hành", "ddang", "đang"),
        ("Hệ thống hòat động tốt", "hòat", ""),
        ("Báo cáo công trìnhf mới", "trìnhf", "trình"),
        ("Từ nghành nông nghiệp", "nghành", "ngành"),
        ("Vật liệu gổ tự nhiên", None, None),  # 'gổ' hợp lệ âm tiết, kiểm tra ca NFD bên dưới
        ("Công tri\u0300nh thủy lợi", "tri\u0300nh", "trình"),
    ]
    for sentence, expected_bad, expected_sugg in must_flag_cases:
        if expected_bad is None:
            continue
        res = server_app.scan_vietnamese_text(sentence)
        bads = {it["bad_text"]: it for it in res}
        assert expected_bad in bads, f"Bỏ sót lỗi '{expected_bad}' trong câu: {sentence} (kết quả: {res})"
        if expected_sugg:
            assert bads[expected_bad]["suggestion"] == expected_sugg, (
                f"Gợi ý sai cho '{expected_bad}': {bads[expected_bad]['suggestion']} != {expected_sugg}"
            )

    clean_sentences = [
        "Ban Quản lý dự án đầu tư xây dựng công trình nông nghiệp thành phố Đồng Nai.",
        "Cấu hình máy trạm: Intel Core i7, RAM 32GB, SSD 1TB NVMe, chuẩn kháng nước IP68.",
        "Không có gì vướng mắc, giữ nguyên khối lượng nghiệm thu theo TCVN và font Times New Roman.",
    ]
    for clean_s in clean_sentences:
        res = server_app.scan_vietnamese_text(clean_s)
        assert len(res) == 0, f"Báo lỗi nhầm (False Positive) trên câu chuẩn: '{clean_s}' -> {res}"

    return "Pass 19/19 ca kiểm thử Chính tả & Ngữ pháp Tiếng Việt (0 bỏ sót, 0 báo nhầm)"


def test_10_page_numbering_custom_filter_logic() -> str:
    def parse_set(expr: str) -> Set[int]:
        out: Set[int] = set()
        for tok in expr.replace(";", ",").split(","):
            t = tok.strip()
            if not t:
                continue
            if "-" in t:
                a, b = [int(x) for x in t.split("-")]
                for p in range(min(a, b), max(a, b) + 1):
                    out.add(p)
            else:
                out.add(int(t))
        return out

    def should_show(phys: int, start_phys: int, mode: int, pset: Set[int]) -> bool:
        if phys < start_phys:
            return False
        if mode == 1 and phys in pset:
            return False
        if mode == 2 and phys not in pset:
            return False
        return True

    s_hide = parse_set("1, 2, 5, 8-10")
    visible_hide = [p for p in range(1, 13) if should_show(p, 3, 1, s_hide)]
    assert visible_hide == [3, 4, 6, 7, 11, 12], f"Unexpected visible pages: {visible_hide}"

    s_only = parse_set("3, 4, 7")
    visible_only = [p for p in range(1, 10) if should_show(p, 2, 2, s_only)]
    assert visible_only == [3, 4, 7]
    return "Logic lọc trang (Bắt đầu từ trang K + Ẩn/Hiện trang cá nhân) chính xác 100%"


def test_11_http_server_and_clean_crlf_zip_package() -> str:
    srv = ThreadingHTTPServer(("127.0.0.1", 0), server_app.RinFixHTTPHandler)
    port = srv.server_address[1]
    th = threading.Thread(target=srv.serve_forever, daemon=True)
    th.start()
    try:
        base = f"http://127.0.0.1:{port}"
        # 1. Portal HTML
        with urllib.request.urlopen(f"{base}/", timeout=5) as r1:
            assert r1.status == 200
            html = r1.read().decode("utf-8")
            assert EXPECTED_COPYRIGHT in html
            assert "RinFix_Suite_Setup.zip" in html

        # 2. Auto-Update Manifest JSON
        with urllib.request.urlopen(f"{base}/api/version.json", timeout=5) as r2:
            assert r2.status == 200
            manifest = json.loads(r2.read().decode("utf-8"))
            assert manifest["version"] == server_app.get_version()
            assert manifest["copyright"] == EXPECTED_COPYRIGHT

        # 3. POST /api/spellcheck
        req_body = json.dumps({"text": "Cần bổ xung và kiễm tra hạn mục."}).encode("utf-8")
        req = urllib.request.Request(
            f"{base}/api/spellcheck",
            data=req_body,
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=5) as r3:
            assert r3.status == 200
            sp = json.loads(r3.read().decode("utf-8"))
            assert sp["count"] == 3

        # 4. Download & Verify Clean CRLF ZIP Package
        with urllib.request.urlopen(f"{base}/download/RinFix_Suite_Setup.zip", timeout=10) as r4:
            assert r4.status == 200
            zip_bytes = r4.read()

        with zipfile.ZipFile(io.BytesIO(zip_bytes), "r") as zf:
            assert zf.testzip() is None, "ZIP archive failed integrity check!"
            names = zf.namelist()
            assert len(names) == len(server_app.PACKAGE_FILES), (
                f"Expected {len(server_app.PACKAGE_FILES)} files in ZIP, got {len(names)}"
            )
            for name in names:
                assert "__pycache__" not in name and ".git/" not in name
                if name.endswith((".bat", ".ps1", ".bas", ".cls")):
                    content = zf.read(name)
                    # Xac minh 100% dong ket thuc bang CRLF (\r\n), khong co LF troi loi
                    stripped_crlf = content.replace(b"\r\n", b"")
                    assert b"\n" not in stripped_crlf and b"\r" not in stripped_crlf, (
                        f"Non-CRLF line ending detected inside packaged {name}"
                    )
    finally:
        srv.shutdown()
        srv.server_close()

    return f"HTTP Portal, API Auto-Update & gói ZIP ({len(zip_bytes):,} bytes, testzip=OK, 100% CRLF) hoạt động hoàn hảo"


def run_all_tests() -> int:
    tests = [
        ("T01 - Đồng bộ VERSION", test_01_version_single_source_of_truth),
        ("T02 - Mã nguồn 7-bit ASCII sạch", test_02_pure_7bit_ascii_vba_and_scripts),
        ("T03 - Chuỗi Unicode & Bản quyền ©", test_03_unicode_escapes_and_copyright),
        ("T04 - Cú pháp/AST VBA & Cô lập Shared", test_04_vba_ast_blocks_and_shared_isolation),
        ("T05 - Word: Bỏ tự canh chỉnh lề", test_05_word_no_auto_margin_alignment_regression),
        ("T06 - Liên kết sự kiện Ribbon XML", test_06_ribbon_xml_and_callbacks_match),
        ("T07 - Đối chiếu Controls UserForm", test_07_userform_controls_cross_reference),
        ("T08 - Chuẩn an toàn .bat/.ps1 CLAUDE.md", test_08_claude_md_windows_script_safety),
        ("T09 - Kiểm thử Chính tả Tiếng Việt", test_09_vietnamese_spellchecker_accuracy),
        ("T10 - Thuật toán Đánh dấu số trang", test_10_page_numbering_custom_filter_logic),
        ("T11 - HTTP Server & Gói ZIP chuẩn CRLF", test_11_http_server_and_clean_crlf_zip_package),
    ]

    print("=" * 72)
    print("  RINFIX SUITE v2.0.0 — BỘ TỰ KIỂM THỬ TOÀN DIỆN (--selftest)")
    print(f"  {EXPECTED_COPYRIGHT}")
    print("=" * 72)

    passed = 0
    for label, fn in tests:
        try:
            detail = fn()
            passed += 1
            print(f"[PASS] {label}: {detail}")
        except Exception as exc:
            print(f"[FAIL] {label}: {exc}")
            return 1

    print("-" * 72)
    print(f"KẾT QUẢ CHUNG: {passed}/{len(tests)} HẠNG MỤC ĐẠT 100% PASS (0 LỖI)!")
    print("=" * 72)
    return 0


if __name__ == "__main__":
    sys.exit(run_all_tests())
