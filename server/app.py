#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
RinFix Suite v2.0.0 - HTTP Packaging, Live Vietnamese Spellcheck & Auto-Update Server
[LOCKED & VERIFIED] - Tang 2: Backend HTTP Service
Copyright (c) Tien Pham - BQLDA DTXD Cong trinh Nong nghiep TP Dong Nai
"""

from __future__ import annotations

import io
import json
import os
import re
import unicodedata
import zipfile
from datetime import datetime, timezone
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Dict, List, Tuple
from urllib.parse import urlparse

ROOT_DIR = Path(__file__).resolve().parent.parent
STATIC_DIR = Path(__file__).resolve().parent / "static"
DIST_DIR = ROOT_DIR / "dist"
VERSION_FILE = ROOT_DIR / "VERSION"

COPYRIGHT_TEXT = "© Tiến Phạm - BQLDA ĐTXD Công trình Nông nghiệp TP Đồng Nai"
GITHUB_REPO = "RinPT95/RinFix"
ZIP_FILENAME = "RinFix_Suite_Setup.zip"

# ==============================================================================
# 1. VIETNAMESE SPELL & GRAMMAR ENGINE (MIRRORS modRinSpellVN.bas 1:1 FOR WEB)
# ==============================================================================

VOWEL_FAMILIES: Dict[str, str] = {
    "a": "aáàảãạ",
    "a(": "ăắằẳẵặ",
    "a^": "âấầẩẫậ",
    "e": "eéèẻẽẹ",
    "e^": "êếềểễệ",
    "i": "iíìỉĩị",
    "o": "oóòỏõọ",
    "o^": "ôốồổỗộ",
    "o+": "ơớờởỡợ",
    "u": "uúùủũụ",
    "u+": "ưứừửữự",
    "y": "yýỳỷỹỵ",
}

VOWEL_MAP: Dict[str, Tuple[str, int]] = {}
for _base, _chars in VOWEL_FAMILIES.items():
    for _tone, _ch in enumerate(_chars):
        VOWEL_MAP[_ch] = (_base, _tone)

VALID_ONSETS = {
    "", "b", "c", "ch", "d", "đ", "g", "gh", "gi", "h", "k", "kh",
    "l", "m", "n", "ng", "ngh", "nh", "p", "ph", "qu", "r", "s", "t", "th", "tr", "v", "x",
}
VALID_CODAS = {"", "c", "ch", "m", "n", "ng", "nh", "p", "t"}
REPEATED_STOPWORDS = {
    "của", "và", "là", "trong", "cho", "với", "các", "những", "được", "có", "khi", "theo", "hay", "hoặc", "tại",
}

CONFUSION_PHRASES: List[Tuple[str, str]] = [
    ("bổ xung", "bổ sung"),
    ("xử dụng", "sử dụng"),
    ("sử lý", "xử lý"),
    ("sử phạt", "xử phạt"),
    ("sát nhập", "sáp nhập"),
    ("chuẩn đoán", "chẩn đoán"),
    ("thăm quan", "tham quan"),
    ("xác xuất", "xác suất"),
    ("năng xuất", "năng suất"),
    ("công xuất", "công suất"),
    ("hiệu xuất", "hiệu suất"),
    ("tần xuất", "tần suất"),
    ("áp xuất", "áp suất"),
    ("lãi xuất", "lãi suất"),
    ("sản suất", "sản xuất"),
    ("suất sắc", "xuất sắc"),
    ("xuất xắc", "xuất sắc"),
    ("xắp xếp", "sắp xếp"),
    ("xoay sở", "xoay xở"),
    ("cọ sát", "cọ xát"),
    ("dành giật", "giành giật"),
    ("giành riêng", "dành riêng"),
    ("sữa chữa", "sửa chữa"),
    ("chỉnh sữa", "chỉnh sửa"),
    ("sữa đổi", "sửa đổi"),
    ("kỷ thuật", "kỹ thuật"),
    ("kỷ sư", "kỹ sư"),
    ("thẫm định", "thẩm định"),
    ("thẫm tra", "thẩm tra"),
    ("kiễm tra", "kiểm tra"),
    ("kiễm định", "kiểm định"),
    ("kiễm nghiệm", "kiểm nghiệm"),
    ("triễn khai", "triển khai"),
    ("phát triễn", "phát triển"),
    ("chuyễn đổi", "chuyển đổi"),
    ("quãn lý", "quản lý"),
    ("tỗng hợp", "tổng hợp"),
    ("bỗ sung", "bổ sung"),
    ("hổ trợ", "hỗ trợ"),
    ("đãm bảo", "đảm bảo"),
    ("bão đảm", "bảo đảm"),
    ("bão dưỡng", "bảo dưỡng"),
    ("bão hành", "bảo hành"),
    ("tiêu chuẫn", "tiêu chuẩn"),
    ("biên bãn", "biên bản"),
    ("bãn vẽ", "bản vẽ"),
    ("kết quã", "kết quả"),
    ("hiệu quã", "hiệu quả"),
    ("khẫn trương", "khẩn trương"),
    ("cẫn thận", "cẩn thận"),
    ("chặt chẻ", "chặt chẽ"),
    ("giãm giá", "giảm giá"),
    ("hạn mục", "hạng mục"),
    ("bàng giao", "bàn giao"),
    ("chắt chắn", "chắc chắn"),
    ("vững chắt", "vững chắc"),
    ("khắt phục", "khắc phục"),
    ("bắc buộc", "bắt buộc"),
    ("liêng kết", "liên kết"),
    ("rõ ràn", "rõ ràng"),
    ("sẵn sàn", "sẵn sàng"),
    ("dễ dàn", "dễ dàng"),
    ("ngiệm thu", "nghiệm thu"),
    ("ngiên cứu", "nghiên cứu"),
    ("ngiêm túc", "nghiêm túc"),
    ("nghành", "ngành"),
]


def get_version() -> str:
    if VERSION_FILE.exists():
        return VERSION_FILE.read_text(encoding="utf-8").strip()
    return "2.0.0"


def _match_case(orig: str, sugg_lower: str) -> str:
    if not orig or not sugg_lower:
        return sugg_lower
    if orig.isupper():
        return sugg_lower.upper()
    if orig[0].isupper():
        return sugg_lower[0].upper() + sugg_lower[1:]
    return sugg_lower


def check_single_word_vn(word: str) -> Tuple[bool, str, str]:
    n = len(word)
    if n < 2 or n > 15:
        return False, "", ""
    if any(ch.isdigit() for ch in word) or (word.isupper() and n >= 2):
        return False, "", ""

    if any(ord(ch) in (0x0300, 0x0301, 0x0303, 0x0309, 0x0323) for ch in word):
        return True, "Lỗi mã Unicode Tổ hợp (dễ vỡ dấu khi in)", unicodedata.normalize("NFC", word)

    has_vn = any(ord(ch) > 127 for ch in word)
    w_low = word.lower()
    if not has_vn:
        if w_low.startswith("dd") and n >= 3:
            return True, "Lỗi dính phím gõ Telex (chưa ra chữ đ)", _match_case(word, "đ" + w_low[2:])
        return False, "", ""

    if word[0].isupper() and word[0] != word[0].lower():
        return False, "", ""

    v_start = -1
    v_end = -1
    max_tone = 0
    first_base = ""
    for idx, ch in enumerate(w_low):
        if idx == 1 and w_low[0] == "q" and ch == "u" and n >= 3:
            continue
        if idx == 1 and w_low[0] == "g" and ch == "i" and n >= 3 and w_low[2] in VOWEL_MAP:
            continue
        if ch in VOWEL_MAP:
            base, tone = VOWEL_MAP[ch]
            if tone > max_tone:
                max_tone = tone
            if v_start == -1:
                v_start = idx
                first_base = base
            elif idx > v_end + 1:
                return True, "Dính từ hoặc dư phụ âm giữa âm tiết", ""
            v_end = idx

    if v_start == -1:
        return True, "Âm tiết thiếu nguyên âm", ""

    onset = w_low[:v_start]
    vowel_cluster = w_low[v_start : v_end + 1]
    coda = w_low[v_end + 1 :]

    if onset not in VALID_ONSETS:
        return True, f"Phụ âm đầu không hợp lệ ('{onset}')", ""

    if onset in ("c", "g", "ng") and (first_base in ("e", "e^") or (first_base == "i" and onset != "g")):
        rep = {"c": "k", "g": "gh", "ng": "ngh"}[onset]
        return True, f"Sai quy tắc chính tả '{onset}' trước i/e/ê", _match_case(word, rep + w_low[v_start:])

    if onset in ("k", "gh", "ngh") and first_base in ("a", "a(", "a^", "o", "o^", "o+", "u", "u+"):
        rep = {"k": "c", "gh": "g", "ngh": "ng"}[onset]
        return True, f"Sai quy tắc chính tả '{onset}' trước a/o/ô/ơ/u/ư", _match_case(word, rep + w_low[v_start:])

    if coda not in VALID_CODAS:
        sugg = word[:-1] if (len(coda) == 1 or coda[:-1] in VALID_CODAS) else ""
        return True, f"Phụ âm cuối sai hoặc dư phím gõ ('{coda}')", sugg

    if coda in ("c", "ch", "p", "t") and max_tone not in (1, 5):
        return True, f"Âm cuối '{coda}' chỉ đi với dấu Sắc hoặc Nặng", ""

    if len(vowel_cluster) > 3:
        return True, f"Cụm nguyên âm dư ký tự ('{vowel_cluster}')", ""

    return False, "", ""


def scan_vietnamese_text(text: str, max_issues: int = 200) -> List[dict]:
    issues: List[dict] = []
    if not text or len(text) < 2:
        return issues

    # 1. Khoang trang thua truoc dau cau
    for m in re.finditer(r"(?<=\w) ([,.;!?])", text):
        if len(issues) >= max_issues:
            return issues
        issues.append({
            "offset": m.start(),
            "length": 2,
            "bad_text": m.group(0),
            "reason": "Dư khoảng trắng trước dấu câu",
            "suggestion": m.group(1),
        })

    # 2. Cap tu sai chinh ta ngu canh
    low_text = text.lower()
    for bad, good in CONFUSION_PHRASES:
        pattern = rf"(?<!\w){re.escape(bad)}(?!\w)"
        for m in re.finditer(pattern, low_text):
            if len(issues) >= max_issues:
                return issues
            orig = text[m.start() : m.end()]
            issues.append({
                "offset": m.start(),
                "length": m.end() - m.start(),
                "bad_text": orig,
                "reason": "Sai chính tả từ ngữ",
                "suggestion": _match_case(orig, good),
            })

    def _overlaps(s: int, e: int) -> bool:
        for it in issues:
            is_s = it["offset"]
            is_e = is_s + it["length"]
            if not (e <= is_s or s >= is_e):
                return True
        return False

    # 3. Quet tung tu & lap tu
    prev_low = ""
    prev_span = (-1, -1)
    for m in re.finditer(r"[0-9A-Za-z\u00C0-\u1EF9\u0300-\u0323]+", text):
        if len(issues) >= max_issues:
            break
        w = m.group(0)
        s, e = m.start(), m.end()
        w_low = w.lower()
        if prev_span[1] > 0 and w_low == prev_low and text[prev_span[1] : s] == " " and w_low in REPEATED_STOPWORDS:
            if not _overlaps(prev_span[0], e):
                issues.append({
                    "offset": prev_span[0],
                    "length": e - prev_span[0],
                    "bad_text": text[prev_span[0] : e],
                    "reason": "Lặp từ liên tiếp",
                    "suggestion": w,
                })
        bad_flag, reason, sugg = check_single_word_vn(w)
        if bad_flag and not _overlaps(s, e):
            issues.append({
                "offset": s,
                "length": e - s,
                "bad_text": w,
                "reason": reason,
                "suggestion": sugg,
            })
        prev_low = w_low
        prev_span = (s, e)

    issues.sort(key=lambda x: x["offset"])
    return issues


# ==============================================================================
# 2. CLEAN ZIP PACKAGE BUILDER (CRLF NORMALIZATION FOR .BAT & .PS1)
# ==============================================================================

PACKAGE_FILES: List[str] = [
    "VERSION",
    "README.md",
    "CHANGELOG.md",
    "CLAUDE.md",
    "CAI_DAT_RINFIX_1CLICK.bat",
    "GO_CAI_DAT_RINFIX.bat",
    "src/shared/modRinCore.bas",
    "src/shared/modRinSpellVN.bas",
    "src/excel/customUI14.xml",
    "src/excel/clsExcelAppEvents.cls",
    "src/excel/modRinExcelFix.bas",
    "src/excel/modRinExcelForms.bas",
    "src/word/customUI14.xml",
    "src/word/clsWordAppEvents.cls",
    "src/word/modRinWordFix.bas",
    "src/word/modRinWordForms.bas",
    "tools/Install_RinFix.ps1",
    "tools/Uninstall_RinFix.ps1",
    "tools/Update_RinFix.ps1",
]


def build_package_bytes() -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for rel in PACKAGE_FILES:
            fpath = ROOT_DIR / rel
            if not fpath.exists():
                continue
            raw = fpath.read_bytes()
            if rel.endswith((".bat", ".ps1", ".bas", ".cls")):
                # Chuan hoa CRLF (\r\n) cho Windows CMD / PowerShell 5.1 / Office VBE
                text_norm = raw.replace(b"\r\n", b"\n").replace(b"\r", b"\n").replace(b"\n", b"\r\n")
                raw = text_norm
            zf.writestr(f"RinFix_Suite/{rel}", raw)
    data = buf.getvalue()
    with zipfile.ZipFile(io.BytesIO(data), "r") as verify_zf:
        bad = verify_zf.testzip()
        if bad is not None:
            raise RuntimeError(f"Corrupted entry in ZIP archive: {bad}")
    DIST_DIR.mkdir(parents=True, exist_ok=True)
    (DIST_DIR / ZIP_FILENAME).write_bytes(data)
    return data


def get_version_manifest(host_header: str = "") -> dict:
    ver = get_version()
    base_url = f"http://{host_header}" if host_header else f"https://github.com/{GITHUB_REPO}/releases/latest"
    dl_url = (
        f"http://{host_header}/download/{ZIP_FILENAME}"
        if host_header
        else f"https://github.com/{GITHUB_REPO}/releases/latest/download/{ZIP_FILENAME}"
    )
    return {
        "app": "RinFix Suite (Word & Excel Add-in)",
        "version": ver,
        "published_at": datetime.now(timezone.utc).strftime("%Y-%m-%d"),
        "repo": GITHUB_REPO,
        "github_url": f"https://github.com/{GITHUB_REPO}",
        "github_release_download_url": f"https://github.com/{GITHUB_REPO}/releases/latest/download/{ZIP_FILENAME}",
        "download_url": dl_url,
        "portal_url": base_url,
        "notes": (
            "- Đồng bộ mặc định font Times New Roman (có bảng xác nhận khi mở file)\n"
            "- Word: Bỏ tự canh chỉnh lề, fix chuẩn tràn đều ô/khung/cột siêu mượt\n"
            "- Excel: Tự thêm dòng khi cấu hình thiết bị quá dài & dàn đều kín 1 trang\n"
            "- Kiểm tra chính tả Tiếng Việt, căn gọn ảnh trong ô không méo & đánh số trang chuyên sâu"
        ),
        "changelog": [
            "Mặc định Font Times New Roman cho mọi file Word & Excel mở lên (kể cả file tải về) kèm hộp thoại xác nhận",
            "Word: Bỏ tự canh chỉnh lề; tối ưu tốc độ Fix tràn đều nội dung trong trang, ô, khung và cột",
            "Excel: Tự động thêm dòng nối tiếp liền viền khi cấu hình thiết bị quá dài (>409pt hoặc tràn trang) và dàn đều 1 trang",
            "Kiểm tra lỗi Chính tả & Ngữ pháp Tiếng Việt Offline kèm bảng nổi điều hướng mũi tên sửa thủ công",
            "Quét & chuẩn hóa Hình ảnh nằm gọn chính giữa khung ô/cột không bị móp méo (LockAspectRatio)",
            "Đánh dấu số trang chuyên sâu (Trên/Dưới, Trái/Giữa/Phải, Hiện/Ẩn trang cụ thể, Bắt đầu từ trang K)",
            "Tự động liên kết & nâng cấp trực tiếp từ GitHub Releases",
        ],
        "copyright": COPYRIGHT_TEXT,
    }


# ==============================================================================
# 3. HTTP REQUEST HANDLER
# ==============================================================================

class RinFixHTTPHandler(BaseHTTPRequestHandler):
    def log_message(self, fmt: str, *args) -> None:
        # Giu log gon sach
        pass

    def _send_json(self, payload: dict, status: int = 200) -> None:
        raw = json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        self.send_header("Access-Control-Allow-Origin", "*")
        self.end_headers()
        self.wfile.write(raw)

    def do_OPTIONS(self) -> None:
        self.send_response(204)
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.end_headers()

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        path = parsed.path

        if path == "/favicon.ico":
            svg = (
                b'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 32 32">'
                b'<rect width="32" height="32" rx="6" fill="#1b5e3a"/>'
                b'<text x="16" y="22" font-family="Georgia,serif" font-size="18" '
                b'font-weight="bold" fill="#ffffff" text-anchor="middle">R</text></svg>'
            )
            self.send_response(200)
            self.send_header("Content-Type", "image/svg+xml")
            self.send_header("Content-Length", str(len(svg)))
            self.end_headers()
            self.wfile.write(svg)
            return

        if path in ("/", "/index.html"):
            index_file = STATIC_DIR / "index.html"
            if not index_file.exists():
                self._send_json({"error": "Portal UI not initialized"}, 404)
                return
            html_bytes = index_file.read_bytes()
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(html_bytes)))
            self.end_headers()
            self.wfile.write(html_bytes)
            return

        if path in ("/api/version", "/api/version.json", "/api/health"):
            host = self.headers.get("Host", "")
            self._send_json(get_version_manifest(host))
            return

        if path in (f"/download/{ZIP_FILENAME}", "/download/latest.zip"):
            data = build_package_bytes()
            self.send_response(200)
            self.send_header("Content-Type", "application/zip")
            self.send_header("Content-Disposition", f'attachment; filename="{ZIP_FILENAME}"')
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)
            return

        self._send_json({"error": "Not Found", "path": path}, 404)

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/api/spellcheck":
            length = int(self.headers.get("Content-Length", "0") or "0")
            body = self.rfile.read(min(length, 512_000)).decode("utf-8", errors="replace")
            try:
                req = json.loads(body) if body else {}
            except json.JSONDecodeError:
                self._send_json({"error": "Invalid JSON"}, 400)
                return
            text = str(req.get("text", ""))
            issues = scan_vietnamese_text(text)
            self._send_json({
                "count": len(issues),
                "issues": issues,
                "copyright": COPYRIGHT_TEXT,
            })
            return

        self._send_json({"error": "Not Found"}, 404)


def run_server(host: str = "0.0.0.0", port: int = 8080) -> None:
    srv = ThreadingHTTPServer((host, port), RinFixHTTPHandler)
    print(f"[RinFix HTTP Server v{get_version()}] Listening on http://{host}:{port}")
    print(f"Copyright: {COPYRIGHT_TEXT}")
    srv.serve_forever()


if __name__ == "__main__":
    port_env = int(os.environ.get("RINFIX_PORT", "8080"))
    run_server(port=port_env)
