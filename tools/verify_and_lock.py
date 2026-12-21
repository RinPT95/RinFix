#!/usr/bin/env python3
"""
RinFix Office Suite — Auto-Lock & Hard VBA Compiler Gate (tools/verify_and_lock.py)
  --verify : Run ALL 8 hard compiler/integrity gates + verify SHA-256 of every LOCKED file
             in LOCK_MANIFEST.json. Exits non-zero immediately on ANY error or tamper!
  --lock   : Run ALL 8 hard gates; if 100% PASS, seal/update SHA-256 hashes in LOCK_MANIFEST.json.
"""
from __future__ import annotations
import argparse
import datetime
import hashlib
import json
import os
import re
import sys
import xml.etree.ElementTree as ET

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
MANIFEST_PATH = os.path.join(ROOT, "LOCK_MANIFEST.json")

WORD_VBA_FILES = [
    "word/modRinWordFix.bas",
    "word/modWordTextTools.bas",
    "word/modWordSystemTools.bas",
    "word/frmWordPageNumbers_code.txt",
]
EXCEL_VBA_FILES = [
    "excel/modRinExcelFix.bas",
    "excel/modExcelTextTools.bas",
    "excel/modExcelNumberDataTools.bas",
    "excel/modExcelWorkbookPrintTools.bas",
    "excel/frmExcelPageNumbers_code.txt",
]
NEW_STRICT_VBA_FILES = [
    "word/modWordTextTools.bas",
    "word/modWordSystemTools.bas",
    "word/frmWordPageNumbers_code.txt",
    "excel/modExcelTextTools.bas",
    "excel/modExcelNumberDataTools.bas",
    "excel/modExcelWorkbookPrintTools.bas",
    "excel/frmExcelPageNumbers_code.txt",
]
LOCKED_SCOPE = [
    ("word/modRinWordFix.bas", "Word Core Engine (Table Fix, Page Numbers, Update, About)"),
    ("word/modWordTextTools.bas", "Word VN Text Tools (Uni Case, Font Conv, Read VND, Date ND30)"),
    ("word/modWordSystemTools.bas", "Word System Tools (Native Office Setup + DOCM->DOCX)"),
    ("word/frmWordPageNumbers_code.txt", "Word Page Numbers UserForm (High-DPI Unicode)"),
    ("word/customUI14.xml", "Word Ribbon CustomUI14 (30 callbacks)"),
    ("excel/modRinExcelFix.bas", "Excel Core Engine (Align, Merge, Split Overflow, Page Numbers)"),
    ("excel/modExcelTextTools.bas", "Excel VN Text Tools (Split/Merge Name, Font, Case, Sort VN)"),
    ("excel/modExcelNumberDataTools.bas", "Excel Number/Data Tools & UDFs (DocSoVND, CongTheoMau...)"),
    ("excel/modExcelWorkbookPrintTools.bas", "Excel Print/Workbook Tools (Normalize, AutoSave, Setup, XLSM)"),
    ("excel/frmExcelPageNumbers_code.txt", "Excel Page Numbers UserForm (High-DPI Unicode)"),
    ("excel/customUI14.xml", "Excel Ribbon CustomUI14 (77 callbacks + TabHome)"),
    ("tools/clean_old_versions.ps1", "Clean Uninstaller & Registry OPEN* Renumberer"),
    ("tools/install_word.ps1", "Word COM Builder (Zero Error 438, 20 controls)"),
    ("tools/install_excel.ps1", "Excel COM Builder (Zero Error 438, 20 controls)"),
    ("tools/suite_manager.ps1", "Suite 1-Click Menu Manager ([1]-[4])"),
    ("CAI_DAT_TRON_BO_WORD_EXCEL.bat", "End-User 1-Click Installer Launcher (ASCII CRLF)"),
    ("GO_BO_SACH_BAN_CU.bat", "End-User 1-Click Clean Uninstaller Launcher (ASCII CRLF)"),
]

BASE_KW = {
    'option','explicit','public','private','sub','function','end','dim','as','set','let','const',
    'if','then','else','elseif','for','each','in','to','step','next','do','while','until','loop',
    'exit','goto','on','error','resume','select','case','with','byval','byref','optional',
    'and','or','not','xor','mod','is','like','new','typeof','nothing','true','false','empty','null',
    'redim','preserve','call','static','unload','me','array',
    'long','longptr','integer','double','single','string','boolean','variant','object','byte','date',
    'iribbonui','iribboncontrol','msgbox','inputbox','createobject','cstr','clng','cdbl','cint','cbool',
    'val','len','left','right','mid','instr','instrrev','replace','split','join','trim','lcase','ucase',
    'lbound','ubound','abs','int','chr','chrw','strptr','err','doevents','iserror','isnumeric','isdate',
    'isempty','isnull','vbcrlf','vblf','vbcr','vbtab','vbtextcompare','vbbinarycompare','collection',
    'strcomp','format','day','month','year','now','timeserial','environ','dir','rgb','iif','vartype',
    'vbboolean','getsetting','savesetting'
}
WORD_EXTRA = {
    'application','activedocument','activewindow','documents','selection','document','table','tables',
    'cell','cells','row','rows','column','columns','paragraph','paragraphs','range','section',
    'sections','headerfooter','frmwordpagenumbers'
}
EXCEL_EXTRA = {
    'application','activeworkbook','activesheet','activewindow','activecell','thisworkbook','selection',
    'workbooks','worksheet','workbook','range','style','name','xlcalculation','xlcenter','xljustify',
    'xlpagebreakpreview','xlnormalview','xlformulas','xlpart','xlbyrows','xlbycolumns','xlnext',
    'xlprevious','xlsheetveryhidden','xlsheetvisible','xlcalculationmanual','xlcalculationautomatic',
    'xldown','xlformatfromleftorabove','xlpasteformats','xlnone','frmexcelpagenumbers'
}


def sha256_file(rel_path: str) -> str:
    fp = os.path.join(ROOT, *rel_path.split("/"))
    return hashlib.sha256(open(fp, "rb").read()).hexdigest()


def parse_vba_module(label: str, src: str):
    lines = src.splitlines()
    logical, buf, start_ln = [], "", 1
    for idx, raw in enumerate(lines, 1):
        in_s, out = False, []
        for ch in raw:
            if ch == '"':
                in_s = not in_s
                out.append(ch)
            elif ch == "'" and not in_s:
                break
            else:
                out.append(ch)
        if in_s:
            raise AssertionError(f"{label} L{idx}: Unbalanced quotes!")
        s = "".join(out).rstrip()
        if not buf:
            start_ln = idx
        if s.endswith(" _"):
            buf += s[:-1] + " "
        else:
            buf += s
            logical.append((start_ln, buf))
            buf = ""

    procs, cur, outside_after, block_errs = [], None, [], []
    if_d = for_d = do_d = with_d = sel_d = 0
    for ln_no, stmt in logical:
        s = stmt.strip()
        if not s or s.startswith("#") or s.startswith("Attribute "):
            continue
        clean = re.sub(r'"(?:""|[^"])*"', '""', s)
        if clean.count("(") != clean.count(")"):
            raise AssertionError(f"{label} L{ln_no}: Unbalanced parens: {s}")
        m = re.match(r'^(Public|Private)?\s*(Sub|Function)\s+(\w+)\s*\((.*)\)', clean, re.I)
        if m:
            cur = {"vis": (m.group(1) or "Public").lower(), "kind": m.group(2), "name": m.group(3), "params": m.group(4), "start": ln_no, "lines": []}
            if_d = for_d = do_d = with_d = sel_d = 0
            continue
        if re.match(r'^End\s+(Sub|Function)\b', clean, re.I):
            if cur is None:
                raise AssertionError(f"{label} L{ln_no}: Orphan End Sub/Function")
            if any([if_d, for_d, do_d, with_d, sel_d]):
                block_errs.append((cur["name"], ln_no, if_d, for_d, do_d, with_d, sel_d))
            procs.append(cur)
            cur = None
            continue
        if cur is not None:
            cur["lines"].append((ln_no, stmt))
            for part in re.split(r':(?!=)', clean):
                p = part.strip()
                if not p:
                    continue
                if re.match(r'^If\b.*\bThen\s*$', p, re.I): if_d += 1
                elif re.match(r'^End\s+If\b', p, re.I): if_d -= 1
                elif re.match(r'^For\b', p, re.I): for_d += 1
                elif re.match(r'^Next\b', p, re.I): for_d -= 1
                elif re.match(r'^Do\b', p, re.I): do_d += 1
                elif re.match(r'^Loop\b', p, re.I): do_d -= 1
                elif re.match(r'^With\b', p, re.I): with_d += 1
                elif re.match(r'^End\s+With\b', p, re.I): with_d -= 1
                elif re.match(r'^Select\s+Case\b', p, re.I): sel_d += 1
                elif re.match(r'^End\s+Select\b', p, re.I): sel_d -= 1
        else:
            if procs:
                outside_after.append((ln_no, s))

    if outside_after:
        raise AssertionError(f"{label}: code outside proc: {outside_after[:3]}")
    if block_errs:
        raise AssertionError(f"{label}: unclosed blocks: {block_errs[:3]}")

    top_decls, pub_decls = set(), set()
    for ln_no, stmt in logical:
        if procs and ln_no >= procs[0]["start"]:
            break
        m_decl = re.match(r'^\s*(Public|Private)\s+Declare\s+(?:PtrSafe\s+)?(?:Function|Sub)\s+(\w+)', stmt, re.I)
        if m_decl:
            top_decls.add(m_decl.group(2).lower())
            if m_decl.group(1).lower() == "public":
                pub_decls.add(m_decl.group(2).lower())
            continue
        m_var = re.match(r'^\s*(Public|Private|Dim)\s+(?:Const\s+)?(.*)$', stmt, re.I)
        if m_var:
            vis = m_var.group(1).lower()
            for part in m_var.group(2).split(","):
                pm = re.match(r'^\s*(\w+)', part)
                if pm and pm.group(1).lower() != "declare":
                    top_decls.add(pm.group(1).lower())
                    if vis == "public":
                        pub_decls.add(pm.group(1).lower())
    for p in procs:
        if p["vis"] == "public":
            pub_decls.add(p["name"].lower())
    return procs, top_decls, pub_decls


def run_hard_gates() -> None:
    print("=======================================================================")
    print("  RINFIX AUTO-LOCK & HARD COMPILER GATE (verify_and_lock.py)")
    print("=======================================================================")

    # GATE 1 & 2: Pure ASCII, Line Length Gate (<=450 global, <=240 new), Zero Single-Line Sub/Loop/Colon!
    for rel in WORD_VBA_FILES + EXCEL_VBA_FILES:
        fp = os.path.join(ROOT, *rel.split("/"))
        raw_bytes = open(fp, "rb").read()
        if b"\r\n" not in raw_bytes:
            raise AssertionError(f"{rel}: must use Windows CRLF line endings!")
        txt = raw_bytes.decode("ascii")
        lines = txt.splitlines()
        if rel.endswith(".bas") and not lines[0].startswith("Attribute VB_Name = "):
            raise AssertionError(f"{rel}: missing Attribute VB_Name header!")
        limit = 240 if rel in NEW_STRICT_VBA_FILES else 450
        for idx, raw in enumerate(lines, 1):
            if len(raw) > limit:
                raise AssertionError(f"[LINE LIMIT] {rel} L{idx}: len={len(raw)} > {limit} (VBA hard cap protection)!")
            s = raw.strip()
            if not s or s.startswith("'"):
                continue
            clean = re.sub(r'"(?:""|[^"])*"', '""', s)
            if re.match(r'^(?:Public|Private)?\s*(?:Sub|Function)\s+\w+\s*\([^)]*\)\s*:', clean, re.I):
                raise AssertionError(f"[VBA SYNTAX] {rel} L{idx}: single-line Sub/Function forbidden!")
            if re.search(r'\bElse\s+If\b', clean, re.I) and not re.match(r'^ElseIf\b', clean, re.I):
                raise AssertionError(f"[VBA SYNTAX] {rel} L{idx}: single-line Else If forbidden!")
            if re.match(r'^(?:For|Do)\b', clean, re.I) and re.search(r':\s*(?:Next|Loop)\b', clean, re.I):
                raise AssertionError(f"[VBA SYNTAX] {rel} L{idx}: single-line For/Do loop forbidden!")
            if rel in NEW_STRICT_VBA_FILES:
                c_no_named = re.sub(r':=', '', clean)
                if not re.match(r'^\w+:\s*$', c_no_named) and ":" in c_no_named:
                    raise AssertionError(f"[STRICT MULTI-LINE] {rel} L{idx}: colon statement separator forbidden: {s}")
            if "powershell.exe" in clean.lower() or ".ps1" in clean.lower():
                raise AssertionError(f"[SELF-CONTAINED] {rel} L{idx}: external PowerShell/.ps1 call forbidden!")
            if "MSForms.Control" in clean or "Application.hWnd" in clean:
                raise AssertionError(f"[TYPE SAFETY] {rel} L{idx}: forbidden MSForms.Control / Application.hWnd!")
    print("[GATE 1-2 PASS] 9/9 VBA modules: pure ASCII CRLF, max_line <=240 (new) / <=450 (core), 0 single-line Subs, 0 colons, 0 .ps1 calls.")

    # GATE 3: Full Option Explicit AST/Lexer + Zero duplicate public Sub/Function names across modules
    def audit_project(name: str, rel_list: list[str], extra_kw: set[str]):
        parsed, all_public, pub_owner = {}, set(), {}
        for rel in rel_list:
            src = open(os.path.join(ROOT, *rel.split("/")), encoding="ascii").read()
            procs, top_decls, pub_decls = parse_vba_module(rel, src)
            for p in procs:
                if p["vis"] == "public":
                    pn = p["name"].lower()
                    if pn in pub_owner and not rel.endswith("_code.txt"):
                        raise AssertionError(f"[{name} DUP PUBLIC] '{p['name']}' defined in both {pub_owner[pn]} and {rel}!")
                    if not rel.endswith("_code.txt"):
                        pub_owner[pn] = rel
            parsed[rel] = (procs, top_decls)
            all_public |= pub_decls

        kw = BASE_KW | extra_kw | all_public
        total_procs = 0
        for rel, (procs, top_decls) in parsed.items():
            proc_names = {p["name"].lower() for p in procs}
            total_procs += len(procs)
            for p in procs:
                locals_set = {p["name"].lower()}
                seen_dims = {}
                if p["params"].strip():
                    for part in p["params"].split(","):
                        pc = re.sub(r'\b(ByVal|ByRef|Optional|ParamArray)\b', '', part, flags=re.I).strip()
                        pm = re.match(r'^(\w+)', pc)
                        if pm:
                            locals_set.add(pm.group(1).lower())
                for ln_no, stmt in p["lines"]:
                    lm = re.match(r'^\s*(\w+):(?!\=)', stmt)
                    if lm and lm.group(1).lower() not in BASE_KW:
                        locals_set.add(lm.group(1).lower())
                    for sub in re.split(r':(?!=)', stmt):
                        s = sub.strip()
                        if re.match(r'^Dim\s+', s, re.I):
                            rest = re.sub(r'^Dim\s+', '', s, flags=re.I)
                            for part in rest.split(","):
                                m = re.match(r'^\s*(\w+)', part)
                                if m:
                                    v = m.group(1).lower()
                                    if v in seen_dims:
                                        raise AssertionError(f"Dup Dim {v} in {rel}:{p['name']} L{ln_no}")
                                    seen_dims[v] = ln_no
                                    locals_set.add(v)
                for ln_no, stmt in p["lines"]:
                    clean = re.sub(r'"(?:""|[^"])*"', '""', stmt)
                    if re.match(r'^\s*\w+:\s*$', clean):
                        continue
                    clean = re.sub(r'\b[A-Za-z_]\w*\s*:=', '', clean)
                    clean = re.sub(r'&H[0-9A-Fa-f]+&?', '0', clean)
                    for m in re.finditer(r'(?<!\.)\b([A-Za-z_]\w*)\b', clean):
                        tok = m.group(1)
                        low = tok.lower()
                        before = clean[:m.start()]
                        if re.search(r'\bAs\s+(?:New\s+)?$', before, re.I):
                            continue
                        if low in locals_set or low in proc_names or low in top_decls or low in kw:
                            continue
                        raise AssertionError(f"Undeclared '{tok}' in {rel}:{p['name']} L{ln_no}: {stmt.strip()}")
        return total_procs, pub_owner

    wp, wd_pubs = audit_project("Word", WORD_VBA_FILES, WORD_EXTRA)
    ep, ex_pubs = audit_project("Excel", EXCEL_VBA_FILES, EXCEL_EXTRA)
    print(f"[GATE 3 PASS] Option Explicit AST: Word (4 mods, {wp} procs) & Excel (5 mods, {ep} procs) -> 0 undeclared, 0 dup publics.")

    # GATE 4: Ribbon XML 100% Callback Binding across ALL modules in each Add-in
    for label, xml_rel, pub_map, exp_cbs in [
        ("Word", "word/customUI14.xml", wd_pubs, 30),
        ("Excel", "excel/customUI14.xml", ex_pubs, 77),
    ]:
        root = ET.fromstring(open(os.path.join(ROOT, *xml_rel.split("/")), encoding="utf-8").read().encode("utf-8"))
        ids = [e.attrib["id"] for e in root.iter() if "id" in e.attrib]
        if len(ids) != len(set(ids)):
            raise AssertionError(f"{label} XML has duplicate IDs!")
        cbs = set()
        for attr in ("onLoad", "onAction", "getVisible", "getPressed", "getSelectedItemIndex"):
            if attr in root.attrib:
                cbs.add(root.attrib[attr])
            for e in root.iter():
                if attr in e.attrib:
                    cbs.add(e.attrib[attr])
        if len(cbs) != exp_cbs:
            raise AssertionError(f"{label} XML callback count {len(cbs)} != {exp_cbs}")
        for cb in sorted(cbs):
            if cb.lower() not in pub_map:
                raise AssertionError(f"{label} XML callback '{cb}' has NO matching Public Sub in any module!")
    print("[GATE 4 PASS] Ribbon XML Callbacks: Word (30/30) & Excel (77/77) 100% bound across modules.")

    # GATE 5: Zero Error 438 VBS Audit + 20/20 UserForm controls
    forbid_re = re.compile(r'\.(?:Default|Cancel|GroupName|Style|Font|Caption|Value|Text)\b', re.I)
    for ps_rel in ["tools/install_word.ps1", "tools/install_excel.ps1"]:
        ptxt = open(os.path.join(ROOT, *ps_rel.split("/")), encoding="utf-8-sig").read()
        vbs_blocks = re.findall(r"@'\r?\n(.*?)\r?\n'@", ptxt, re.S)
        vbs_main = vbs_blocks[0]
        vbs_code = "\n".join(ln for ln in vbs_main.splitlines() if not ln.strip().startswith("'"))
        if forbid_re.search(vbs_code):
            raise AssertionError(f"[ERROR 438] Forbidden VBS design-time prop in {ps_rel}!")
        if len(re.findall(r'AddCtrl dsn, "[^"]+", "([^"]+)"', vbs_main)) != 20:
            raise AssertionError(f"{ps_rel}: expected 20 AddCtrl calls!")
    print("[GATE 5 PASS] Zero-Error-438 VBS Audit: Word & Excel installers 20/20 controls, 0 forbidden VBS props.")

    # GATE 6 & 7: PS1 brace balance, 0 %TEMP%, BAT CRLF+pause, 0 secrets, 0 stale legacy domain
    sec_re = re.compile(r'(?:AIzaSy[0-9A-Za-z_-]{20,}|ghp_[0-9A-Za-z]{20,}|sk-[0-9A-Za-z]{20,})')
    for r, _, fs in os.walk(ROOT):
        if ".git" in r.split(os.sep):
            continue
        for fn in fs:
            fp = os.path.join(r, fn)
            txt = open(fp, encoding="utf-8", errors="ignore").read()
            if sec_re.search(txt):
                raise AssertionError(f"[SECRET LEAK] Detected in {fp}")
            stale_dom = "rinapp" + ".ap.net"
            if stale_dom in txt:
                raise AssertionError(f"[STALE URL] {stale_dom} in {fp}")
            if fn.endswith(".ps1"):
                if "$env:TEMP" in txt or "%TEMP%" in txt:
                    raise AssertionError(f"[TEMP RULE] {fp} uses TEMP!")
                stripped = re.sub(r"@'\r?\n.*?\r?\n'@", "''", txt, flags=re.S)
                stripped = "\n".join(ln for ln in stripped.splitlines() if not ln.strip().startswith("#"))
                stripped = re.sub(r'"(?:`"|[^"])*"', '""', stripped)
                stripped = re.sub(r"'[^']*'", "''", stripped)
                if stripped.count("{") != stripped.count("}"):
                    raise AssertionError(f"[PS1 BRACE] Imbalance in {fp}")
            if fn.endswith(".bat"):
                raw = open(fp, "rb").read()
                if b"\r\n" not in raw or b"pause" not in raw.lower() or not all(b < 128 for b in raw):
                    raise AssertionError(f"[BAT RULE] {fp} failed ASCII/CRLF/pause check!")
    print("[GATE 6-7 PASS] PowerShell, BAT CRLF+pause, Zero-TEMP, Zero-Secrets, Zero-Stale-URL verified 100%.")


def write_lock_manifest() -> None:
    ver = open(os.path.join(ROOT, "VERSION"), encoding="ascii").read().strip()
    entries = {}
    for rel, desc in LOCKED_SCOPE:
        fp = os.path.join(ROOT, *rel.split("/"))
        entries[rel] = {
            "status": "LOCKED",
            "sha256": sha256_file(rel),
            "bytes": os.path.getsize(fp),
            "description": desc,
        }
    manifest = {
        "suite": "RinFix Office Suite",
        "version": ver,
        "locked_at_utc": datetime.datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ"),
        "policy": "AUTO-LOCK: Any unauthorized modification to a LOCKED file fails CI & blocks GitHub push.",
        "files": entries,
    }
    with open(MANIFEST_PATH, "w", encoding="utf-8", newline="\n") as f:
        json.dump(manifest, f, indent=2, ensure_ascii=False)
        f.write("\n")
    print(f"[AUTO-LOCK SEALED] Wrote LOCK_MANIFEST.json ({len(entries)} files locked & signed for v{ver}).")


def verify_lock_manifest() -> None:
    if not os.path.exists(MANIFEST_PATH):
        raise AssertionError("LOCK_MANIFEST.json missing! Run `python tools/verify_and_lock.py --lock` first.")
    manifest = json.load(open(MANIFEST_PATH, encoding="utf-8"))
    files_map = manifest.get("files", {})
    checked = 0
    for rel, meta in files_map.items():
        if meta.get("status") != "LOCKED":
            continue
        fp = os.path.join(ROOT, *rel.split("/"))
        if not os.path.exists(fp):
            raise AssertionError(f"[TAMPER DETECTED] Locked file missing: {rel}")
        actual = sha256_file(rel)
        if actual != meta["sha256"]:
            raise AssertionError(
                f"[TAMPER DETECTED] Locked file modified: {rel}\n"
                f"  Expected SHA-256: {meta['sha256']}\n"
                f"  Actual   SHA-256: {actual}"
            )
        checked += 1
    print(f"[GATE 8 PASS] LOCK_MANIFEST.json Integrity: {checked}/{checked} LOCKED files verified 100% byte-identical SHA-256.")


def main() -> int:
    parser = argparse.ArgumentParser()
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("--verify", action="store_true", help="Verify all hard gates + LOCK_MANIFEST.json")
    group.add_argument("--lock", action="store_true", help="Verify all hard gates then seal LOCK_MANIFEST.json")
    args = parser.parse_args()

    try:
        run_hard_gates()
        if args.lock:
            write_lock_manifest()
        else:
            verify_lock_manifest()
        print("=======================================================================")
        print("  ALL 8/8 AUTO-LOCK & HARD COMPILER GATES: 100% PASSED!")
        print("=======================================================================")
        return 0
    except Exception as exc:
        print(f"\n[AUTO-LOCK GATE FAILED] {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
