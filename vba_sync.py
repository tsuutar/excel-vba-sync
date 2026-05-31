# vba_sync.py
# Production-grade VBA Sync Tool: pull (Excel->folder) / push (folder->Excel)
#
# Folder structure (source root = vba_src):
#   vba_src/Module/*.bas
#   vba_src/Class/*.cls
#   vba_src/Form/*.frm + *.frx
#   vba_src/Document/*.cls  (ThisWorkbook / Sheet modules)
#
# Push policy:
#   - Folder is source of truth.
#   - Std/Class/Form: delete components missing in folder; replace by remove+import.
#   - Document modules cannot be deleted: overwrite code from src/Document; if missing, clear code (default).
#
# Requirements:
#   - Windows + Excel installed
#   - pip install pywin32
#   - Excel Trust Center: "Trust access to the VBA project object model" must be enabled for push/pull.

from __future__ import annotations

import argparse
import gc
import re
import shutil
import sys
import time
from dataclasses import dataclass
from datetime import datetime

from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pywintypes
import pythoncom
import win32com.client  # pywin32


# VBIDE.vbext_ComponentType
VBEXT_CT_STDMODULE = 1
VBEXT_CT_CLASSMODULE = 2
VBEXT_CT_MSFORM = 3
VBEXT_CT_DOCUMENT = 100

# Exported text typically contains this line
VB_NAME_RE = re.compile(
    r'^\s*Attribute\s+VB_Name\s*=\s*"([^"]+)"\s*$',
    re.IGNORECASE | re.MULTILINE
)

# When injecting into CodeModule, remove Attribute lines.
DROP_LINE_RE = re.compile(r'^\s*Attribute\s+', re.IGNORECASE)

# Excel macro security (best-effort)
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3

# Excel constants
XL_CALC_MANUAL = -4135  # xlCalculationManual
XL_CALC_AUTOMATIC = -4105  # xlCalculationAutomatic

# Retry defaults
DEFAULT_MAX_RETRIES = 10
DEFAULT_RETRY_DELAY = 1.0
COM_OP_MAX_RETRIES = 5
COM_OP_RETRY_DELAY = 0.5
COM_OP_SETTLE_DELAY = 0.3  # COMオブジェクト安定化待機


@dataclass(frozen=True)
class SrcComponent:
    name: str
    path: Path
    kind: str  # module | class | form | document


# -------------------------
# Logging
# -------------------------

def now_ts() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


class Logger:
    def __init__(self, log_file: Optional[Path] = None):
        self.log_file = log_file
        if self.log_file:
            self.log_file.parent.mkdir(parents=True, exist_ok=True)

    def write(self, line: str) -> None:
        msg = f"{now_ts()} {line}"
        print(msg)
        if self.log_file:
            with self.log_file.open("a", encoding="utf-8", newline="\n") as f:
                f.write(msg + "\n")


# -------------------------
# Text helpers
# -------------------------

def read_text_robust(p: Path) -> str:
    for enc in ("utf-8-sig", "utf-8", "cp932"):
        try:
            return p.read_text(encoding=enc)
        except UnicodeDecodeError:
            continue
    return p.read_text(encoding="utf-8", errors="replace")


def parse_vb_name_strict(text: str, file_path: Path) -> str:
    ms = VB_NAME_RE.findall(text)
    if len(ms) == 0:
        raise ValueError(f'Attribute VB_Name が見つかりません: {file_path}')
    if len(ms) > 1:
        raise ValueError(f'Attribute VB_Name が複数あります（破損/重複の疑い）: {file_path}')
    return ms[0]


def normalize_crlf(text: str) -> str:
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    return text.replace("\n", "\r\n")


def code_without_attributes(src_text: str) -> str:
    lines = [line for line in src_text.splitlines()
             if not DROP_LINE_RE.match(line)]
    out = normalize_crlf("\r\n".join(lines))
    if not out.endswith("\r\n"):
        out += "\r\n"
    return out


# -------------------------
# Folder structure
# -------------------------

KNOWN_SUBDIRS = ("Module", "Class", "Form", "Document")


def ensure_dirs(src_root: Path) -> Dict[str, Path]:
    d = {
        "module": src_root / "Module",
        "class": src_root / "Class",
        "form": src_root / "Form",
        "document": src_root / "Document",
    }
    for p in d.values():
        p.mkdir(parents=True, exist_ok=True)
    return d


def safe_clean_export_dirs(src_root: Path, logger: Logger) -> None:
    # Only delete known subfolders under src_root
    for sub in KNOWN_SUBDIRS:
        p = src_root / sub
        if p.exists() and p.is_dir():
            logger.write(f"Cleaning folder: {p}")
            shutil.rmtree(p)


def validate_workbook_path(book_path: Path) -> None:
    if not book_path.exists():
        raise FileNotFoundError(book_path)
    if book_path.suffix.lower() not in (".xlsm", ".xlsb"):
        raise ValueError(
            f"Unsupported workbook type: {book_path.suffix} (expected .xlsm/.xlsb)")


def validate_src_root_layout(src_root: Path) -> None:
    if not src_root.exists():
        raise FileNotFoundError(src_root)
    if not src_root.is_dir():
        raise NotADirectoryError(src_root)


# -------------------------
# Excel COM lifecycle + dialog suppression
# -------------------------

class ExcelSession:
    """
    Ensures:
      - CoInitialize/CoUninitialize
      - Excel instance created by DispatchEx
      - Dialog suppression / event suppression applied and restored
    """

    def __init__(self, visible: bool = False, display_alerts: bool = False):
        self.visible = visible
        self.display_alerts = display_alerts
        self.excel = None
        self._saved_state = {}

    def __enter__(self):
        try:
            pythoncom.CoInitialize()
        except Exception:
            # 既に初期化されている場合は無視
            pass

        self.excel = win32com.client.DispatchEx("Excel.Application")

        # Save state
        self._saved_state["Visible"] = getattr(self.excel, "Visible", False)
        self._saved_state["DisplayAlerts"] = getattr(
            self.excel, "DisplayAlerts", True)
        self._saved_state["EnableEvents"] = getattr(
            self.excel, "EnableEvents", True)
        self._saved_state["ScreenUpdating"] = getattr(
            self.excel, "ScreenUpdating", True)
        self._saved_state["Interactive"] = getattr(
            self.excel, "Interactive", True)
        self._saved_state["AskToUpdateLinks"] = getattr(
            self.excel, "AskToUpdateLinks", True)
        self._saved_state["Calculation"] = getattr(
            self.excel, "Calculation", XL_CALC_AUTOMATIC)

        # Apply suppression (best-effort)
        self.excel.Visible = self.visible
        self.excel.DisplayAlerts = self.display_alerts

        try:
            self.excel.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
        except Exception:
            pass

        for k, v in [
            ("EnableEvents", False),
            ("ScreenUpdating", False),
            ("Interactive", False),
            ("AskToUpdateLinks", False),
            ("Calculation", XL_CALC_MANUAL),
        ]:
            try:
                setattr(self.excel, k, v)
            except Exception:
                pass

        return self.excel

    def __exit__(self, exc_type, exc, tb):
        # Restore
        try:
            if self.excel is not None:
                for k, v in self._saved_state.items():
                    try:
                        setattr(self.excel, k, v)
                    except Exception:
                        pass
        finally:
            try:
                if self.excel is not None:
                    try:
                        self.excel.Quit()
                    except Exception:
                        pass
            finally:
                self.excel = None
                self._saved_state = {}
                gc.collect()
                pythoncom.CoUninitialize()


def open_workbook(excel, book_path: Path, logger: Logger):
    """
    Open with parameters that reduce prompts / links.
    Some parameters differ across Excel versions; keep conservative.
    """
    logger.write(f"Opening workbook: {book_path}")

    try:
        wb = excel.Workbooks.Open(
            str(book_path),
            UpdateLinks=0,
            ReadOnly=False,
            IgnoreReadOnlyRecommended=True,
            AddToMru=False,
        )
        logger.write("Workbook opened with full parameters.")
    except TypeError:
        logger.write(
            "[WARN] Workbooks.Open: fallback minimal arguments due to Excel version differences.")
        wb = excel.Workbooks.Open(str(book_path))

    # ワークブックが完全に開かれ、COMオブジェクトが初期化されるまで待機
    logger.write("Waiting for workbook to be fully initialized...")
    time.sleep(1.0)

    logger.write(f"Workbook ready: {wb.Name}")
    return wb


# -------------------------
# VBProject helpers
# -------------------------

def component_type_name(t: int) -> str:
    return {
        VBEXT_CT_STDMODULE: "StdModule",
        VBEXT_CT_CLASSMODULE: "ClassModule",
        VBEXT_CT_MSFORM: "UserForm",
        VBEXT_CT_DOCUMENT: "DocumentModule",
    }.get(t, f"Unknown({t})")


def get_vbproject_with_retry(
    wb,
    max_retries: int = DEFAULT_MAX_RETRIES,
    delay: float = DEFAULT_RETRY_DELAY,
    logger: Optional[Logger] = None,
):
    """VBAProjectへのアクセスをリトライ付きで取得"""
    if logger:
        logger.write(
            f"VBAProject access starting (max_retries={max_retries}, delay={delay}s)...")

    for attempt in range(max_retries):
        try:
            if logger:
                logger.write(
                    f"  Attempt {attempt + 1}/{max_retries}: Accessing wb.VBProject...")

            # VBAProjectへのアクセスを試みる
            vbp = wb.VBProject

            if logger:
                logger.write(
                    f"  Attempt {attempt + 1}/{max_retries}: Accessing VBProject.Name...")

            # アクセス可能か確認(プロパティにアクセスしてみる)
            name = vbp.Name

            if logger:
                logger.write(f"  VBAProject access successful: Name={name}")
            return vbp

        except pywintypes.com_error as e:
            error_code = e.args[0] if e.args else None
            error_msg = str(e)

            if logger:
                logger.write(
                    f"  Attempt {attempt + 1}/{max_retries} failed with com_error:")
                logger.write(f"    Error code: {error_code}")
                logger.write(f"    Error message: {error_msg}")

            if attempt < max_retries - 1:
                if logger:
                    logger.write(f"    Retrying in {delay}s...")
                time.sleep(delay)
            else:
                if logger:
                    logger.write(
                        f"[ERROR] VBAProject access failed after {max_retries} attempts.")
                raise RuntimeError(
                    f"VBAProjectへのアクセスに失敗しました。\n"
                    f"原因:\n"
                    f"  1. Excelの設定で「VBAプロジェクトオブジェクトモデルへのアクセスを信頼する」が無効\n"
                    f"     → ファイル → オプション → トラストセンター → トラストセンターの設定\n"
                    f"        → マクロの設定 → ☑VBAプロジェクトオブジェクトモデルへのアクセスを信頼する\n"
                    f"  2. ワークブックのVBAProjectが破損または保護されている\n"
                    f"  3. Excelプロセスの状態が不安定（他でExcelが開いている、メモリ不足など）\n"
                    f"  4. Windows/Officeのセキュリティポリシーによる制限\n"
                    f"\n"
                    f"詳細エラー: {type(e).__name__}: {error_msg}\n"
                    f"エラーコード: {error_code}"
                ) from e

        except Exception as e:
            if logger:
                logger.write(
                    f"  Attempt {attempt + 1}/{max_retries} failed with unexpected error: {type(e).__name__}: {e}")

            if attempt < max_retries - 1:
                if logger:
                    logger.write(f"    Retrying in {delay}s...")
                time.sleep(delay)
            else:
                raise


def get_component_map(vbproject, logger: Optional[Logger] = None) -> Dict[str, object]:
    """VBComponentsを取得してマップを作成（リトライ付き）"""
    max_retries = DEFAULT_MAX_RETRIES
    delay = DEFAULT_RETRY_DELAY

    if logger:
        logger.write(f"Getting VBComponents (max_retries={max_retries})...")

    for attempt in range(max_retries):
        try:
            if logger:
                logger.write(
                    f"  Attempt {attempt + 1}/{max_retries}: Accessing VBComponents...")

            vbcs = vbproject.VBComponents
            count = vbcs.Count

            if logger:
                logger.write(f"  VBComponents.Count = {count}")

            out: Dict[str, object] = {}
            for i in range(1, count + 1):
                comp = vbcs.Item(i)
                out[comp.Name] = comp
                if logger:
                    logger.write(
                        f"    Component {i}/{count}: {comp.Name} ({component_type_name(comp.Type)})")

            if logger:
                logger.write(
                    f"  Component map created successfully with {len(out)} components")
            return out

        except pywintypes.com_error as e:
            error_code = e.args[0] if e.args else None
            error_msg = str(e)

            if logger:
                logger.write(
                    f"  Attempt {attempt + 1}/{max_retries} failed with com_error:")
                logger.write(f"    Error code: {error_code}")
                logger.write(f"    Error message: {error_msg}")

            if attempt < max_retries - 1:
                if logger:
                    logger.write(f"    Retrying in {delay}s...")
                time.sleep(delay)
            else:
                if logger:
                    logger.write(
                        f"[ERROR] VBComponents access failed after {max_retries} attempts.")
                raise RuntimeError(
                    f"VBComponentsへのアクセスに失敗しました。\n"
                    f"VBAProjectは取得できましたが、コンポーネントリストへのアクセスで失敗しました。\n"
                    f"原因:\n"
                    f"  1. VBAProjectが破損している可能性\n"
                    f"  2. メモリ不足またはExcelプロセスの問題\n"
                    f"  3. 一時的なCOMオブジェクトの状態不安定\n"
                    f"\n"
                    f"詳細エラー: {type(e).__name__}: {error_msg}\n"
                    f"エラーコード: {error_code}"
                ) from e

        except Exception as e:
            if logger:
                logger.write(
                    f"  Attempt {attempt + 1}/{max_retries} failed with unexpected error: {type(e).__name__}: {e}")

            if attempt < max_retries - 1:
                if logger:
                    logger.write(f"    Retrying in {delay}s...")
                time.sleep(delay)
            else:
                raise


def overwrite_codemodule(vbproject, comp_name: str, new_code: str, dry_run: bool, logger: Logger) -> None:
    # コンポーネントを名前で再取得（ハンドル無効化対策）
    for attempt in range(COM_OP_MAX_RETRIES):
        try:
            comp = vbproject.VBComponents.Item(comp_name)
            cm = comp.CodeModule
            old_lines = cm.CountOfLines
            new_lines = len(new_code.splitlines())

            if dry_run:
                logger.write(
                    f"[DRYRUN] Overwrite CodeModule: {comp_name} ({old_lines} -> {new_lines} lines)")
                return

            if old_lines > 0:
                cm.DeleteLines(1, old_lines)
            cm.AddFromString(new_code)
            logger.write(
                f"Overwrote CodeModule: {comp_name} ({old_lines} -> {cm.CountOfLines} lines)")
            break
        except pywintypes.com_error as e:
            if attempt < COM_OP_MAX_RETRIES - 1:
                logger.write(
                    f"  Overwrite retry {attempt + 1}/{COM_OP_MAX_RETRIES}: {e}")
                time.sleep(COM_OP_RETRY_DELAY)
            else:
                raise

    # CodeModule操作の安定化を待つ
    time.sleep(COM_OP_SETTLE_DELAY)


def remove_component(vbproject, comp, dry_run: bool, logger: Logger) -> None:
    comp_name = comp.Name  # 名前を先に取得
    comp_type = comp.Type  # タイプも先に取得

    if dry_run:
        logger.write(
            f"[DRYRUN] Remove: {comp_name} ({component_type_name(comp_type)})")
        return

    # VBComponentsから再取得してRemoveを実行（ハンドル無効化対策）
    for attempt in range(COM_OP_MAX_RETRIES):
        try:
            # 名前で再取得
            fresh_comp = vbproject.VBComponents.Item(comp_name)
            vbproject.VBComponents.Remove(fresh_comp)
            logger.write(
                f"Removed: {comp_name} ({component_type_name(comp_type)})")
            break
        except pywintypes.com_error as e:
            if attempt < COM_OP_MAX_RETRIES - 1:
                logger.write(
                    f"  Remove retry {attempt + 1}/{COM_OP_MAX_RETRIES}: {e}")
                time.sleep(COM_OP_RETRY_DELAY)
            else:
                raise

    # VBAProject内部状態の安定化を待つ
    time.sleep(COM_OP_RETRY_DELAY)


def import_component(vbproject, src: SrcComponent, dry_run: bool, logger: Logger) -> Optional[str]:
    if dry_run:
        logger.write(f"[DRYRUN] Import: {src.name} <- {src.path}")
        return None

    vbproject.VBComponents.Import(str(src.path))
    logger.write(f"Imported: {src.name} <- {src.path.name}")

    # VBAProject内部状態の安定化を待つ
    time.sleep(COM_OP_RETRY_DELAY)

    # インポート後のコンポーネント取得をリトライ付きで実行
    for attempt in range(COM_OP_MAX_RETRIES):
        try:
            # 名前を確認できれば成功
            comp = vbproject.VBComponents.Item(src.name)
            _ = comp.Name  # アクセス確認
            return src.name  # 名前を返す（オブジェクト参照は返さない）
        except pywintypes.com_error as e:
            if attempt < COM_OP_MAX_RETRIES - 1:
                logger.write(
                    f"  Import verification retry {attempt + 1}/{COM_OP_MAX_RETRIES}: {e}")
                time.sleep(COM_OP_RETRY_DELAY)
            else:
                # 最終的に失敗してもインポート自体は成功している可能性が高い
                logger.write(
                    f"[WARN] Import verification failed for {src.name}, but import may have succeeded.")
                return src.name


# -------------------------
# Backup
# -------------------------

def backup_workbook(book_path: Path, backup_dir: Path, logger: Logger) -> Path:
    backup_dir.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    bak = backup_dir / f"{book_path.stem}.{ts}{book_path.suffix}.bak"
    shutil.copy2(book_path, bak)
    logger.write(f"Backup created: {bak}")
    return bak


# -------------------------
# Source collection (preflight validation)
# -------------------------

def _warn_if_filename_mismatch(vb_name: str, file_path: Path, logger: Logger) -> None:
    stem = file_path.stem
    if stem != vb_name:
        logger.write(
            f"[WARN] filename != VB_Name: {file_path.name} (stem={stem}) vs VB_Name={vb_name}")


def collect_src_components(src_root: Path, logger: Logger) -> Dict[str, SrcComponent]:
    """
    Preflight validation before touching Excel:
      - Strict VB_Name presence (exactly one)
      - .frm must have matching .frx
      - Duplicate VB_Name forbidden
      - (Warn) filename mismatch
    """
    mapping: Dict[str, SrcComponent] = {}

    rules = [
        ("module", src_root / "Module", {".bas"}),
        ("class", src_root / "Class", {".cls"}),
        ("form", src_root / "Form", {".frm"}),
        ("document", src_root / "Document", {".cls"}),
    ]

    for kind, folder, exts in rules:
        if not folder.exists():
            continue

        for p in sorted(folder.rglob("*")):
            if not p.is_file():
                continue
            if p.suffix.lower() not in exts:
                continue

            if kind == "form":
                frx = p.with_suffix(".frx")
                if not frx.exists():
                    raise RuntimeError(
                        f".frm に対応する .frx が見つかりません（同一フォルダ必須）: {frx}")

            text = read_text_robust(p)
            name = parse_vb_name_strict(text, p)
            _warn_if_filename_mismatch(name, p, logger)

            if name in mapping:
                raise RuntimeError(
                    f"同一 VB_Name が複数あります: {name} ({mapping[name].path} / {p})")

            mapping[name] = SrcComponent(name=name, path=p, kind=kind)

    return mapping


def iter_src_by_kind_sorted(src_map: Dict[str, SrcComponent], kind: str) -> List[Tuple[str, SrcComponent]]:
    # Deterministic ordering: by VB_Name
    items = [(name, src) for name, src in src_map.items() if src.kind == kind]
    items.sort(key=lambda x: x[0].lower())
    return items


# -------------------------
# PULL (Excel -> Folder)
# -------------------------

def export_document_module_to_cls(comp, out_path: Path) -> None:
    comp_name = comp.Name

    for attempt in range(COM_OP_MAX_RETRIES):
        try:
            cm = comp.CodeModule
            count = cm.CountOfLines
            body = cm.Lines(1, count) if count > 0 else ""
            body = normalize_crlf(body)
            text = f'Attribute VB_Name = "{comp_name}"\r\n' + body
            out_path.write_text(text, encoding="utf-8", newline="\n")
            return
        except pywintypes.com_error as e:
            if attempt < COM_OP_MAX_RETRIES - 1:
                time.sleep(COM_OP_SETTLE_DELAY)
            else:
                raise RuntimeError(
                    f"Failed to export document module {comp_name}: {e}"
                ) from e


def pull(book_path: Path, src_root: Path, clean: bool, logger: Logger) -> None:
    tmp_root = src_root.parent / (src_root.name + "._tmp_export")
    if tmp_root.exists():
        shutil.rmtree(tmp_root)
    ensure_dirs(tmp_root)

    logger.write(f"Pull start: {book_path} -> {src_root}")

    with ExcelSession(visible=False, display_alerts=False) as excel:
        wb = open_workbook(excel, book_path, logger)
        try:
            vbproject = get_vbproject_with_retry(wb, logger=logger)
            comp_map = get_component_map(vbproject, logger=logger)
            dirs = ensure_dirs(tmp_root)

            for name, comp in comp_map.items():
                t = comp.Type
                if t == VBEXT_CT_STDMODULE:
                    out = dirs["module"] / f"{name}.bas"
                    comp.Export(str(out))
                    logger.write(f"Exported StdModule: {name} -> {out}")
                elif t == VBEXT_CT_CLASSMODULE:
                    out = dirs["class"] / f"{name}.cls"
                    comp.Export(str(out))
                    logger.write(f"Exported ClassModule: {name} -> {out}")
                elif t == VBEXT_CT_MSFORM:
                    out = dirs["form"] / f"{name}.frm"
                    comp.Export(str(out))
                    logger.write(f"Exported UserForm: {name} -> {out}")
                elif t == VBEXT_CT_DOCUMENT:
                    out = dirs["document"] / f"{name}.cls"
                    export_document_module_to_cls(comp, out)
                    logger.write(f"Exported DocumentModule: {name} -> {out}")
                else:
                    logger.write(
                        f"[WARN] Skipped Unknown Component: {name} ({component_type_name(t)})")

        finally:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass

    # Swap-in policy:
    # - We always replace known subfolders (Module/Class/Form/Document) with the tmp export.
    # - --clean additionally deletes known subfolders first (same end result, but explicit).
    src_root.mkdir(parents=True, exist_ok=True)
    if clean and src_root.exists():
        safe_clean_export_dirs(src_root, logger)

    for sub in KNOWN_SUBDIRS:
        src_sub = src_root / sub
        tmp_sub = tmp_root / sub
        if tmp_sub.exists():
            if src_sub.exists():
                shutil.rmtree(src_sub)
            shutil.move(str(tmp_sub), str(src_sub))

    if tmp_root.exists():
        shutil.rmtree(tmp_root, ignore_errors=True)

    logger.write("Pull done.")


# -------------------------
# PUSH (Folder -> Excel)
# -------------------------

def push(
    book_path: Path,
    src_root: Path,
    backup_dir: Path,
    dry_run: bool,
    clear_missing_docs: bool,
    logger: Logger
) -> None:
    validate_src_root_layout(src_root)

    # Preflight: validate src completely BEFORE opening Excel
    src_map = collect_src_components(src_root, logger)

    logger.write(f"Push start: {src_root} -> {book_path} (dry_run={dry_run})")

    if not dry_run:
        backup_workbook(book_path, backup_dir, logger)

    with ExcelSession(visible=False, display_alerts=False) as excel:
        wb = open_workbook(excel, book_path, logger)
        try:
            # ReadOnly check
            try:
                if bool(getattr(wb, "ReadOnly", False)) and not dry_run:
                    raise RuntimeError(
                        "Workbook is opened as ReadOnly. "
                        "別プロセスで開かれている／権限不足／ファイル属性などが原因の可能性があります。"
                    )
                if bool(getattr(wb, "ReadOnly", False)) and dry_run:
                    logger.write(
                        "[WARN] Workbook is ReadOnly, but dry-run continues.")
            except Exception:
                pass

            vbproject = get_vbproject_with_retry(wb, logger=logger)
            comp_map = get_component_map(vbproject, logger=logger)

            # Remove missing components in deterministic kind order: Module -> Class -> Form
            logger.write("Phase 1: Removing components missing in src...")
            for t in (VBEXT_CT_STDMODULE, VBEXT_CT_CLASSMODULE, VBEXT_CT_MSFORM):
                for name, comp in list(comp_map.items()):
                    if comp.Type == t and name not in src_map:
                        logger.write(f"  Preparing to remove: {name}")
                        remove_component(vbproject, comp, dry_run, logger)
                        if not dry_run:
                            comp_map.pop(name, None)

            # Import/replace in fixed order: module -> class -> form
            logger.write(
                "Phase 2: Importing/replacing modules, classes, and forms...")
            for kind in ("module", "class", "form"):
                logger.write(f"  Processing kind: {kind}")
                for name, src in iter_src_by_kind_sorted(src_map, kind):
                    existing = comp_map.get(name)
                    if existing is not None:
                        if existing.Type == VBEXT_CT_DOCUMENT:
                            raise RuntimeError(
                                f"'{name}' はExcel側が DocumentModule ですが、src側は {src.kind} です。"
                                f"名前衝突の可能性があります。"
                            )
                        logger.write(f"    Replacing: {name}")
                        remove_component(vbproject, existing, dry_run, logger)
                        if not dry_run:
                            comp_map.pop(name, None)

                    logger.write(f"    Importing: {name}")
                    imported_name = import_component(
                        vbproject, src, dry_run, logger)
                    if not dry_run and imported_name:
                        # comp_mapは名前の存在確認用のみ使用（オブジェクト参照は保持しない）
                        comp_map[name] = imported_name

            # Document overwrite last (deterministic)
            logger.write("Phase 3: Overwriting document modules...")
            for name, src in iter_src_by_kind_sorted(src_map, "document"):
                logger.write(f"  Processing document: {name}")

                # comp_mapに存在するか確認
                if name not in comp_map:
                    raise RuntimeError(
                        f"Document モジュール '{name}' がブック側に存在しません。"
                        f"（ThisWorkbook/Sheet の VB_Name が一致しているか確認してください）"
                    )

                # コンポーネントタイプを確認（再取得して確認）
                try:
                    comp = vbproject.VBComponents.Item(name)
                    if comp.Type != VBEXT_CT_DOCUMENT:
                        raise RuntimeError(
                            f"src/Document に '{name}' があるのに、Excel側は {component_type_name(comp.Type)} です。"
                            f"名前衝突の可能性があります。"
                        )
                except Exception as e:
                    raise RuntimeError(
                        f"Document モジュール '{name}' の確認中にエラー: {e}"
                    ) from e

                new_code = code_without_attributes(read_text_robust(src.path))
                overwrite_codemodule(
                    vbproject, name, new_code, dry_run, logger)

            # Clear missing document modules (delete-equivalent)
            if clear_missing_docs:
                logger.write(
                    "Phase 4: Clearing document modules missing in src...")
                # VBComponentsを再取得して最新のコンポーネントリストを使用
                try:
                    vbcs = vbproject.VBComponents
                    for i in range(1, vbcs.Count + 1):
                        comp = vbcs.Item(i)
                        name = comp.Name
                        comp_type = comp.Type
                        if comp_type == VBEXT_CT_DOCUMENT and name not in src_map:
                            logger.write(f"  Clearing: {name}")
                            overwrite_codemodule(
                                vbproject, name, "\r\n", dry_run, logger)
                            logger.write(
                                f"Cleared DocumentModule (missing in src/Document): {name}")
                except Exception as e:
                    logger.write(
                        f"[WARN] Error during clear missing documents: {e}")
            else:
                logger.write(
                    "Skip clearing missing Document modules (--no-clear-missing-docs).")

            if dry_run:
                logger.write("[DRYRUN] Save skipped.")
            else:
                wb.Save()
                logger.write("Workbook saved.")

        finally:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass

    logger.write("Push done.")


# -------------------------
# DIAG (VBAProject access diagnostics)
# -------------------------

def diag(book_path: Path, logger: Logger) -> None:
    """VBAProjectへのアクセス診断。Excelを表示状態で開き、各ステップの成功/失敗を報告する。"""
    logger.write(f"Diag start: {book_path}")

    pythoncom.CoInitialize()
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = True
    excel.DisplayAlerts = True

    logger.write(f"Excel Version: {excel.Version}")

    wb = None
    try:
        wb = excel.Workbooks.Open(
            str(book_path), UpdateLinks=0, ReadOnly=False)
        logger.write(
            f"Opened: {wb.FullName}  ReadOnly={getattr(wb, 'ReadOnly', None)}")

        try:
            pv_count = excel.ProtectedViewWindows.Count
            logger.write(f"ProtectedViewWindows.Count = {pv_count}")
        except Exception as e:
            logger.write(f"[WARN] ProtectedViewWindows.Count read failed: {e}")

        logger.write("Accessing VBProject...")
        vbproj = wb.VBProject
        logger.write(f"VBProject OK: {vbproj.Name}")

        # コンポーネント一覧も表示
        vbcs = vbproj.VBComponents
        logger.write(f"VBComponents.Count = {vbcs.Count}")
        for i in range(1, vbcs.Count + 1):
            comp = vbcs.Item(i)
            logger.write(
                f"  [{i}] {comp.Name} ({component_type_name(comp.Type)})")

        logger.write("Diag done: All checks passed.")

    except Exception as e:
        logger.write(f"[ERROR] {type(e).__name__}: {e}")
        raise

    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        try:
            excel.Quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()


# -------------------------
# CLI
# -------------------------

def parse_args() -> argparse.Namespace:
    ap = argparse.ArgumentParser()
    sub = ap.add_subparsers(dest="cmd", required=True)

    ap_pull = sub.add_parser("pull", help="Export VBA from workbook to folder")
    ap_pull.add_argument("workbook", type=str,
                         help="Target workbook (.xlsm/.xlsb)")
    ap_pull.add_argument("src_root", type=str,
                         help="Source root folder (vba_src)")
    ap_pull.add_argument("--clean", action="store_true",
                         help="Clean known subfolders under src_root before replacing")
    ap_pull.add_argument("--log-file", type=str, default="",
                         help="Write logs to file (UTF-8)")

    ap_push = sub.add_parser(
        "push", help="Import VBA from folder to workbook (full sync)")
    ap_push.add_argument("workbook", type=str,
                         help="Target workbook (.xlsm/.xlsb)")
    ap_push.add_argument("src_root", type=str,
                         help="Source root folder (vba_src)")
    ap_push.add_argument("--backup-dir", type=str, default="vba_backup",
                         help="Backup folder (default: vba_backup)")
    ap_push.add_argument("--dry-run", action="store_true",
                         help="Preview changes without modifying the workbook")
    ap_push.add_argument("--no-clear-missing-docs", action="store_true",
                         help="Do NOT clear Document modules missing in src/Document")
    ap_push.add_argument("--log-file", type=str, default="",
                         help="Write logs to file (UTF-8)")

    ap_diag = sub.add_parser(
        "diag", help="Diagnose VBAProject access for a workbook")
    ap_diag.add_argument("workbook", type=str,
                         help="Target workbook (.xlsm/.xlsb)")
    ap_diag.add_argument("--log-file", type=str, default="",
                         help="Write logs to file (UTF-8)")

    return ap.parse_args()


def main() -> int:
    args = parse_args()

    book_path = Path(args.workbook).resolve()
    validate_workbook_path(book_path)

    log_file = None
    if getattr(args, "log_file", ""):
        log_file = Path(args.log_file).resolve()
    logger = Logger(log_file=log_file)

    try:
        if args.cmd == "diag":
            diag(book_path, logger)
            return 0

        src_root = Path(args.src_root).resolve()

        if args.cmd == "pull":
            pull(book_path, src_root, clean=bool(args.clean), logger=logger)
            return 0

        if args.cmd == "push":
            backup_dir = Path(args.backup_dir).resolve()
            clear_missing_docs = not bool(args.no_clear_missing_docs)
            push(
                book_path,
                src_root,
                backup_dir=backup_dir,
                dry_run=bool(args.dry_run),
                clear_missing_docs=clear_missing_docs,
                logger=logger
            )
            return 0

        raise RuntimeError("Unknown command")

    except Exception as e:
        logger.write(f"[ERROR] {type(e).__name__}: {e}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
