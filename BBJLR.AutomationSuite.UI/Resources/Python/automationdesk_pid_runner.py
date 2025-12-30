#!/usr/bin/env python3
"""
AutomationDesk PID runner with COM introspection + PDF/HTML verdict + run-wise PDF copy
+ UI control channel (progress + skip/abort).

NEW:
- Emits JSON "event lines" to stdout for the WPF UI to parse:
    @@EVENT@@ {"type": "...", ...}
- Reads commands from a control file (written by the UI):
    SKIP_PID <PID>
    ABORT_PID <PID>
    ABORT_ALL

CLI additions:
  --run-folder   Explicit run folder (if UI creates one)
  --control-file Explicit control command file path (UI writes here)
"""

import glob
import re
import json
import logging
import os
import shutil
import sys
import time
import traceback
import gc
from datetime import datetime
from typing import Any, Dict, Iterable, List, Optional, Set, Tuple

import pythoncom
from win32com.client import Dispatch, GetActiveObject
from openpyxl import load_workbook

try:
    from xhtml2pdf import pisa
except ImportError:
    pisa = None

try:
    import PyPDF2
except ImportError:
    PyPDF2 = None

import argparse

# ---------------------------------------------------------------------------
# CONFIGURATION – DEFAULTS (overridden by CLI)
# ---------------------------------------------------------------------------

EXCEL_PATH = r"C:\AutomationTest\GPilot3.0_HIL_Automation_Test_List_01.xlsx"
SHEET_NAME: Optional[str] = None  # None -> active sheet

AUTOMATIONDESK_PROJECT = r"H:\Users\Jiyad\AutomationDesk\03Dec25\AD_ConductiveCharging_JLR.adpx"
REPORTS_DIRECTORY = r"H:\Users\Jiyad\AutomationDesk\03Dec25\AD_ConductiveCharging_JLR@adpx\reports"
RUN_OUTPUT_ROOT = r"C:\AutomationTest\reports"
LOGS_ROOT = r"D:\Automation\INCA\INCA_logs"

PID_TO_SEQUENCE_MAP: Dict[str, str] = {
    # "PID-31137_PETM-90316": "PID-31137_PETM-90316",
}

MAX_RUN_TIME = 1800  # seconds per sequence
POLL_INTERVAL = 5

MAX_DEPTH = 10
MAX_CHILDREN_PER_COLLECTION = 100
LOG_FILE = "automation_pid_runner_pdfcopy.log"
KEEP_APP_ALIVE = True

CHILD_ATTRS = ("SubBlocks", "Items", "Children", "TestSequences", "Sequences", "SequenceItems")

ALLOWED_EMPTY_VALUES = {"", None, "-", "N/A", "NA", "Pending"}
MAX_NAME_PREVIEW = 50

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)

_COLUMN_CACHE: Optional[Dict[str, int]] = None

# ---------------------------------------------------------------------------
# UI event + control channel helpers
# ---------------------------------------------------------------------------

EVENT_PREFIX = "@@EVENT@@ "

def emit(evt: Dict[str, Any]) -> None:
    """Emit a single JSON event line for the WPF UI to parse."""
    try:
        sys.stdout.write(EVENT_PREFIX + json.dumps(evt, ensure_ascii=False) + "\n")
        sys.stdout.flush()
    except Exception:
        pass

def ensure_control_file(path: str) -> str:
    os.makedirs(os.path.dirname(path), exist_ok=True)
    if not os.path.exists(path):
        with open(path, "w", encoding="utf-8") as f:
            f.write("")
    return path

def drain_commands(control_file: str) -> List[str]:
    """Read and clear commands. Best-effort is fine."""
    if not control_file:
        return []
    try:
        if not os.path.exists(control_file):
            return []
        with open(control_file, "r", encoding="utf-8") as f:
            lines = [ln.strip() for ln in f.readlines() if ln.strip()]
        # clear after read
        with open(control_file, "w", encoding="utf-8") as f:
            f.write("")
        return lines
    except Exception:
        return []

def has_cmd(cmds: List[str], target: str) -> bool:
    t = (target or "").strip().upper()
    return any((c or "").strip().upper() == t for c in cmds)

def has_cmd_prefix(cmds: List[str], prefix: str) -> bool:
    p = (prefix or "").strip().upper()
    for c in cmds:
        cu = (c or "").strip().upper()
        if cu.startswith(p):
            return True
    return False

# ---------------------------------------------------------------------------
# Argument helpers
# ---------------------------------------------------------------------------

def parse_args():
    """
    Overrides passed by WPF:
      --excel       -> EXCEL_PATH
      --ad-project  -> AUTOMATIONDESK_PROJECT
      --ad-reports  -> REPORTS_DIRECTORY
      --run-root    -> RUN_OUTPUT_ROOT
      --logs-root   -> LOGS_ROOT

    NEW:
      --run-folder   -> explicit run output folder (already computed by UI if desired)
      --control-file -> command file path (UI writes skip/abort commands here)
    """
    parser = argparse.ArgumentParser(description="AutomationDesk PID runner")

    parser.add_argument("--excel", dest="excel_path", help="Path to Excel test list (.xlsx)")
    parser.add_argument("--sheet", dest="sheet_name", help="Optional sheet name")
    parser.add_argument("--ad-project", dest="ad_project", help="AutomationDesk project (.adpx)")
    parser.add_argument("--ad-reports", dest="ad_reports", help="AutomationDesk reports directory")
    parser.add_argument("--run-root", dest="run_root", help="Run output root (where RUN_xx_ddMMyyyy is created)")
    parser.add_argument("--logs-root", dest="logs_root", help="Root folder containing INCA/Wireshark logs")

    parser.add_argument("--run-folder", dest="run_folder", help="Explicit run folder to use (skip auto RUN_XX)")
    parser.add_argument("--control-file", dest="control_file", help="Control file for UI commands")

    return parser.parse_args()

# ---------------------------------------------------------------------------
# Excel helpers
# ---------------------------------------------------------------------------

def _get_sheet(workbook):
    if SHEET_NAME:
        if SHEET_NAME not in workbook.sheetnames:
            raise ValueError(f"Worksheet '{SHEET_NAME}' not found in workbook")
        return workbook[SHEET_NAME]
    return workbook.active

def _get_column_indices(sheet) -> Dict[str, int]:
    headers: Dict[str, int] = {}
    for col_idx in range(1, sheet.max_column + 1):
        raw_value = sheet.cell(row=1, column=col_idx).value
        if raw_value is None:
            continue
        headers[str(raw_value).strip()] = col_idx
    required = ["PID", "Verdict", "ReportPath"]
    missing = [name for name in required if name not in headers]
    if missing:
        raise ValueError(f"Missing required columns: {', '.join(missing)}")
    return {k: headers[k] for k in required}

def read_pids_from_excel(excel_path: str) -> List[Dict]:
    """Return list of {'pid': str, 'row_index': int} entries."""
    workbook = load_workbook(excel_path, keep_vba=True, data_only=True)
    sheet = _get_sheet(workbook)
    col_indices = _get_column_indices(sheet)

    global _COLUMN_CACHE
    _COLUMN_CACHE = col_indices

    entries: List[Dict] = []
    for row_idx in range(2, sheet.max_row + 1):
        pid_cell = sheet.cell(row=row_idx, column=col_indices["PID"]).value
        if pid_cell is None or str(pid_cell).strip() == "":
            continue
        pid_value = str(pid_cell).strip()
        verdict_cell = sheet.cell(row=row_idx, column=col_indices["Verdict"]).value
        report_cell = sheet.cell(row=row_idx, column=col_indices["ReportPath"]).value
        if verdict_cell not in ALLOWED_EMPTY_VALUES or report_cell not in ALLOWED_EMPTY_VALUES:
            logging.warning("Row %s already has data; it will be overwritten", row_idx)
        entries.append({"pid": pid_value, "row_index": row_idx})

    workbook.close()
    logging.info("Discovered %d PID(s) to run", len(entries))
    return entries

class ExcelSession:
    """Keeps workbook open for faster writes and retries on save conflicts."""

    def __init__(self, excel_path: str, max_save_retries: int = 3, save_retry_delay: float = 2.0):
        self.excel_path = excel_path
        self.max_save_retries = max_save_retries
        self.save_retry_delay = save_retry_delay
        self.workbook = load_workbook(excel_path, keep_vba=True)
        self.sheet = _get_sheet(self.workbook)
        global _COLUMN_CACHE
        if not _COLUMN_CACHE:
            _COLUMN_CACHE = _get_column_indices(self.sheet)

    def write_result(self, row_index: int, verdict: str, report_path: str) -> None:
        logging.info(
            "Writing Excel row=%d Verdict=%s ReportPath=%s",
            row_index,
            verdict,
            report_path or "<empty>",
        )
        self.sheet.cell(row=row_index, column=_COLUMN_CACHE["Verdict"], value=verdict)
        self.sheet.cell(row=row_index, column=_COLUMN_CACHE["ReportPath"], value=report_path)
        self._save_with_retry()

    def _save_with_retry(self) -> None:
        for attempt in range(1, self.max_save_retries + 1):
            try:
                self.workbook.save(self.excel_path)
                logging.info("Workbook saved to %s", self.excel_path)
                return
            except PermissionError as exc:
                logging.warning(
                    "Workbook save attempt %s/%s failed (possibly locked): %s",
                    attempt,
                    self.max_save_retries,
                    exc,
                )
                time.sleep(self.save_retry_delay)
        self.workbook.save(self.excel_path)
        logging.info("Workbook saved to %s after final retry", self.excel_path)

    def close(self) -> None:
        try:
            self.workbook.close()
        except Exception as exc:
            logging.warning("Failed to close workbook: %s", exc)

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc, tb):
        self.close()

# ---------------------------------------------------------------------------
# Generic COM helpers
# ---------------------------------------------------------------------------

def is_collection(obj: Any) -> bool:
    try:
        iter(obj)
        return True
    except TypeError:
        pass
    except Exception as exc:
        logging.debug("is_collection: iteration failed: %s", exc)
    try:
        return hasattr(obj, "Count") and hasattr(obj, "Item")
    except Exception as exc:
        logging.debug("is_collection: Count/Item check failed: %s", exc)
        return False

def iter_collection(collection: Any) -> Iterable[Any]:
    yielded = 0
    try:
        for item in collection:
            yield item
            yielded += 1
            if yielded >= MAX_CHILDREN_PER_COLLECTION:
                return
        return
    except TypeError:
        pass
    except Exception as exc:
        logging.debug("iter_collection: iteration failed: %s", exc)
        return

    try:
        count = getattr(collection, "Count", None)
        if count is None:
            return
        for idx in range(min(count, MAX_CHILDREN_PER_COLLECTION)):
            try:
                yield collection.Item(idx)
            except Exception as exc:
                logging.debug("iter_collection: Item(%s) failed: %s", idx, exc)
                return
    except Exception as exc:
        logging.debug("iter_collection: Count/Item fallback failed: %s", exc)
        return

def get_name(obj: Any) -> Optional[str]:
    for attr in ("Name", "DisplayName"):
        try:
            val = getattr(obj, attr)
            if val:
                return str(val)
        except Exception:
            continue
    return None

def walk(obj: Any, path: List[str], depth: int, seen_ids: Set[int]) -> Dict[str, Any]:
    name = get_name(obj)
    name_path = ".".join([p for p in path if p] + ([name] if name else []))

    node: Dict[str, Any] = {
        "__type__": str(type(obj)),
        "__path__": "/".join(path),
        "__name__": name,
        "name_path": name_path,
    }

    if depth >= MAX_DEPTH:
        node["__depth_truncated__"] = True
        return node

    obj_id = id(obj)
    if obj_id in seen_ids:
        node["__cycle__"] = True
        return node
    seen_ids.add(obj_id)

    children_dict: Dict[str, Any] = {}

    for attr in CHILD_ATTRS:
        try:
            value = getattr(obj, attr, None)
        except Exception as exc:
            logging.debug("walk: getattr(%s) failed at %s: %s", attr, path, exc)
            continue
        if value is None:
            continue
        if not is_collection(value):
            continue

        child_index = 0
        for item in iter_collection(value):
            child_name = get_name(item) or f"{attr}_item_{child_index}"
            child_key = f"{attr}:{child_name}"
            child_node = walk(item, path + [attr, child_name], depth + 1, seen_ids)
            children_dict[child_key] = child_node
            child_index += 1

    if children_dict:
        node["children"] = children_dict

    return node

def find_object_by_name(root_obj: Any, target_name: str, max_depth: int = MAX_DEPTH,
                        seen_ids: Optional[Set[int]] = None) -> Optional[Any]:
    if seen_ids is None:
        seen_ids = set()

    def _search(obj: Any, depth: int) -> Optional[Any]:
        if depth > max_depth:
            return None
        obj_id = id(obj)
        if obj_id in seen_ids:
            return None
        seen_ids.add(obj_id)

        name = get_name(obj)
        if name == target_name:
            return obj

        for attr in CHILD_ATTRS:
            try:
                value = getattr(obj, attr, None)
            except Exception:
                continue
            if value is None or not is_collection(value):
                continue
            for item in iter_collection(value):
                found = _search(item, depth + 1)
                if found is not None:
                    return found
        return None

    return _search(root_obj, 0)

def find_object_by_full_name(root_obj: Any, target_full_name: str, max_depth: int = MAX_DEPTH,
                             seen_ids: Optional[Set[int]] = None) -> Optional[Any]:
    if seen_ids is None:
        seen_ids = set()

    def _search(obj: Any, depth: int, path_parts: List[str]) -> Optional[Any]:
        if depth > max_depth:
            return None
        obj_id = id(obj)
        if obj_id in seen_ids:
            return None
        seen_ids.add(obj_id)

        name = get_name(obj)
        current_parts = path_parts + ([name] if name else [])
        if name and ".".join(current_parts) == target_full_name:
            return obj

        for attr in CHILD_ATTRS:
            try:
                value = getattr(obj, attr, None)
            except Exception:
                continue
            if value is None or not is_collection(value):
                continue
            for item in iter_collection(value):
                found = _search(item, depth + 1, current_parts)
                if found is not None:
                    return found
        return None

    return _search(root_obj, 0, [])

# ---------------------------------------------------------------------------
# PID parsing helpers
# ---------------------------------------------------------------------------

def parse_pid_name(pid: str) -> Tuple[Optional[str], str]:
    pid = (pid or "").strip()
    if "_" not in pid:
        return None, pid
    container_hint, leaf = pid.rsplit("_", 1)
    return container_hint, leaf

# ---------------------------------------------------------------------------
# AutomationDesk runner
# ---------------------------------------------------------------------------

class AutomationDeskRunner:
    def __init__(self, project_path: str, reports_dir: str, run_output_folder: str, logs_root: Optional[str] = None):
        self.project_path = os.path.abspath(project_path)
        self.reports_dir = reports_dir
        self.run_output_folder = run_output_folder
        self.logs_root = logs_root
        self.app = None
        self.project = None
        self._all_full_names: Set[str] = set()
        self._short_to_full: Dict[str, List[str]] = {}
        self._full_name_to_object: Dict[str, Any] = {}
        self._report_dir_missing_logged = False
        self._index_built = False
        self._tree_built = False

    def ensure_app(self):
        if self.app is not None:
            return self.app

        try:
            pythoncom.CoInitialize()
        except Exception:
            pass

        try:
            self.app = GetActiveObject("AutomationDesk.TAM")
            logging.info("Attached to existing AutomationDesk instance")
        except Exception:
            logging.info("No existing AutomationDesk instance – starting a new one")
            self.app = Dispatch("AutomationDesk.TAM")

        try:
            self.app.Visible = True
        except Exception:
            logging.debug("AutomationDesk visibility property not available")

        return self.app

    def ensure_project(self):
        if self.project is not None:
            return self.project

        app = self.ensure_app()
        projects = getattr(app, "Projects", None)
        if projects is None:
            raise RuntimeError("AutomationDesk Projects collection not available")

        target_norm = os.path.normcase(self.project_path)
        reused = False

        try:
            count = getattr(projects, "Count", 0)
        except Exception:
            count = 0

        for base in (0, 1):
            if reused:
                break
            for idx in range(base, base + count):
                try:
                    p = projects.Item(idx)
                except Exception:
                    continue
                try:
                    full_name = getattr(p, "FullName", None) or getattr(p, "FileName", None)
                except Exception:
                    full_name = None
                if not full_name:
                    continue
                proj_norm = os.path.normcase(os.path.abspath(str(full_name)))
                if proj_norm == target_norm:
                    self.project = p
                    reused = True
                    logging.info("Reusing already-open project: %s", full_name)
                    break

        if not reused:
            project = None
            for method_name in ("Open", "OpenProject", "OpenFromFile"):
                if hasattr(projects, method_name):
                    try:
                        logging.info("Opening project via Projects.%s('%s')", method_name, self.project_path)
                        project = getattr(projects, method_name)(self.project_path)
                        break
                    except Exception as exc:
                        logging.debug("Projects.%s failed: %s", method_name, exc)
            if project is None:
                raise RuntimeError(f"Unable to open project {self.project_path}")
            self.project = project
            logging.info("Project opened: %s", self.project_path)

        if not self._index_built:
            logging.info("Building PID index for project %s", self.project_path)
            self._build_sequence_index()
            self._index_built = True
        if not self._tree_built:
            logging.info("Building project tree (depth=%s) for %s", MAX_DEPTH, self.project_path)
            try:
                self.build_project_tree()
                self._tree_built = True
            except Exception as exc:
                logging.warning("Failed to build project tree: %s", exc)

        return self.project

    def _build_sequence_index(self):
        def walk_for_names(obj: Any, path_segments: List[str], depth: int, seen_ids: Set[int]):
            if depth > MAX_DEPTH:
                return
            obj_id = id(obj)
            if obj_id in seen_ids:
                return
            seen_ids.add(obj_id)

            name = get_name(obj)
            current_path = path_segments + ([name] if name else [])
            if name:
                full_name = ".".join(current_path)
                self._all_full_names.add(full_name)
                self._short_to_full.setdefault(name, []).append(full_name)
                if full_name not in self._full_name_to_object:
                    self._full_name_to_object[full_name] = obj

            for child_attr in CHILD_ATTRS:
                children = getattr(obj, child_attr, None)
                if children is None or not is_collection(children):
                    continue
                for child in iter_collection(children):
                    child_name = get_name(child)
                    child_path = current_path + ([child_name] if child_name else [])
                    walk_for_names(child, child_path, depth + 1, seen_ids)

        self._all_full_names.clear()
        self._short_to_full.clear()
        self._full_name_to_object.clear()

        walk_for_names(self.project, [], 0, seen_ids=set())
        logging.info("Discovered %d sequence/folder names", len(self._all_full_names))

        base, _ = os.path.splitext(self.project_path)
        index_path = base + "_tree_pid_index.json"
        dump_obj = {
            "all_full_names": sorted(self._all_full_names),
            "short_to_full": {k: sorted(v) for k, v in self._short_to_full.items()},
        }
        with open(index_path, "w", encoding="utf-8") as f:
            json.dump(dump_obj, f, indent=2)
        logging.info("PID index written to %s (entries=%d)", index_path, len(self._all_full_names))

    def build_project_tree(self) -> Dict[str, Any]:
        if self.project is None:
            raise RuntimeError("Project not loaded")
        tree = walk(self.project, ["Project"], 0, seen_ids=set())
        base, _ = os.path.splitext(self.project_path)
        tree_path = base + "_tree.json"
        with open(tree_path, "w", encoding="utf-8") as f:
            json.dump(tree, f, indent=2, default=str)
        logging.info("Project tree written to %s", tree_path)
        return tree

    def resolve_sequence_full_name(self, logical_name: str) -> str:
        if not self._short_to_full:
            self._build_sequence_index()

        candidates = self._short_to_full.get(logical_name, [])
        if len(candidates) == 1:
            full_name = candidates[0]
            logging.info("Mapped logical name %s -> %s", logical_name, full_name)
            return full_name
        elif len(candidates) > 1:
            chosen = sorted(candidates)[0]
            logging.warning("Multiple matches for %s, picking %s from %s", logical_name, chosen, candidates)
            return chosen

        container_hint, leaf_name = parse_pid_name(logical_name)

        if container_hint:
            exact = [n for n in self._all_full_names if n.split(".")[-1] == logical_name or n.endswith("." + logical_name)]
            if exact:
                chosen = sorted(exact)[0]
                logging.info("Mapped logical name %s via exact-full-name -> %s", logical_name, chosen)
                return chosen

        if container_hint:
            by_container_leaf = [
                n for n in self._all_full_names
                if container_hint in n.split(".") and (n.split(".")[-1] == leaf_name or n.endswith("." + leaf_name))
            ]
            if by_container_leaf:
                chosen = sorted(by_container_leaf)[0]
                logging.info("Mapped logical name %s via container='%s' + leaf='%s' -> %s", logical_name, container_hint, leaf_name, chosen)
                return chosen

        base = leaf_name if container_hint else logical_name
        leaf_candidates = self._short_to_full.get(base, [])
        if len(leaf_candidates) == 1:
            chosen = leaf_candidates[0]
            logging.info("Mapped leaf name %s -> %s", base, chosen)
            return chosen
        elif len(leaf_candidates) > 1:
            chosen = sorted(leaf_candidates)[0]
            logging.warning("Multiple matches for leaf %s, picking %s from %s", base, chosen, leaf_candidates)
            return chosen

        endswith_matches = [n for n in self._all_full_names if n.split(".")[-1] == base or n.endswith("." + base)]
        if endswith_matches:
            chosen = sorted(endswith_matches)[0]
            logging.info("Mapped name %s via endswith -> %s", base, chosen)
            return chosen

        logging.error("Sequence for logical name '%s' not found; sample=%s", logical_name, list(sorted(self._all_full_names))[:MAX_NAME_PREVIEW])
        raise RuntimeError(f"Sequence for logical name '{logical_name}' not found")

    # ----- Reports / PDF / verdict -----

    def _find_report_artifact(self, pid: str) -> Tuple[str, str]:
        if not os.path.isdir(self.reports_dir):
            if not self._report_dir_missing_logged:
                logging.error("Reports directory %s not found", self.reports_dir)
                self._report_dir_missing_logged = True
            return "", ""

        pattern_pdf = os.path.join(self.reports_dir, "**", "Report.pdf")
        pdf_candidates = glob.glob(pattern_pdf, recursive=True)

        pattern_html = os.path.join(self.reports_dir, "**", "Report.html")
        html_candidates = glob.glob(pattern_html, recursive=True)

        if pdf_candidates:
            pdf_candidates.sort(key=os.path.getmtime, reverse=True)
            chosen = pdf_candidates[0]
            logging.info("Selected PDF report for PID %s: %s", pid, chosen)
            return chosen, "pdf"

        if html_candidates:
            html_candidates.sort(key=os.path.getmtime, reverse=True)
            chosen = html_candidates[0]
            logging.info("Selected HTML report for PID %s: %s", pid, chosen)
            return chosen, "html"

        logging.warning("No Report.pdf or Report.html found for PID %s under %s", pid, self.reports_dir)
        return "", ""

    def _copy_pdf_report(self, src_pdf: str, pid: str) -> str:
        if not src_pdf or not os.path.isfile(src_pdf):
            return ""

        parent_dir = os.path.basename(os.path.dirname(src_pdf))
        safe_stamp = parent_dir.replace(":", "-")

        out_dir = os.path.join(self.run_output_folder, pid)
        os.makedirs(out_dir, exist_ok=True)

        out_name = f"Report_{safe_stamp}.pdf"
        dest_pdf = os.path.join(out_dir, out_name)

        shutil.copy2(src_pdf, dest_pdf)
        logging.info("Copied existing PDF for PID %s: %s -> %s", pid, src_pdf, dest_pdf)

        self._copy_logs_for_pid(pid, out_dir)
        return dest_pdf

    def _copy_logs_for_pid(self, pid: str, out_dir: str) -> None:
        if not self.logs_root:
            return
        try:
            os.makedirs(out_dir, exist_ok=True)
        except Exception as exc:
            logging.warning("Failed to ensure PID log folder %s: %s", out_dir, exc)
            return

        for ext in (".mf4", ".pcap"):
            src = os.path.join(self.logs_root, pid + ext)
            if not os.path.isfile(src):
                logging.info("No %s log found for PID %s at %s", ext, pid, src)
                continue
            dest = os.path.join(out_dir, os.path.basename(src))
            try:
                shutil.copy2(src, dest)
                logging.info("Copied %s for PID %s: %s -> %s", ext, pid, src, dest)
            except Exception as exc:
                logging.warning("Failed to copy %s for PID %s: %s", ext, pid, exc)

    def _convert_html_to_pdf(self, html_path: str, pid: str) -> str:
        if not html_path:
            return ""
        if not os.path.isfile(html_path):
            logging.error("HTML report not found on disk: %s", html_path)
            return html_path
        if pisa is None:
            logging.error("xhtml2pdf (pisa) is not installed; returning HTML path instead")
            return html_path

        parent_dir = os.path.basename(os.path.dirname(html_path))
        safe_stamp = parent_dir.replace(":", "-")

        out_dir = os.path.join(self.run_output_folder, pid)
        os.makedirs(out_dir, exist_ok=True)

        pdf_name = f"Report_{safe_stamp}.pdf"
        pdf_path = os.path.join(out_dir, pdf_name)

        logging.info("Converting HTML to PDF via xhtml2pdf: %s -> %s", html_path, pdf_path)

        try:
            with open(html_path, "rb") as f:
                raw = f.read()
        except Exception as exc:
            logging.error("Failed to read HTML report %s (raw): %s. Using HTML path instead.", html_path, exc)
            return html_path

        encoding = "utf-8"
        if raw.startswith(b"\xff\xfe") or raw.startswith(b"\xfe\xff"):
            encoding = "utf-16"
        elif raw.startswith(b"\xef\xbb\xbf"):
            encoding = "utf-8-sig"

        try:
            html_data = raw.decode(encoding, errors="replace")
            logging.info("Decoded HTML %s using encoding=%s", html_path, encoding)
        except Exception as exc:
            logging.error("Failed to decode HTML %s with encoding=%s: %s. Falling back to latin-1.", html_path, encoding, exc)
            try:
                html_data = raw.decode("latin-1", errors="replace")
            except Exception as exc2:
                logging.error("latin-1 decode also failed for %s: %s. Using HTML path instead.", html_path, exc2)
                return html_path

        try:
            with open(pdf_path, "wb") as pdf_file:
                result = pisa.CreatePDF(html_data, dest=pdf_file)
        except Exception as exc:
            logging.error("xhtml2pdf raised exception for %s: %s. Using HTML path instead.", html_path, exc)
            return html_path

        if result.err:
            logging.error("xhtml2pdf reported errors for %s. Using HTML path instead.", html_path)
            return html_path

        if not os.path.isfile(pdf_path):
            logging.error("Expected PDF not found after conversion: %s. Using HTML path instead.", pdf_path)
            return html_path

        logging.info("PDF report generated for PID %s: %s", pid, pdf_path)
        return pdf_path

    @staticmethod
    def _is_run_finished(run) -> bool:
        for attr in ("IsFinished", "Finished", "Complete"):
            try:
                val = getattr(run, attr, None)
            except Exception:
                continue
            if isinstance(val, bool):
                return val
        try:
            state = getattr(run, "State", None)
        except Exception:
            state = None
        if isinstance(state, str):
            return state.lower() in {"finished", "complete", "completed", "stopped"}
        if isinstance(state, int):
            return state in {3, 4, 5}
        return False

    @staticmethod
    def _interpret_verdict_raw(val) -> str:
        if val is None:
            return ""
        if isinstance(val, (int, float)) and not isinstance(val, bool):
            code = int(val)
            mapping = {0: "Error", 1: "Pass", 2: "Error", 3: "Fail", 4: "Error"}
            return mapping.get(code, "")
        s = str(val).strip()
        if not s:
            return ""
        su = s.upper()
        if su in {"PASS", "PASSED"}:
            return "Pass"
        if su in {"FAIL", "FAILED"}:
            return "Fail"
        if su in {"ERROR", "ERR"}:
            return "Error"
        if "PASS" in su:
            return "Pass"
        if "FAIL" in su:
            return "Fail"
        if "ERROR" in su:
            return "Error"
        return ""

    @staticmethod
    def _extract_verdict(source_obj) -> str:
        if source_obj is None:
            return ""

        def interpret_raw(val) -> str:
            return AutomationDeskRunner._interpret_verdict_raw(val)

        for attr in ("Verdict", "Result", "Outcome", "ResultLevel"):
            try:
                val = getattr(source_obj, attr, None)
            except Exception:
                continue
            v = interpret_raw(val)
            if v:
                return v

            try:
                nested = getattr(val, "Verdict", None)
            except Exception:
                nested = None
            if nested is not None:
                v2 = interpret_raw(nested)
                if v2:
                    return v2
            for sub_attr in ("Value", "Result", "ResultLevel", "LocalVerdict", "GlobalVerdict"):
                try:
                    sub_val = getattr(val, sub_attr, None)
                except Exception:
                    continue
                v3 = interpret_raw(sub_val)
                if v3:
                    return v3

        for container_attr in ("ResultState", "ResultState1", "RunResult", "Execution"):
            try:
                nested = getattr(source_obj, container_attr, None)
            except Exception:
                continue
            if nested is None:
                continue
            v = AutomationDeskRunner._extract_verdict(nested)
            if v:
                return v

        return ""

    def _extract_verdict_from_html_file(self, html_path: str) -> str:
        if not html_path or not os.path.isfile(html_path):
            return ""
        try:
            with open(html_path, "rb") as f:
                raw = f.read()
        except Exception as exc:
            logging.warning("Could not read HTML report for verdict detection %s: %s", html_path, exc)
            return ""

        encoding = "utf-8"
        if raw.startswith(b"\xff\xfe") or raw.startswith(b"\xfe\xff"):
            encoding = "utf-16"
        elif raw.startswith(b"\xef\xbb\xbf"):
            encoding = "utf-8-sig"

        try:
            html_data = raw.decode(encoding, errors="replace")
        except Exception:
            try:
                html_data = raw.decode("latin-1", errors="replace")
            except Exception as exc:
                logging.warning("Failed to decode HTML for verdict detection %s: %s", html_path, exc)
                return ""

        text_l = html_data.lower()
        patterns = [
            r"overall\s+verdict[^a-z0-9]+(pass|passed|fail|failed|error)",
            r"test\s+result[^a-z0-9]+(pass|passed|fail|failed|error)",
            r"overall\s+result[^a-z0-9]+(pass|passed|fail|failed|error)",
        ]
        for pat in patterns:
            m = re.search(pat, text_l, re.IGNORECASE)
            if m:
                word = m.group(1).strip().upper()
                if "PASS" in word:
                    return "Pass"
                if "FAIL" in word:
                    return "Fail"
                if "ERROR" in word:
                    return "Error"

        fail_count = text_l.count("fail")
        error_count = text_l.count("error")
        pass_count = text_l.count("pass")

        if fail_count > 0 or error_count > 0:
            return "Fail" if fail_count >= error_count else "Error"
        if pass_count > 0:
            return "Pass"
        return ""

    def _extract_verdict_from_pdf_file(self, pdf_path: str) -> str:
        if PyPDF2 is None:
            return ""
        if not pdf_path or not os.path.isfile(pdf_path):
            return ""

        try:
            with open(pdf_path, "rb") as f:
                reader = PyPDF2.PdfReader(f)
                text = ""
                for page in reader.pages:
                    try:
                        text += page.extract_text() or ""
                    except Exception:
                        continue
        except Exception as exc:
            logging.warning("Failed to read PDF for verdict detection %s: %s", pdf_path, exc)
            return ""

        text_l = text.lower()
        patterns = [
            r"overall\s+verdict[^a-z0-9]+(pass|passed|fail|failed|error)",
            r"test\s+result[^a-z0-9]+(pass|passed|fail|failed|error)",
            r"overall\s+result[^a-z0-9]+(pass|passed|fail|failed|error)",
        ]
        for pat in patterns:
            m = re.search(pat, text_l, re.IGNORECASE)
            if m:
                word = m.group(1).strip().upper()
                if "PASS" in word:
                    return "Pass"
                if "FAIL" in word:
                    return "Fail"
                if "ERROR" in word:
                    return "Error"

        fail_count = text_l.count("fail")
        error_count = text_l.count("error")
        pass_count = text_l.count("pass")

        if fail_count > 0 or error_count > 0:
            return "Fail" if fail_count >= error_count else "Error"
        if pass_count > 0:
            return "Pass"
        return ""

    # ----- Run a single PID -----
    def run_sequence_for_pid(self, pid: str, timeout: int, control_file: str = "") -> Tuple[str, str]:
        project = self.ensure_project()
        logical_name = PID_TO_SEQUENCE_MAP.get(pid, pid)

        emit({"type": "pid_progress", "pid": pid, "pct": 10, "phase": "resolving"})

        full_name = self.resolve_sequence_full_name(logical_name)
        logging.info("Using sequence full name for PID %s (logical=%s): %s", pid, logical_name, full_name)

        emit({"type": "pid_progress", "pid": pid, "pct": 15, "phase": "resolved"})

        sequence = self._full_name_to_object.get(full_name)
        if sequence is None:
            sequence = find_object_by_full_name(project, full_name, max_depth=MAX_DEPTH, seen_ids=set())
        if sequence is None:
            leaf = full_name.split(".")[-1]
            sequence = find_object_by_name(project, leaf, max_depth=MAX_DEPTH, seen_ids=set())

        if sequence is None:
            logging.error("Sequence '%s' not found for PID %s in project %s", full_name, pid, self.project_path)
            return "Error", ""

        # Last chance abort BEFORE execution
        cmds = drain_commands(control_file)
        if has_cmd(cmds, "ABORT_ALL") or has_cmd(cmds, f"ABORT_PID {pid}"):
            emit({"type": "pid_aborted", "pid": pid, "reason": "Abort requested before start"})
            return "Aborted", ""

        emit({"type": "pid_progress", "pid": pid, "pct": 25, "phase": "executing"})

        run_obj = None
        method_used = None
        for method in ("Execute", "Run", "Start"):
            if hasattr(sequence, method):
                try:
                    logging.info("Invoking %s() on sequence ...", method)
                    run_obj = getattr(sequence, method)()
                    method_used = method
                    logging.info("Invoked %s(); returned object: %r", method, run_obj)
                    break
                except Exception as exc:
                    logging.debug("Method %s failed on sequence %s: %s", method, full_name, exc)

        if method_used is None:
            raise RuntimeError("Sequence object does not expose Execute/Run/Start")

        needs_async_wait = False
        if run_obj is not None:
            for attr in ("IsFinished", "Finished", "Complete", "State"):
                if hasattr(run_obj, attr):
                    needs_async_wait = True
                    break
        if method_used == "Execute":
            needs_async_wait = False

        if needs_async_wait:
            logging.info("Detected async run object; polling for completion")
            start = time.monotonic()
            last_emit = 0.0

            while time.monotonic() - start < timeout:
                # check abort commands
                cmds = drain_commands(control_file)
                if has_cmd(cmds, "ABORT_ALL") or has_cmd(cmds, f"ABORT_PID {pid}"):
                    # Try common stop methods if available
                    stopped = False
                    for m in ("Abort", "Stop", "Cancel"):
                        try:
                            if hasattr(run_obj, m):
                                getattr(run_obj, m)()
                                stopped = True
                                break
                        except Exception:
                            pass
                    emit({
                        "type": "pid_aborted",
                        "pid": pid,
                        "reason": "Abort requested during run" + (" (stop-called)" if stopped else " (stop-not-supported)"),
                    })
                    return "Aborted", ""

                if self._is_run_finished(run_obj):
                    break

                # coarse progress while running
                elapsed = time.monotonic() - start
                if elapsed - last_emit >= 5:
                    pct = 25 + int(min(55, (elapsed / max(1, timeout)) * 55))  # 25..80
                    emit({"type": "pid_progress", "pid": pid, "pct": pct, "phase": "running"})
                    last_emit = elapsed

                time.sleep(POLL_INTERVAL)
            else:
                logging.error("Sequence '%s' for PID %s did not finish within %s seconds", full_name, pid, timeout)
                return "Error", ""

            try:
                state = getattr(run_obj, "State", None)
                logging.info("Run state after completion: %r", state)
            except Exception:
                pass
        else:
            logging.info("Assuming %s() is synchronous (or no run state available); skipping wait loop", method_used)

        # verdict from COM
        verdict = self._extract_verdict(run_obj)
        if verdict not in {"Pass", "Fail", "Error"}:
            alt_verdict = self._extract_verdict(sequence)
            if alt_verdict in {"Pass", "Fail", "Error"}:
                verdict = alt_verdict
            else:
                if verdict and verdict not in {"Pass", "Fail", "Error"}:
                    verdict = ""

        emit({"type": "pid_progress", "pid": pid, "pct": 85, "phase": "collecting_report"})

        artifact_path, artifact_kind = self._find_report_artifact(pid)

        if artifact_path:
            if (not verdict or verdict == "Error") and artifact_kind == "html":
                html_verdict = self._extract_verdict_from_html_file(artifact_path)
                if html_verdict in {"Pass", "Fail", "Error"}:
                    verdict = html_verdict
            elif (not verdict or verdict == "Error") and artifact_kind == "pdf":
                pdf_verdict = self._extract_verdict_from_pdf_file(artifact_path)
                if pdf_verdict in {"Pass", "Fail", "Error"}:
                    verdict = pdf_verdict

        if verdict not in {"Pass", "Fail", "Error"}:
            verdict = "Error"

        emit({"type": "pid_progress", "pid": pid, "pct": 95, "phase": "finalizing"})

        final_path = ""
        if artifact_path:
            if artifact_kind == "pdf":
                final_path = self._copy_pdf_report(artifact_path, pid)
            elif artifact_kind == "html":
                final_path = self._convert_html_to_pdf(artifact_path, pid)
            else:
                final_path = artifact_path

        emit({"type": "pid_done", "pid": pid, "verdict": verdict, "report_path": final_path})
        return verdict, final_path

    def close(self):
        try:
            if self.project is not None and hasattr(self.project, "Close"):
                self.project.Close()
        except Exception as exc:
            logging.warning("Failed to close project: %s", exc)
        try:
            if not KEEP_APP_ALIVE and self.app is not None and hasattr(self.app, "Quit"):
                self.app.Quit()
        except Exception as exc:
            logging.warning("Failed to quit AutomationDesk: %s", exc)
        self.project = None
        if not KEEP_APP_ALIVE:
            self.app = None
        gc.collect()

# ---------------------------------------------------------------------------
# Run folder helpers
# ---------------------------------------------------------------------------

def compute_run_output_folder(base_root: str) -> str:
    today_str = datetime.now().strftime("%d%m%Y")
    os.makedirs(base_root, exist_ok=True)

    pattern = os.path.join(base_root, f"RUN_*_{today_str}")
    existing = glob.glob(pattern)
    max_idx = 0
    for path in existing:
        name = os.path.basename(path)
        parts = name.split("_")
        if len(parts) != 3:
            continue
        try:
            idx = int(parts[1])
            max_idx = max(max_idx, idx)
        except ValueError:
            continue

    next_idx = max_idx + 1
    run_name = f"RUN_{next_idx:02d}_{today_str}"
    run_folder = os.path.join(base_root, run_name)
    os.makedirs(run_folder, exist_ok=True)
    logging.info("Using run output folder: %s", run_folder)
    return run_folder

# ---------------------------------------------------------------------------
# Per-PID logging helpers
# ---------------------------------------------------------------------------

def setup_pid_logging(run_output_folder: str, pid: str) -> logging.Handler:
    run_name = os.path.basename(run_output_folder)
    pid_logs_dir = os.path.join(run_output_folder, pid, "logs")
    os.makedirs(pid_logs_dir, exist_ok=True)

    log_file_name = f"{pid}_{run_name}.log"
    log_file_path = os.path.join(pid_logs_dir, log_file_name)

    handler = logging.FileHandler(log_file_path, encoding="utf-8")
    handler.setLevel(logging.INFO)
    handler.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))

    root_logger = logging.getLogger()
    root_logger.addHandler(handler)

    logging.info("PID log attached: %s", log_file_path)
    return handler

def teardown_pid_logging(handler: logging.Handler) -> None:
    if handler is None:
        return
    root_logger = logging.getLogger()
    try:
        root_logger.removeHandler(handler)
    except Exception:
        pass
    try:
        handler.close()
    except Exception:
        pass

# ---------------------------------------------------------------------------
# Main orchestration
# ---------------------------------------------------------------------------

def main() -> None:
    global EXCEL_PATH, SHEET_NAME, AUTOMATIONDESK_PROJECT, REPORTS_DIRECTORY, RUN_OUTPUT_ROOT, LOGS_ROOT

    args = parse_args()

    if args.excel_path:
        EXCEL_PATH = args.excel_path
    if args.sheet_name:
        SHEET_NAME = args.sheet_name
    if args.ad_project:
        AUTOMATIONDESK_PROJECT = args.ad_project
    if args.ad_reports:
        REPORTS_DIRECTORY = args.ad_reports
    if args.run_root:
        RUN_OUTPUT_ROOT = args.run_root
    if args.logs_root:
        LOGS_ROOT = args.logs_root

    logging.info("Using EXCEL_PATH=%s", EXCEL_PATH)
    logging.info("Using AUTOMATIONDESK_PROJECT=%s", AUTOMATIONDESK_PROJECT)
    logging.info("Using REPORTS_DIRECTORY=%s", REPORTS_DIRECTORY)
    logging.info("Using RUN_OUTPUT_ROOT=%s", RUN_OUTPUT_ROOT)
    logging.info("Using LOGS_ROOT=%s", LOGS_ROOT)

    try:
        pid_entries = read_pids_from_excel(EXCEL_PATH)
    except Exception as exc:
        logging.exception("Failed to read PID list: %s", exc)
        sys.exit(1)

    # run folder selection
    if args.run_folder:
        run_output_folder = args.run_folder
        os.makedirs(run_output_folder, exist_ok=True)
        logging.info("Using provided run folder: %s", run_output_folder)
    else:
        run_output_folder = compute_run_output_folder(RUN_OUTPUT_ROOT)

    # control file selection
    control_file = args.control_file or os.path.join(run_output_folder, "_control", "commands.txt")
    control_file = ensure_control_file(control_file)

    emit({"type": "run_folder", "path": run_output_folder})
    emit({"type": "control_file", "path": control_file})
    emit({"type": "pid_list", "total": len(pid_entries), "pids": [e["pid"] for e in pid_entries]})

    runner = AutomationDeskRunner(
        AUTOMATIONDESK_PROJECT,
        REPORTS_DIRECTORY,
        run_output_folder,
        logs_root=LOGS_ROOT,
    )

    total = passes = fails = errors = 0

    with ExcelSession(EXCEL_PATH) as session:
        for entry in pid_entries:
            pid = entry["pid"]
            row_index = entry["row_index"]

            # global abort check
            cmds = drain_commands(control_file)
            if has_cmd(cmds, "ABORT_ALL"):
                emit({"type": "run_aborted", "reason": "ABORT_ALL"})
                logging.warning("ABORT_ALL received. Stopping run.")
                break

            # skip check (pre-start)
            if has_cmd(cmds, f"SKIP_PID {pid}"):
                emit({"type": "pid_skipped", "pid": pid, "reason": "User requested skip"})
                logging.info("Skipping PID %s due to SKIP_PID command", pid)
                try:
                    session.write_result(row_index, "Skipped", "")
                except Exception as exc:
                    logging.error("Failed to write result for skipped PID %s: %s", pid, exc)
                continue

            emit({"type": "pid_start", "pid": pid})
            emit({"type": "pid_progress", "pid": pid, "pct": 5, "phase": "starting"})

            verdict = "Error"
            report_path = ""
            start_ts = time.monotonic()
            logical_name = PID_TO_SEQUENCE_MAP.get(pid, pid)
            logging.info("=== Starting PID=%s (logical=%s) ===", pid, logical_name)

            pid_log_handler = setup_pid_logging(run_output_folder, pid)

            try:
                verdict, report_path = runner.run_sequence_for_pid(pid, MAX_RUN_TIME, control_file=control_file)
            except Exception as exc:
                logging.error("PID %s failed: %s", pid, exc)
                logging.debug("Traceback:\n%s", traceback.format_exc())
                verdict = "Error"
                report_path = ""
                emit({"type": "pid_done", "pid": pid, "verdict": verdict, "report_path": report_path})
            finally:
                teardown_pid_logging(pid_log_handler)

            try:
                session.write_result(row_index, verdict, report_path)
            except Exception as exc:
                logging.error("Failed to write result for PID %s: %s", pid, exc)

            elapsed = time.monotonic() - start_ts
            logging.info("=== PID=%s verdict=%s report=%s elapsed=%.1fs ===", pid, verdict, report_path or "<not found>", elapsed)

            total += 1
            if verdict == "Pass":
                passes += 1
            elif verdict == "Fail":
                fails += 1
            else:
                errors += 1

    runner.close()

    logging.info("Summary: total=%d pass=%d fail=%d error=%d", total, passes, fails, errors)

if __name__ == "__main__":
    main()
