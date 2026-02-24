import sys
import os
import glob
import re
import traceback
import pandas as pd
import openpyxl
import pathlib
import getpass
import win32com.client as win32
import pythoncom
import time
from copy import copy
from datetime import datetime, time as dt_time 
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.styles import PatternFill, Color, Border, Side, Font

from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QGridLayout, QLabel, QLineEdit,
    QPushButton, QFileDialog, QComboBox, QGroupBox, QScrollArea, QProgressBar, QMessageBox,
    QCheckBox, QSpinBox, QFrame, QTextEdit, QRadioButton, QButtonGroup, QTabWidget,
    QSplashScreen, QSizePolicy, QMenu
)
from PyQt6.QtGui import QFont, QPixmap, QColor, QPalette, QCursor
from PyQt6.QtCore import Qt, QThread, pyqtSignal, QTimer

# =========================================================
#  GLOBAL HELPER FUNCTIONS
# =========================================================
def normalize(name: str) -> str:
    if name is None:
        return ""
    s = str(name).strip()
    s = s.lower()
    s = s.replace("\n", " ")
    s = re.sub(r"\s+", " ", s)
    return s

# =========================================================
#  LOGGER CLASS
# =========================================================
class ProcessLogger:
    def __init__(self, process_name):
        self.process_name = process_name
        self.transactions = []
        self.file_stats = [] 
        self.summary_data = {
            "Process Name": process_name,
            "Start Time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "User": getpass.getuser(),
            "Total Files Scanned": 0,
            "Files Modified": 0,
            "Total Operations": 0,
            "Status": "Running"
        }

    def log_transaction(self, file_name, operation, details, row_idx="N/A", col_idx="N/A", old_val="-", new_val="-", status="Success"):
        self.transactions.append({
            "Timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "User": getpass.getuser(),
            "File Name": file_name,
            "Operation": operation,
            "Details": details,
            "Row Index": row_idx,
            "Column Index": col_idx,
            "Old Value": str(old_val),
            "New Value": str(new_val),
            "Status": status
        })

    def log_file_summary(self, file_name, status, operations, is_modified, details=""):
        self.file_stats.append({
            "File Name": file_name,
            "Status": status,
            "Operations Count": operations,
            "Was Modified": "Yes" if is_modified else "No",
            "Details": details,
            "Timestamp": datetime.now().strftime("%H:%M:%S")
        })

    def finalize_summary(self, total_files, modified_files, total_ops, status="Completed"):
        self.summary_data["End Time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self.summary_data["Total Files Scanned"] = total_files
        self.summary_data["Files Modified"] = modified_files
        self.summary_data["Total Operations"] = total_ops
        self.summary_data["Status"] = status

    def save_log(self):
        try:
            if getattr(sys, 'frozen', False):
                base_path = os.path.dirname(sys.executable)
            else:
                base_path = os.getcwd()
            
            log_dir = os.path.join(base_path, "XcelAgilite Logs")
            if not os.path.exists(log_dir):
                os.makedirs(log_dir)

            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"Log_{self.process_name.replace(' ', '_')}_{timestamp}.xlsx"
            filepath = os.path.join(log_dir, filename)

            df_trans = pd.DataFrame(self.transactions)
            df_file_stats = pd.DataFrame(self.file_stats)
            df_grand_total = pd.DataFrame([self.summary_data])
            df_grand_total["File Name"] = "GRAND TOTAL"
            
            if not df_file_stats.empty:
                spacer = pd.DataFrame([{"File Name": ""}])
                df_summary = pd.concat([df_file_stats, spacer, df_grand_total], ignore_index=True)
            else:
                df_summary = df_grand_total

            with pd.ExcelWriter(filepath, engine='openpyxl') as writer:
                if not df_trans.empty:
                    df_trans.to_excel(writer, sheet_name='Transaction Updates', index=False)
                else:
                    pd.DataFrame(["No transactions recorded"]).to_excel(writer, sheet_name='Transaction Updates', header=False)
                
                df_summary.to_excel(writer, sheet_name='Summary', index=False)
            
            return filepath, None
        except Exception as e:
            return None, str(e)

# =========================================================
#  WORKER 1: INSERTION (Self-Healing Engine)
# =========================================================
xlCalculationManual = -4135
xlCalculationAutomatic = -4105
xlPasteFormats = -4122
xlToRight = -4161
xlNormalView = 1 

class InsertionWorker(QThread):
    log_signal = pyqtSignal(str)
    progress_signal = pyqtSignal(int)
    finished_signal = pyqtSignal()
    error_signal = pyqtSignal(str)

    def __init__(self, source_path, dest_path_input, mapping_pairs, header_row=1, include_subs=False):
        super().__init__()
        self.source_path = source_path
        self.dest_path_input = dest_path_input
        self.mapping_pairs = mapping_pairs 
        self.dest_header_row = header_row  
        self.include_subs = include_subs
        self.is_running = True
        self.logger = ProcessLogger("Column Insertion")

    def _start_excel(self):
        try:
            app = win32.Dispatch('Excel.Application')
        except:
            app = win32.DispatchEx('Excel.Application')
        app.Visible = False
        app.DisplayAlerts = False
        return app

    def run(self):
        pythoncom.CoInitialize()
        excel_app = None
        
        try:
            self.log_signal.emit("--- Initializing Excel Automation Engine ---")
            excel_app = self._start_excel()
            
            dest_files = []
            if os.path.isfile(self.dest_path_input):
                 dest_files = [self.dest_path_input]
            else:
                pattern = "**/*.xlsx" if self.include_subs else "*.xlsx"
                raw = glob.glob(os.path.join(self.dest_path_input, pattern), recursive=self.include_subs)
                dest_files = [f for f in raw if not os.path.basename(f).startswith("~$")]

            total_files = len(dest_files)
            modified_files_count = 0
            total_ops_count = 0

            for idx, dest_file in enumerate(dest_files):
                if not self.is_running: break
                
                try:
                    _ = excel_app.Version
                except:
                    self.log_signal.emit("  -> [System] Excel engine disconnected. Restarting...")
                    excel_app = self._start_excel()

                file_name = os.path.basename(dest_file)
                self.log_signal.emit(f"Processing: {file_name}")
                
                wb = None
                try:
                    # --- SHAREPOINT BYPASS: RETRY LOOP ---
                    for attempt in range(5):
                        try:
                            wb = excel_app.Workbooks.Open(Filename=os.path.abspath(fp_str), UpdateLinks=0, ReadOnly=False)
                            break  # Success! Break out of the retry loop
                        except Exception as open_err:
                            if "2147418111" in str(open_err) or "rejected" in str(open_err).lower() or "RPC server" in str(open_err):
                                self.log_signal.emit(f"  -> SharePoint sync delay for {file_name}. Retrying ({attempt+1}/5)...")
                                time.sleep(2.5)  # Wait 2.5 seconds for SharePoint to release the file lock
                            else:
                                raise open_err  # If it's a different error, raise it normally
                    
                    if not wb:
                        raise Exception("SharePoint locked the file completely. Please pause syncing or close the file and try again.")
                    # --------------------------------------
                    file_modified = False
                    file_ops = 0
                    
                    for ws in wb.Worksheets:
                        try:
                            max_col = ws.UsedRange.Columns.Count
                            if max_col < 1: max_col = 1
                            raw_vals = ws.Range(ws.Cells(self.dest_header_row, 1), ws.Cells(self.dest_header_row, max_col)).Value
                            
                            current_headers = []
                            if raw_vals is None: current_headers = []
                            elif isinstance(raw_vals, (list, tuple)):
                                if len(raw_vals) > 0 and isinstance(raw_vals[0], (list, tuple)):
                                    current_headers = [normalize(x) for x in raw_vals[0]]
                                else:
                                    current_headers = [normalize(x) for x in raw_vals]
                            else:
                                current_headers = [normalize(raw_vals)]

                        except Exception as e:
                            self.log_signal.emit(f"  -> [Warning] Header scan failed.")
                            continue

                        for pair in self.mapping_pairs:
                            src_col_name = pair['src'] 
                            anchor_name = pair['anchor']
                            position = pair['pos'] 
                            norm_src = normalize(src_col_name)
                            norm_anchor = normalize(anchor_name)

                            if norm_src in current_headers: 
                                self.logger.log_transaction(file_name, "Skip Insertion", f"Column '{src_col_name}' already exists", status="Skipped")
                                continue 

                            insert_idx = -1
                            if position == "At end":
                                insert_idx = len(current_headers) + 1
                            else:
                                try:
                                    anchor_idx = current_headers.index(norm_anchor)
                                    insert_idx = (anchor_idx + 1) if position == "Before" else (anchor_idx + 2)
                                except ValueError:
                                    self.logger.log_transaction(file_name, "Skip Insertion", f"Anchor '{anchor_name}' not found", status="Failed")
                                    continue 
                            
                            try:
                                ws.Columns(insert_idx).EntireColumn.Insert(Shift=xlToRight, CopyOrigin=0)
                                ws.Cells(self.dest_header_row, insert_idx).Value = src_col_name
                                
                                try:
                                    if insert_idx > 1:
                                        ws.Columns(insert_idx - 1).Copy()
                                        ws.Columns(insert_idx).PasteSpecial(Paste=xlPasteFormats)
                                    elif insert_idx < max_col + 1:
                                        ws.Columns(insert_idx + 1).Copy()
                                        ws.Columns(insert_idx).PasteSpecial(Paste=xlPasteFormats)
                                    excel_app.CutCopyMode = False 
                                except: pass
                                
                                current_headers.insert(insert_idx - 1, norm_src)
                                
                                self.logger.log_transaction(
                                    file_name, 
                                    "Insert Column", 
                                    f"Inserted '{src_col_name}' {position} '{anchor_name}'", 
                                    row_idx=self.dest_header_row, 
                                    col_idx=insert_idx,
                                    status="Success"
                                )
                                file_ops += 1
                                file_modified = True
                            
                            except Exception as insert_err:
                                self.logger.log_transaction(file_name, "Insert Error", str(insert_err), status="Failed")

                    if file_modified:
                        wb.Save()
                        self.log_signal.emit(f"  -> Inserted {file_ops} columns.")
                        self.logger.log_file_summary(file_name, "Success", file_ops, True)
                        modified_files_count += 1
                        total_ops_count += file_ops
                        wb.Close(SaveChanges=True)
                    else:
                        self.log_signal.emit("  -> No insertions performed.")
                        self.logger.log_file_summary(file_name, "Skipped", 0, False, "Columns exist or Anchors missing")
                        wb.Close(SaveChanges=False)

                except Exception as e:
                    err_msg = str(e)
                    if "RPC server" in err_msg or "2147023174" in err_msg:
                        self.log_signal.emit(f"  -> [CRITICAL] Excel Crashed on {file_name}. Restarting engine...")
                        try: 
                            if excel_app: excel_app.Quit()
                        except: pass
                        excel_app = None
                    else:
                        self.log_signal.emit(f"  -> [Error] {file_name}: {err_msg}")
                    
                    self.logger.log_file_summary(file_name, "Failed", 0, False, err_msg)
                    if wb: 
                        try: wb.Close(SaveChanges=False)
                        except: pass
                    continue

                self.progress_signal.emit(int(((idx + 1) / total_files) * 100))

            self.logger.finalize_summary(total_files, modified_files_count, total_ops_count)
            log_path, _ = self.logger.save_log()
            if log_path: self.log_signal.emit(f"Log saved: {log_path}")
            
            self.finished_signal.emit()

        except Exception as e:
            self.error_signal.emit(f"Fatal System Error: {e}")
        finally:
            if excel_app:
                try: excel_app.Quit()
                except: pass
            pythoncom.CoUninitialize()

# =========================================================
#  WORKER 2: DATA UPDATE
# =========================================================
class UpdateWorker(QThread):
    log_signal = pyqtSignal(str)
    progress_signal = pyqtSignal(int)
    finished_signal = pyqtSignal()
    error_signal = pyqtSignal(str)

    def __init__(self, config):
        super().__init__()
        self.conf = config 
        self.is_running = True
        self.logger = ProcessLogger("Data Update")

    def _start_excel(self):
        try:
            app = win32.Dispatch('Excel.Application')
        except:
            app = win32.DispatchEx('Excel.Application')
        app.Visible = False
        app.DisplayAlerts = False
        app.ScreenUpdating = False
        return app

    def run(self):
        pythoncom.CoInitialize()
        excel_app = None
        
        try:
            self.log_signal.emit("--- Data Update Process Initiated (Safe Mode) ---")
            
            base_file = self.conf['source_path']
            dest_path_input = self.conf['dest_folder'] 
            header_row = self.conf['header_row']
            include_subs = self.conf['include_subs']
            
            src_keys = [self.conf['sk1'], self.conf['sk2'], self.conf['sk3']]
            dest_keys = [self.conf['dk1'], self.conf['dk2'], self.conf['dk3']]
            mapping_list = self.conf['mappings'] 

            self.log_signal.emit("Loading source data...")
            try:
                base_df = pd.read_excel(base_file, header=0, dtype=str)
                base_df.columns = [normalize(c) for c in base_df.columns]
            except Exception as e:
                self.error_signal.emit(f"Cannot load source file: {e}")
                return

            norm_src1 = normalize(src_keys[0]) if src_keys[0] else ""
            norm_src2 = normalize(src_keys[1]) if src_keys[1] else ""
            norm_src3 = normalize(src_keys[2]) if src_keys[2] else ""
            
            composite_level = 1
            if src_keys[0] and src_keys[1] and norm_src1 in base_df.columns and norm_src2 in base_df.columns:
                composite_level = 2
                if src_keys[2] and norm_src3 in base_df.columns:
                    composite_level = 3
            
            try:
                if composite_level == 3:
                    base_df["__key"] = (base_df[norm_src1].fillna("").astype(str).apply(normalize) + "||" +
                                        base_df[norm_src2].fillna("").astype(str).apply(normalize) + "||" +
                                        base_df[norm_src3].fillna("").astype(str).apply(normalize))
                elif composite_level == 2:
                    base_df["__key"] = (base_df[norm_src1].fillna("").astype(str).apply(normalize) + "||" +
                                        base_df[norm_src2].fillna("").astype(str).apply(normalize))
                else:
                    if norm_src1 not in base_df.columns:
                        self.error_signal.emit(f"Key '{src_keys[0]}' missing in source.")
                        return
                    base_df["__key"] = base_df[norm_src1].fillna("").astype(str).apply(normalize)
                
                base_df = base_df[base_df["__key"] != ""]
                base_df_sub = base_df.drop_duplicates(subset=["__key"]).set_index("__key")
                lookup = base_df_sub.to_dict(orient="index")
            except Exception as e:
                self.error_signal.emit(f"Failed to build lookup: {e}")
                return

            excel_app = self._start_excel()
            
            files = []
            if os.path.isfile(dest_path_input):
                 files = [dest_path_input]
            else:
                pattern = "**/*.xlsx" if include_subs else "*.xlsx"
                files = glob.glob(os.path.join(dest_path_input, pattern), recursive=include_subs)
            
            files = [f for f in files if not os.path.basename(f).startswith("~$") and not os.path.basename(f).startswith("Log_")]

            total_files = len(files)
            updated_files_count = 0
            total_cells_updated = 0
            
            for i, fp_str in enumerate(files):
                if not self.is_running: break
                file_name = os.path.basename(fp_str)
                file_ops_count = 0 
                
                try: _ = excel_app.Version
                except: excel_app = self._start_excel()
                
                wb = None
                try:
                    wb = excel_app.Workbooks.Open(Filename=os.path.abspath(fp_str), UpdateLinks=0, ReadOnly=False)
                    file_modified = False
                    
                    for ws in wb.Worksheets:
                        try:
                            max_col = ws.UsedRange.Columns.Count
                            max_row = ws.UsedRange.Rows.Count
                        except:
                            continue
                        
                        if max_row <= header_row: continue

                        raw_headers = ws.Range(ws.Cells(header_row, 1), ws.Cells(header_row, max_col)).Value
                        col_map = {}
                        
                        if raw_headers and isinstance(raw_headers, tuple) and len(raw_headers) > 0:
                            header_list = raw_headers[0]
                        elif raw_headers:
                            header_list = [raw_headers]
                        else:
                            header_list = []

                        for idx, val in enumerate(header_list):
                            if val:
                                col_map[normalize(str(val))] = idx + 1
                        
                        norm_dst1 = normalize(dest_keys[0]) if dest_keys[0] else ""
                        if norm_dst1 not in col_map: continue 
                        
                        norm_dst2 = normalize(dest_keys[1]) if dest_keys[1] else ""
                        norm_dst3 = normalize(dest_keys[2]) if dest_keys[2] else ""
                        
                        file_level = 1
                        if norm_dst1 and norm_dst2 and norm_dst1 in col_map and norm_dst2 in col_map:
                            file_level = 2
                            if norm_dst3 and norm_dst3 in col_map: file_level = 3
                        
                        cols_to_update = [] 
                        for src_col, dest_col in mapping_list:
                            norm_dest = normalize(dest_col)
                            norm_src = normalize(src_col)
                            if norm_dest in col_map:
                                cols_to_update.append((norm_src, col_map[norm_dest]))
                        
                        if not cols_to_update: continue
                        
                        actual_level = min(composite_level, file_level)
                        sheet_changes = 0
                        
                        for r in range(header_row + 1, max_row + 1):
                            key_val = ""
                            try:
                                v1 = ws.Cells(r, col_map[norm_dst1]).Value
                                if actual_level == 3:
                                    v2 = ws.Cells(r, col_map[norm_dst2]).Value
                                    v3 = ws.Cells(r, col_map[norm_dst3]).Value
                                    key_val = f"{normalize(v1)}||{normalize(v2)}||{normalize(v3)}"
                                elif actual_level == 2:
                                    v2 = ws.Cells(r, col_map[norm_dst2]).Value
                                    key_val = f"{normalize(v1)}||{normalize(v2)}"
                                else:
                                    key_val = normalize(v1)
                                
                                source_row = lookup.get(key_val)
                                
                                if source_row:
                                    for src_col_norm, dest_col_idx in cols_to_update:
                                        new_val = source_row.get(src_col_norm)
                                        dest_cell = ws.Cells(r, dest_col_idx)
                                        old_val = dest_cell.Value
                                        
                                        if normalize(old_val) != normalize(new_val):
                                            dest_cell.Value = new_val
                                            
                                            self.logger.log_transaction(
                                                file_name=file_name,
                                                operation="Update Cell",
                                                details=f"Updated key '{key_val}'",
                                                row_idx=r,
                                                col_idx=get_column_letter(dest_col_idx),
                                                old_val=str(old_val),
                                                new_val=str(new_val),
                                                status="Success"
                                            )
                                            sheet_changes += 1
                                            total_cells_updated += 1
                                            file_ops_count += 1
                            except Exception:
                                continue 
                        
                        if sheet_changes > 0:
                            file_modified = True

                    if file_modified:
                        wb.Save()
                        updated_files_count += 1
                        self.log_signal.emit(f"Updated {file_name} ({file_ops_count} updates)")
                        self.logger.log_file_summary(file_name, "Success", file_ops_count, True)
                        wb.Close(SaveChanges=True)
                    else:
                        self.logger.log_file_summary(file_name, "Success (No Updates)", 0, False, "No matching keys found")
                        wb.Close(SaveChanges=False)
                
                except Exception as e:
                    self.log_signal.emit(f"  -> [Error] {file_name}: {e}")
                    self.logger.log_file_summary(file_name, "Failed", 0, False, str(e))
                    if wb: 
                        try: wb.Close(SaveChanges=False)
                        except: pass
                    try: excel_app.Quit(); excel_app = self._start_excel()
                    except: pass

                self.progress_signal.emit(int(((i + 1) / total_files) * 100))
            
            self.logger.finalize_summary(total_files, updated_files_count, total_cells_updated)
            log_path, err = self.logger.save_log()
            if log_path: self.log_signal.emit(f"Log saved: {log_path}")
            
            self.finished_signal.emit()
            
        except Exception as e:
            self.error_signal.emit(f"Fatal Update Error: {e}")
        finally:
            if excel_app:
                try: 
                    excel_app.ScreenUpdating = True
                    excel_app.Quit()
                except: pass
            pythoncom.CoUninitialize()

# =========================================================
#  WORKER 3: DATE FORMATTER
# =========================================================
class DateFormatterWorker(QThread):
    log_signal = pyqtSignal(str)
    progress_signal = pyqtSignal(int)
    finished_signal = pyqtSignal()
    error_signal = pyqtSignal(str)

    def __init__(self, config):
        super().__init__()
        self.conf = config
        self.is_running = True
        self.logger = ProcessLogger("Date Formatting")

    def _start_excel(self):
        try:
            app = win32.DispatchEx('Excel.Application')
            app.Visible = False
            app.DisplayAlerts = False
            app.ScreenUpdating = False
            return app
        except Exception as e:
            self.log_signal.emit(f"Warning: Could not start isolated Excel instance ({e}). Retrying standard mode...")
            try:
                app = win32.Dispatch('Excel.Application')
                app.Visible = False
                app.DisplayAlerts = False
                return app
            except:
                return None

    def get_python_format_code(self, excel_fmt):
        fmt = str(excel_fmt).strip().lower()
        fmt = fmt.replace("yyyy", "%Y").replace("yy", "%y")
        fmt = fmt.replace("mmmm", "%B").replace("mmm", "%b").replace("mm", "%m")
        fmt = fmt.replace("dd", "%d")
        return fmt

    def parse_to_datetime(self, value):
        if value is None or str(value).strip() == "": return None
        if isinstance(value, (datetime, dt_time)): return value
        if isinstance(value, (int, float)):
            try:
                from openpyxl.utils.datetime import from_excel
                return from_excel(value)
            except: pass 
        try:
            val_str = str(value).strip()
            return pd.to_datetime(val_str, dayfirst=True).to_pydatetime()
        except:
            return None

    def run(self):
        pythoncom.CoInitialize()
        excel_app = None
        
        try:
            self.log_signal.emit("--- Text-Based Date Formatting Initiated ---")
            
            dest_path_input = self.conf['dest_folder']
            header_row = self.conf['header_row']
            include_subs = self.conf['include_subs']
            mapping_list = self.conf['mappings'] 
            
            excel_app = self._start_excel()
            if not excel_app:
                self.error_signal.emit("Failed to initialize Excel application.")
                return

            files = []
            if os.path.isfile(dest_path_input):
                 files = [dest_path_input]
            else:
                pattern = "**/*.xlsx" if include_subs else "*.xlsx"
                files = glob.glob(os.path.join(dest_path_input, pattern), recursive=include_subs)
            
            files = [f for f in files if not os.path.basename(f).startswith("~$") and not os.path.basename(f).startswith("Log_")]
            total_files = len(files)
            updated_files_count = 0
            total_cells_updated = 0
            
            for i, fp_str in enumerate(files):
                if not self.is_running: break
                file_name = os.path.basename(fp_str)
                file_updates = 0
                
                try: _ = excel_app.Version
                except: excel_app = self._start_excel()
                
                wb = None
                try:
                    wb = excel_app.Workbooks.Open(Filename=os.path.abspath(fp_str), UpdateLinks=0, ReadOnly=False)
                    file_modified = False
                    
                    for ws in wb.Worksheets:
                        try:
                            max_col = ws.UsedRange.Columns.Count
                            max_row = ws.UsedRange.Rows.Count
                        except: continue

                        if max_row <= header_row: continue
                        
                        raw_headers = ws.Range(ws.Cells(header_row, 1), ws.Cells(header_row, max_col)).Value
                        col_map = {}
                        
                        if raw_headers and isinstance(raw_headers, tuple) and len(raw_headers) > 0:
                            header_list = raw_headers[0]
                        elif raw_headers:
                            header_list = [raw_headers]
                        else:
                            header_list = []

                        for idx, val in enumerate(header_list):
                            if val: col_map[normalize(str(val))] = idx + 1
                        
                        active_rules = []
                        for col_name, excel_fmt in mapping_list:
                            norm_name = normalize(col_name)
                            if norm_name in col_map:
                                py_fmt = self.get_python_format_code(excel_fmt)
                                active_rules.append((col_map[norm_name], py_fmt))
                        
                        if not active_rules: continue
                        
                        sheet_updates = 0
                        
                        for col_idx, _ in active_rules:
                            try:
                                header_cell = ws.Cells(header_row, col_idx)
                                if header_cell.NumberFormat != "@":
                                    header_cell.NumberFormat = "@"
                                    file_modified = True
                            except: pass

                        for r in range(header_row + 1, max_row + 1):
                            for col_idx, py_fmt_code in active_rules:
                                cell_obj = ws.Cells(r, col_idx)
                                original_val = cell_obj.Value
                                valid_dt = self.parse_to_datetime(original_val)
                                
                                if valid_dt:
                                    new_text_val = valid_dt.strftime(py_fmt_code)
                                    current_val_str = str(original_val).strip() if original_val is not None else ""
                                    
                                    if current_val_str != new_text_val or cell_obj.NumberFormat != "@":
                                        cell_obj.NumberFormat = "@" 
                                        cell_obj.Value = new_text_val 
                                        
                                        self.logger.log_transaction(
                                            file_name=file_name,
                                            operation="Date to Text",
                                            details=f"Converted to '{new_text_val}'",
                                            row_idx=r,
                                            col_idx=get_column_letter(col_idx),
                                            old_val=str(original_val),
                                            new_val=new_text_val,
                                            status="Success"
                                        )
                                        sheet_updates += 1
                        
                        if sheet_updates > 0:
                            file_updates += sheet_updates
                            file_modified = True
                            
                    if file_modified:
                        wb.Save()
                        updated_files_count += 1
                        self.log_signal.emit(f"Updated {file_name}: {file_updates} dates.")
                        self.logger.log_file_summary(file_name, "Success", file_updates, True)
                        total_cells_updated += file_updates
                        wb.Close(SaveChanges=True)
                    else:
                        self.logger.log_file_summary(file_name, "Skipped", 0, False, "No changes needed")
                        wb.Close(SaveChanges=False)
                        
                except Exception as e:
                    self.log_signal.emit(f"Error in {file_name}: {e}")
                    self.logger.log_file_summary(file_name, "Failed", 0, False, str(e))
                    if wb: 
                        try: wb.Close(SaveChanges=False)
                        except: pass
                    try: excel_app.Quit(); excel_app = self._start_excel()
                    except: pass
                
                self.progress_signal.emit(int(((i + 1) / total_files) * 100))

            self.logger.finalize_summary(total_files, updated_files_count, total_cells_updated)
            log_path, _ = self.logger.save_log()
            if log_path: self.log_signal.emit(f"Log saved: {log_path}")
            
            self.finished_signal.emit()

        except Exception as e:
            self.error_signal.emit(f"Fatal Date Error: {e}")
        finally:
            if excel_app:
                try: 
                    excel_app.ScreenUpdating = True
                    excel_app.Quit()
                except: pass
            pythoncom.CoUninitialize()

# =========================================================
#  WORKER 4: DROPDOWN INSERTER
# =========================================================
xlValidateList = 3
xlValidAlertStop = 1
xlBetween = 1

class DropdownWorker(QThread):
    log_signal = pyqtSignal(str)
    progress_signal = pyqtSignal(int)
    finished_signal = pyqtSignal()
    error_signal = pyqtSignal(str)

    def __init__(self, config):
        super().__init__()
        self.conf = config
        self.is_running = True
        self.logger = ProcessLogger("Insert Dropdowns")

    def _start_excel(self):
        try:
            app = win32.DispatchEx('Excel.Application')
            app.Visible = False
            app.DisplayAlerts = False
            app.ScreenUpdating = False
            return app
        except Exception:
            try:
                app = win32.Dispatch('Excel.Application')
                app.Visible = False
                app.DisplayAlerts = False
                return app
            except:
                return None

    def run(self):
        pythoncom.CoInitialize()
        excel_app = None
        
        try:
            self.log_signal.emit("--- Dropdown Validation Initiated ---")
            
            dest_path_input = self.conf['dest_folder']
            header_row = self.conf['header_row']
            include_subs = self.conf['include_subs']
            mapping_list = self.conf['mappings'] 
            
            excel_app = self._start_excel()
            if not excel_app:
                self.error_signal.emit("Failed to initialize Excel application.")
                return

            files = []
            if os.path.isfile(dest_path_input):
                 files = [dest_path_input]
            else:
                pattern = "**/*.xlsx" if include_subs else "*.xlsx"
                files = glob.glob(os.path.join(dest_path_input, pattern), recursive=include_subs)
            
            files = [f for f in files if not os.path.basename(f).startswith("~$") and not os.path.basename(f).startswith("Log_")]
            total_files = len(files)
            updated_files_count = 0
            
            # Tracker to prevent duplicate error logs for the same column across multiple sheets
            seen_space_errors = set()
            
            for i, fp_str in enumerate(files):
                if not self.is_running: break
                file_name = os.path.basename(fp_str)
                file_updates = 0
                
                try: _ = excel_app.Version
                except: excel_app = self._start_excel()
                
                wb = None
                try:
                    wb = excel_app.Workbooks.Open(Filename=os.path.abspath(fp_str), UpdateLinks=0, ReadOnly=False)
                    file_modified = False
                    
                    for ws in wb.Worksheets:
                        try:
                            max_col = ws.UsedRange.Columns.Count
                            max_row = ws.UsedRange.Rows.Count
                        except: continue

                        if max_row <= header_row: continue
                        max_row = max(max_row, header_row + 1000) # Guarantee enough rows for dropdown availability
                        
                        raw_headers = ws.Range(ws.Cells(header_row, 1), ws.Cells(header_row, max_col)).Value
                        col_map = {}
                        
                        if raw_headers and isinstance(raw_headers, tuple) and len(raw_headers) > 0:
                            header_list = raw_headers[0]
                        elif raw_headers:
                            header_list = [raw_headers]
                        else:
                            header_list = []

                        for idx, val in enumerate(header_list):
                            if val: col_map[normalize(str(val))] = idx + 1
                        
                        active_rules = []
                        for col_name, values_str, delim in mapping_list:
                            norm_name = normalize(col_name)
                            if norm_name in col_map:
                                active_rules.append((col_name, col_map[norm_name], values_str, delim))
                        
                        if not active_rules: continue
                        
                        for col_name, col_idx, values_str, delim in active_rules:
                            val_list = [v.strip() for v in values_str.split(delim) if v.strip()]
                            if not val_list: continue
                            
                            req_space = len(val_list) + 1 
                            avail_space = header_row - 1
                            
                            # --- STRICT SPACE CHECK ---
                            if req_space > avail_space:
                                error_key = f"{file_name}_{col_name}"
                                
                                if error_key not in seen_space_errors:
                                    error_msg = f"Required space ({req_space}) exceeds available rows above header ({avail_space}). Dropdown not created."
                                    self.log_signal.emit(f"  -> [Error] {col_name}: {error_msg}")
                                    
                                    # Log the failure in the transaction report
                                    self.logger.log_transaction(
                                        file_name=file_name,
                                        operation="Add Dropdown",
                                        details=error_msg,
                                        row_idx=f"1:{avail_space}",
                                        col_idx=get_column_letter(col_idx),
                                        status="Failed"
                                    )
                                    seen_space_errors.add(error_key)
                                    
                                continue # Skip to the next rule
                            
                            # --- WRITE VALUES ABOVE HEADER ---
                            ws.Cells(1, col_idx).Value = col_name
                            for r_idx, v in enumerate(val_list, start=2):
                                ws.Cells(r_idx, col_idx).Value = v
                                
                            col_letter = get_column_letter(col_idx)
                            formula = f"='{ws.Name}'!${col_letter}$2:${col_letter}${req_space}"

                            target_range = ws.Range(ws.Cells(header_row + 1, col_idx), ws.Cells(max_row, col_idx))
                            try:
                                target_range.Validation.Delete()
                                target_range.Validation.Add(Type=xlValidateList, AlertStyle=xlValidAlertStop, Operator=xlBetween, Formula1=formula)
                                target_range.Validation.IgnoreBlank = True
                                target_range.Validation.InCellDropdown = True
                                
                                self.logger.log_transaction(
                                    file_name=file_name,
                                    operation="Add Dropdown",
                                    details=f"Added dropdown to {col_name} with {len(val_list)} values",
                                    row_idx=f"{header_row+1}:{max_row}",
                                    col_idx=get_column_letter(col_idx),
                                    status="Success"
                                )
                                file_updates += 1
                                file_modified = True
                            except Exception as val_err:
                                error_key_val = f"{file_name}_{col_name}_val_err"
                                if error_key_val not in seen_space_errors:
                                    self.log_signal.emit(f"Failed to apply validation for {col_name}: {val_err}")
                                    seen_space_errors.add(error_key_val)

                    if file_modified:
                        wb.Save()
                        updated_files_count += 1
                        self.log_signal.emit(f"Updated {file_name}: Dropdowns applied.")
                        self.logger.log_file_summary(file_name, "Success", file_updates, True)
                        wb.Close(SaveChanges=True)
                    else:
                        self.logger.log_file_summary(file_name, "Skipped", 0, False, "No changes needed")
                        wb.Close(SaveChanges=False)
                        
                except Exception as e:
                    self.log_signal.emit(f"Error in {file_name}: {e}")
                    self.logger.log_file_summary(file_name, "Failed", 0, False, str(e))
                    if wb: 
                        try: wb.Close(SaveChanges=False)
                        except: pass
                    try: excel_app.Quit(); excel_app = self._start_excel()
                    except: pass
                
                self.progress_signal.emit(int(((i + 1) / total_files) * 100))

            self.logger.finalize_summary(total_files, updated_files_count, updated_files_count)
            log_path, _ = self.logger.save_log()
            if log_path: self.log_signal.emit(f"Log saved: {log_path}")
            
            self.finished_signal.emit()

        except Exception as e:
            self.error_signal.emit(f"Fatal Dropdown Error: {e}")
        finally:
            if excel_app:
                try: 
                    excel_app.ScreenUpdating = True
                    excel_app.Quit()
                except: pass
            pythoncom.CoUninitialize()

# =========================================================
#  UI ROW COMPONENTS
# =========================================================
class InsertionMappingRow(QFrame):
    def __init__(self, parent_app, parent=None):
        super().__init__(parent)
        self.main_app = parent_app 
        self.setObjectName("RowFrame") 
        self.setMaximumHeight(50)
        self.setMinimumHeight(40)
        
        self.layout = QHBoxLayout(self)
        self.layout.setContentsMargins(5, 5, 5, 5)
        self.layout.setSpacing(10)
        
        self.cb_src = QComboBox()
        self.cb_src.setEditable(True)
        self.cb_src.setPlaceholderText("New Column Name")
        self.cb_src.setCurrentIndex(-1) 
        self.cb_src.editTextChanged.connect(self.validate_input)
        
        self.cb_anchor = QComboBox()
        self.cb_anchor.setEditable(False)
        self.cb_anchor.setMinimumWidth(150)
        self.cb_anchor.setCurrentIndex(-1) 
        
        radio_style = """
            QRadioButton { font-size: 11px; color: #001F3F; }
            QRadioButton::indicator { width: 8px; height: 8px; border-radius: 8px; border: 1px solid #B0C4DE; background-color: white; }
            QRadioButton::indicator:checked { border: 4px solid #001F3F; background-color: white; }
        """
        self.rb_before = QRadioButton("Before")
        self.rb_before.setStyleSheet(radio_style)
        self.rb_after = QRadioButton("After")
        self.rb_after.setChecked(True)
        self.rb_after.setStyleSheet(radio_style)
        self.rb_at_last = QRadioButton("At end")
        self.rb_at_last.setStyleSheet(radio_style)
        
        self.pos_group = QButtonGroup(self)
        self.pos_group.addButton(self.rb_before)
        self.pos_group.addButton(self.rb_after)
        self.pos_group.addButton(self.rb_at_last)
        self.pos_group.buttonToggled.connect(self.toggle_anchor)
        
        self.btn_remove = QPushButton("×") 
        self.btn_remove.setObjectName("RemoveBtn") 
        self.btn_remove.setFixedSize(22, 22)
        self.btn_remove.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_remove.setToolTip("Remove Row")
        
        self.layout.addWidget(QLabel("New Column:"))
        self.layout.addWidget(self.cb_src, 1) 
        self.layout.addWidget(QLabel("Anchor Column:")) 
        self.layout.addWidget(self.cb_anchor, 1) 
        
        h_radio = QHBoxLayout()
        h_radio.setSpacing(5)
        h_radio.addWidget(self.rb_before)
        h_radio.addWidget(self.rb_after)
        h_radio.addWidget(self.rb_at_last)
        
        self.layout.addLayout(h_radio)
        self.layout.addWidget(self.btn_remove)
        
    def toggle_anchor(self, btn, checked):
        if btn == self.rb_at_last:
            self.cb_anchor.setEnabled(not checked)

    def validate_input(self, text):
        text = str(text).strip()
        if not text:
            self.cb_src.setStyleSheet("")
            return
        if text in self.main_app.dest_headers:
            self.cb_src.setStyleSheet("QComboBox { border: 1px solid #C0392B; background-color: #FDEDEC; }")
            self.cb_src.setToolTip(f"Column '{text}' already exists in destination file!")
        else:
            self.cb_src.setStyleSheet("")
            self.cb_src.setToolTip("")

class UpdateMappingRow(QFrame):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("RowFrame") 
        self.setMaximumHeight(50)
        self.setMinimumHeight(40)

        self.layout = QHBoxLayout(self)
        self.layout.setContentsMargins(5, 5, 5, 5)
        self.layout.setSpacing(15)
        
        self.cb_src = QComboBox()
        self.cb_src.setEditable(True)
        self.cb_src.setCurrentIndex(-1) 
        
        self.cb_dest = QComboBox()
        self.cb_dest.setEditable(True)
        self.cb_dest.setCurrentIndex(-1) 
        
        self.btn_remove = QPushButton("×") 
        self.btn_remove.setObjectName("RemoveBtn")
        self.btn_remove.setFixedSize(22, 22)
        self.btn_remove.setCursor(Qt.CursorShape.PointingHandCursor)
        
        self.layout.addWidget(QLabel("Source Col:"))
        self.layout.addWidget(self.cb_src, 1)
        self.layout.addWidget(QLabel("→ Dest Col:"))
        self.layout.addWidget(self.cb_dest, 1)
        self.layout.addWidget(self.btn_remove)

class DateMappingRow(QFrame):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("RowFrame")
        self.setMaximumHeight(50)
        self.setMinimumHeight(40)

        self.layout = QHBoxLayout(self)
        self.layout.setContentsMargins(5, 5, 5, 5)
        self.layout.setSpacing(15)
        
        self.cb_col = QComboBox()
        self.cb_col.setEditable(True)
        self.cb_col.setPlaceholderText("Select Column to Format")
        self.cb_col.setCurrentIndex(-1)
        
        self.cb_fmt = QComboBox()
        self.cb_fmt.setEditable(True)
        self.cb_fmt.setPlaceholderText("Select or Type Format")
        self.cb_fmt.addItems([
            "dd-mmm-yyyy",        
            "dd/mm/yyyy",         
            "mm/dd/yyyy",         
            "yyyy-mm-dd",         
            "dd-mm-yy",            
        ])
        self.cb_fmt.setCurrentIndex(-1) 
        
        self.btn_remove = QPushButton("×")
        self.btn_remove.setObjectName("RemoveBtn")
        self.btn_remove.setFixedSize(22, 22)
        self.btn_remove.setCursor(Qt.CursorShape.PointingHandCursor)
        
        self.layout.addWidget(QLabel("Target Column:"))
        self.layout.addWidget(self.cb_col, 1)
        self.layout.addWidget(QLabel("Date Format:"))
        self.layout.addWidget(self.cb_fmt, 1)
        self.layout.addWidget(self.btn_remove)

class DropdownMappingRow(QFrame):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("RowFrame")
        self.setMaximumHeight(50)
        self.setMinimumHeight(40)

        self.layout = QHBoxLayout(self)
        self.layout.setContentsMargins(5, 5, 5, 5)
        self.layout.setSpacing(10)
        
        self.cb_col = QComboBox()
        self.cb_col.setEditable(True)
        self.cb_col.setPlaceholderText("Target Column")
        self.cb_col.setMinimumWidth(150)
        self.cb_col.setCurrentIndex(-1)
        
        self.txt_vals = QLineEdit()
        self.txt_vals.setPlaceholderText("Enter values (e.g., Option1, Option2)")
        
        self.cb_delim = QComboBox()
        self.cb_delim.addItems([",", ";", "|", " "])
        self.cb_delim.setFixedWidth(50)
        self.cb_delim.setToolTip("Delimiter separating your values")
        
        self.btn_remove = QPushButton("×")
        self.btn_remove.setObjectName("RemoveBtn")
        self.btn_remove.setFixedSize(22, 22)
        self.btn_remove.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_remove.setToolTip("Clear Row")
        
        self.layout.addWidget(QLabel("Target Col:"))
        self.layout.addWidget(self.cb_col, 1)
        self.layout.addWidget(QLabel("Values:"))
        self.layout.addWidget(self.txt_vals, 3)
        self.layout.addWidget(QLabel("Delimiter:"))
        self.layout.addWidget(self.cb_delim)
        self.layout.addWidget(self.btn_remove)

# =========================================================
#  TABS
# =========================================================
class TabUpdateUtility(QWidget):
    def __init__(self, parent_app):
        super().__init__()
        self.main_app = parent_app
        self.mapping_rows = []
        self.setup_ui()
        
    def setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setSpacing(10)
        
        self.frame_keys = QFrame()
        self.frame_keys.setObjectName("KeyFrame")
        self.frame_keys.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.frame_keys.setMinimumHeight(90)
        
        v_keys_layout = QVBoxLayout(self.frame_keys)
        v_keys_layout.setContentsMargins(10, 10, 10, 10)
        
        lbl_keys_title = QLabel("2. Key Configuration (Match Rows)")
        lbl_keys_title.setObjectName("SectionHeader")
        v_keys_layout.addWidget(lbl_keys_title)
        
        key_grid = QGridLayout()
        key_grid.setContentsMargins(0, 0, 0, 0)
        key_grid.setHorizontalSpacing(10)
        key_grid.setVerticalSpacing(5)
        
        lbl_sk = QLabel("Source Keys:")
        key_grid.addWidget(lbl_sk, 0, 0, Qt.AlignmentFlag.AlignLeft)
        
        self.sk1 = QLineEdit(); self.sk1.setPlaceholderText("Key 1")
        self.sk2 = QLineEdit(); self.sk2.setPlaceholderText("Key 2")
        self.sk3 = QLineEdit(); self.sk3.setPlaceholderText("Key 3")
        self.sk1.textChanged.connect(self.update_combined_keys)
        self.sk2.textChanged.connect(self.update_combined_keys)
        self.sk3.textChanged.connect(self.update_combined_keys)
        
        key_grid.addWidget(self.sk1, 0, 1)
        key_grid.addWidget(self.sk2, 0, 2)
        key_grid.addWidget(self.sk3, 0, 3)
        
        key_grid.addWidget(QLabel("Combined Key:"), 0, 4, Qt.AlignmentFlag.AlignRight)
        self.lbl_combined_src = QLineEdit()
        self.lbl_combined_src.setReadOnly(True)
        self.lbl_combined_src.setStyleSheet("background-color: #E0E6ED; color: #555;")
        key_grid.addWidget(self.lbl_combined_src, 0, 5)
        
        lbl_dk = QLabel("Dest Keys:")
        key_grid.addWidget(lbl_dk, 1, 0, Qt.AlignmentFlag.AlignLeft)
        
        self.dk1 = QLineEdit(); self.dk1.setPlaceholderText("Key 1")
        self.dk2 = QLineEdit(); self.dk2.setPlaceholderText("Key 2")
        self.dk3 = QLineEdit(); self.dk3.setPlaceholderText("Key 3")
        self.dk1.textChanged.connect(self.update_combined_keys)
        self.dk2.textChanged.connect(self.update_combined_keys)
        self.dk3.textChanged.connect(self.update_combined_keys)
        
        key_grid.addWidget(self.dk1, 1, 1)
        key_grid.addWidget(self.dk2, 1, 2)
        key_grid.addWidget(self.dk3, 1, 3)

        key_grid.addWidget(QLabel("Combined Key:"), 1, 4, Qt.AlignmentFlag.AlignRight) 
        self.lbl_combined_dest = QLineEdit()
        self.lbl_combined_dest.setReadOnly(True)
        self.lbl_combined_dest.setStyleSheet("background-color: #E0E6ED; color: #555;")
        key_grid.addWidget(self.lbl_combined_dest, 1, 5)

        key_grid.setColumnStretch(1, 1) 
        key_grid.setColumnStretch(2, 1) 
        key_grid.setColumnStretch(3, 1) 
        key_grid.setColumnStretch(5, 2) 

        v_keys_layout.addLayout(key_grid)
        
        layout.addWidget(self.frame_keys, 0)
        
        lbl_map_title = QLabel("3. Field Mappings")
        lbl_map_title.setObjectName("SectionHeader")
        layout.addWidget(lbl_map_title)
        
        self.scroll_area = QScrollArea()
        self.scroll_area.setWidgetResizable(True)
        self.scroll_content = QWidget()
        self.scroll_content.setStyleSheet("background-color: #FFFFFF;")
        self.scroll_layout = QVBoxLayout(self.scroll_content)
        self.scroll_layout.setAlignment(Qt.AlignmentFlag.AlignTop)
        self.scroll_layout.setSpacing(0) 
        self.scroll_area.setWidget(self.scroll_content)
        
        layout.addWidget(self.scroll_area, 1)
        
        h_add = QHBoxLayout()
        btn_add = QPushButton("+ Add Mapping")
        btn_add.setFixedWidth(200)
        btn_add.clicked.connect(self.add_mapping)
        btn_add.setVisible(False)
        h_add.addWidget(btn_add)
        h_add.addStretch()
        layout.addLayout(h_add)
        
        v_run = QVBoxLayout()
        self.btn_run = QPushButton("Run Data Update")
        self.btn_run.setObjectName("RunBtn")
        self.btn_run.setMinimumHeight(45) 
        self.btn_run.clicked.connect(self.run_process)
        
        self.progress = QProgressBar()
        self.progress.setFixedHeight(12)
        self.progress.setTextVisible(False)
        self.progress.setStyleSheet("""
            QProgressBar { border-radius: 2px; border: 1px solid #CCC; background: #E0E0E0; } 
            QProgressBar::chunk { background-color: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #0074D9, stop:1 #2ECC71); border-radius: 2px; }
        """)
        
        v_run.addWidget(self.btn_run)
        v_run.addWidget(self.progress)
        layout.addLayout(v_run)
        
        for _ in range(10): self.add_mapping()

    def update_combined_keys(self):
        src_parts = [self.sk1.text().strip(), self.sk2.text().strip(), self.sk3.text().strip()]
        src_combined = "_".join([p for p in src_parts if p])
        self.lbl_combined_src.setText(src_combined)

        dest_parts = [self.dk1.text().strip(), self.dk2.text().strip(), self.dk3.text().strip()]
        dest_combined = "_".join([p for p in dest_parts if p])
        self.lbl_combined_dest.setText(dest_combined)

    def add_mapping(self):
        row = UpdateMappingRow()
        row.cb_src.addItems(self.main_app.source_headers)
        row.cb_src.setCurrentIndex(-1) 
        row.cb_dest.addItems(self.main_app.dest_headers)
        row.cb_dest.setCurrentIndex(-1) 
        row.btn_remove.clicked.connect(lambda: self.remove_mapping(row))
        self.scroll_layout.addWidget(row)
        self.mapping_rows.append(row)
        return row

    def remove_mapping(self, row):
        self.scroll_layout.removeWidget(row)
        row.setParent(None)
        if row in self.mapping_rows:
            self.mapping_rows.remove(row)

    def update_dropdowns(self):
        for row in self.mapping_rows:
            curr_src = row.cb_src.currentText()
            curr_dest = row.cb_dest.currentText()
            row.cb_src.clear(); row.cb_src.addItems(self.main_app.source_headers)
            row.cb_src.setCurrentText(curr_src)
            row.cb_dest.clear(); row.cb_dest.addItems(self.main_app.dest_headers)
            row.cb_dest.setCurrentText(curr_dest)

    def on_process_complete(self):
        self.btn_run.setEnabled(True)
        self.progress.setValue(100)
        QMessageBox.information(self, "Success", "Update Process Completed Successfully!")

    def on_process_error(self, msg):
        self.btn_run.setEnabled(True)
        self.progress.setValue(0)
        QMessageBox.critical(self, "Error", msg)

    def run_process(self):
        if not self.main_app.validate_paths(): return
        
        config = {
            'source_path': self.main_app.txt_source.text(),
            'dest_folder': self.main_app.txt_dest.text(),
            'header_row': self.main_app.spin_header.value(),
            'include_subs': self.main_app.chk_sub.isChecked(),
            'sk1': self.sk1.text().strip(), 'sk2': self.sk2.text().strip(), 'sk3': self.sk3.text().strip(),
            'dk1': self.dk1.text().strip(), 'dk2': self.dk2.text().strip(), 'dk3': self.dk3.text().strip(),
            'mappings': []
        }
        
        for row in self.mapping_rows:
            s = row.cb_src.currentText().strip()
            d = row.cb_dest.currentText().strip()
            if s and d:
                config['mappings'].append((s, d))
                
        if not config['mappings']:
            QMessageBox.warning(self, "Input", "No mappings defined.")
            return

        self.btn_run.setEnabled(False)
        self.progress.setValue(0)
        
        self.worker = UpdateWorker(config)
        self.worker.log_signal.connect(self.main_app.log)
        self.worker.progress_signal.connect(self.progress.setValue)
        self.worker.error_signal.connect(self.on_process_error)
        self.worker.finished_signal.connect(self.on_process_complete)
        self.worker.start()

class TabInsertionUtility(QWidget):
    def __init__(self, parent_app):
        super().__init__()
        self.main_app = parent_app
        self.mapping_rows = []
        self.setup_ui()
        
    def setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setSpacing(10)
        
        lbl_info = QLabel("2. Column Insertion Configuration")
        lbl_info.setObjectName("SectionHeader")
        layout.addWidget(lbl_info)
        
        self.scroll_area = QScrollArea()
        self.scroll_area.setWidgetResizable(True)
        self.scroll_content = QWidget()
        self.scroll_content.setStyleSheet("background-color: #FFFFFF;")
        self.scroll_layout = QVBoxLayout(self.scroll_content)
        self.scroll_layout.setAlignment(Qt.AlignmentFlag.AlignTop)
        self.scroll_layout.setSpacing(0)
        self.scroll_area.setWidget(self.scroll_content)
        
        layout.addWidget(self.scroll_area, 1)
        
        h_add = QHBoxLayout()
        self.btn_add = QPushButton("+ Add Column Insertion")
        self.btn_add.setFixedWidth(200)
        self.btn_add.clicked.connect(self.add_mapping)
        self.btn_add.setVisible(False) 
        h_add.addWidget(self.btn_add)
        h_add.addStretch()
        layout.addLayout(h_add)
        
        v_run = QVBoxLayout()
        self.btn_run = QPushButton("Run Column Insertion")
        self.btn_run.setObjectName("RunBtn")
        self.btn_run.setMinimumHeight(45)
        self.btn_run.clicked.connect(self.run_process)
        self.progress = QProgressBar()
        self.progress.setFixedHeight(12)
        self.progress.setTextVisible(False)
        self.progress.setStyleSheet("""
            QProgressBar { border-radius: 2px; border: 1px solid #CCC; background: #E0E0E0; } 
            QProgressBar::chunk { background-color: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #0074D9, stop:1 #2ECC71); border-radius: 2px; }
        """)

        v_run.addWidget(self.btn_run)
        v_run.addWidget(self.progress)
        layout.addLayout(v_run)
        
        for _ in range(10): self.add_mapping()

    def add_mapping(self):
        row = InsertionMappingRow(self.main_app) 
        row.cb_src.addItems(self.main_app.source_headers)
        row.cb_src.setCurrentIndex(-1)
        row.cb_anchor.addItems(self.main_app.dest_headers)
        row.cb_anchor.setCurrentIndex(-1)
        row.btn_remove.clicked.connect(lambda: self.remove_mapping(row))
        self.scroll_layout.addWidget(row)
        self.mapping_rows.append(row)
        return row

    def remove_mapping(self, row):
        self.scroll_layout.removeWidget(row)
        row.setParent(None)
        if row in self.mapping_rows:
            self.mapping_rows.remove(row)

    def update_dropdowns(self):
        for row in self.mapping_rows:
            curr_src = row.cb_src.currentText()
            curr_anchor = row.cb_anchor.currentText()
            
            row.cb_src.clear(); 
            row.cb_src.addItems(self.main_app.source_headers)
            row.cb_src.setCurrentText(curr_src)
            
            row.cb_anchor.clear()
            row.cb_anchor.addItems(self.main_app.dest_headers)
            
            if curr_anchor in self.main_app.dest_headers:
                 row.cb_anchor.setCurrentText(curr_anchor)
            else:
                 row.cb_anchor.setCurrentIndex(-1) 
                 
            row.validate_input(curr_src)

    def on_process_complete(self):
        self.btn_run.setEnabled(True)
        self.progress.setValue(100)
        QMessageBox.information(self, "Success", "Column Insertion Process Completed Successfully!")

    def on_process_error(self, msg):
        self.btn_run.setEnabled(True)
        self.progress.setValue(0)
        QMessageBox.critical(self, "Error", msg)

    def run_process(self):
        if not self.main_app.validate_paths(): return
        
        pairs = []
        for row in self.mapping_rows:
            src = row.cb_src.currentText().strip()
            anchor = row.cb_anchor.currentText().strip()
            pos = "After"
            if row.rb_before.isChecked(): pos = "Before"
            elif row.rb_at_last.isChecked(): pos = "At end" 
            
            if src:
                if pos != "At end" and not anchor: continue 
                pairs.append({'src': src, 'anchor': anchor, 'pos': pos})

        if not pairs:
            QMessageBox.warning(self, "Input", "No valid insertions defined.")
            return
            
        self.btn_run.setEnabled(False)
        self.progress.setValue(0)
        
        self.worker = InsertionWorker(
            self.main_app.txt_source.text(),
            self.main_app.txt_dest.text(),
            pairs,
            self.main_app.spin_header.value(),
            include_subs=self.main_app.chk_sub.isChecked() 
        )
        self.worker.log_signal.connect(self.main_app.log)
        self.worker.progress_signal.connect(self.progress.setValue)
        self.worker.error_signal.connect(self.on_process_error)
        self.worker.finished_signal.connect(self.on_process_complete)
        self.worker.start()

class TabDateFormatUtility(QWidget):
    def __init__(self, parent_app):
        super().__init__()
        self.main_app = parent_app
        self.mapping_rows = []
        self.setup_ui()
        
    def setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setSpacing(10)
        
        lbl_info = QLabel("2. Date Formatting Configuration")
        lbl_info.setObjectName("SectionHeader")
        layout.addWidget(lbl_info)
        
        self.scroll_area = QScrollArea()
        self.scroll_area.setWidgetResizable(True)
        self.scroll_content = QWidget()
        self.scroll_content.setStyleSheet("background-color: #FFFFFF;")
        self.scroll_layout = QVBoxLayout(self.scroll_content)
        self.scroll_layout.setAlignment(Qt.AlignmentFlag.AlignTop)
        self.scroll_layout.setSpacing(0)
        self.scroll_area.setWidget(self.scroll_content)
        
        layout.addWidget(self.scroll_area, 1)
        
        v_run = QVBoxLayout()
        self.btn_run = QPushButton("Run Date Formatting")
        self.btn_run.setObjectName("RunBtn")
        self.btn_run.setMinimumHeight(45)
        self.btn_run.clicked.connect(self.run_process)
        
        self.progress = QProgressBar()
        self.progress.setFixedHeight(12)
        self.progress.setTextVisible(False)
        self.progress.setStyleSheet("""
            QProgressBar { border-radius: 2px; border: 1px solid #CCC; background: #E0E0E0; } 
            QProgressBar::chunk { background-color: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #8E44AD, stop:1 #9B59B6); border-radius: 2px; }
        """)

        v_run.addWidget(self.btn_run)
        v_run.addWidget(self.progress)
        layout.addLayout(v_run)
        
        for _ in range(10): self.add_mapping()

    def add_mapping(self):
        row = DateMappingRow(self.main_app)
        row.cb_col.addItems(self.main_app.dest_headers)
        row.cb_col.setCurrentIndex(-1)
        row.btn_remove.clicked.connect(lambda: self.remove_mapping(row))
        self.scroll_layout.addWidget(row)
        self.mapping_rows.append(row)
        return row

    def remove_mapping(self, row):
        self.scroll_layout.removeWidget(row)
        row.setParent(None)
        if row in self.mapping_rows:
            self.mapping_rows.remove(row)

    def update_dropdowns(self):
        for row in self.mapping_rows:
            curr_col = row.cb_col.currentText()
            row.cb_col.clear()
            row.cb_col.addItems(self.main_app.dest_headers)
            row.cb_col.setCurrentText(curr_col)

    def on_process_complete(self):
        self.btn_run.setEnabled(True)
        self.progress.setValue(100)
        QMessageBox.information(self, "Success", "Date Formatting Completed!")

    def on_process_error(self, msg):
        self.btn_run.setEnabled(True)
        self.progress.setValue(0)
        QMessageBox.critical(self, "Error", msg)

    def run_process(self):
        if not self.main_app.validate_paths(): return
        
        config = {
            'dest_folder': self.main_app.txt_dest.text(),
            'header_row': self.main_app.spin_header.value(),
            'include_subs': self.main_app.chk_sub.isChecked(),
            'mappings': []
        }
        
        for row in self.mapping_rows:
            col = row.cb_col.currentText().strip()
            fmt = row.cb_fmt.currentText().strip()
            if col and fmt:
                config['mappings'].append((col, fmt))
                
        if not config['mappings']:
            QMessageBox.warning(self, "Input", "No date rules defined.")
            return

        self.btn_run.setEnabled(False)
        self.progress.setValue(0)
        
        self.worker = DateFormatterWorker(config)
        self.worker.log_signal.connect(self.main_app.log)
        self.worker.progress_signal.connect(self.progress.setValue)
        self.worker.error_signal.connect(self.on_process_error)
        self.worker.finished_signal.connect(self.on_process_complete)
        self.worker.start()

class TabDropdownUtility(QWidget):
    def __init__(self, parent_app):
        super().__init__()
        self.main_app = parent_app
        self.mapping_rows = []
        self.setup_ui()
        
    def setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setSpacing(10)
        
        lbl_info = QLabel("2. Dropdown Validation Configuration")
        lbl_info.setObjectName("SectionHeader")
        layout.addWidget(lbl_info)
        
        self.scroll_area = QScrollArea()
        self.scroll_area.setWidgetResizable(True)
        self.scroll_content = QWidget()
        self.scroll_content.setStyleSheet("background-color: #FFFFFF;")
        self.scroll_layout = QVBoxLayout(self.scroll_content)
        self.scroll_layout.setAlignment(Qt.AlignmentFlag.AlignTop)
        self.scroll_layout.setSpacing(0)
        self.scroll_area.setWidget(self.scroll_content)
        
        layout.addWidget(self.scroll_area, 1)
        
        v_run = QVBoxLayout()
        self.btn_run = QPushButton("Run Insert Dropdowns")
        self.btn_run.setObjectName("RunBtn")
        self.btn_run.setMinimumHeight(45)
        self.btn_run.clicked.connect(self.run_process)
        
        self.progress = QProgressBar()
        self.progress.setFixedHeight(12)
        self.progress.setTextVisible(False)
        self.progress.setStyleSheet("""
            QProgressBar { border-radius: 2px; border: 1px solid #CCC; background: #E0E0E0; } 
            QProgressBar::chunk { background-color: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #E67E22, stop:1 #D35400); border-radius: 2px; }
        """)

        v_run.addWidget(self.btn_run)
        v_run.addWidget(self.progress)
        layout.addLayout(v_run)
        
        for _ in range(10): 
            self.add_mapping()

    def add_mapping(self):
        row = DropdownMappingRow()
        row.cb_col.addItems(self.main_app.dest_headers)
        row.cb_col.setCurrentIndex(-1)
        row.btn_remove.clicked.connect(lambda: self.clear_mapping(row))
        self.scroll_layout.addWidget(row)
        self.mapping_rows.append(row)
        return row

    def clear_mapping(self, row):
        row.cb_col.setCurrentIndex(-1)
        row.txt_vals.clear()
        row.cb_delim.setCurrentIndex(0)

    def update_dropdowns(self):
        for row in self.mapping_rows:
            curr_col = row.cb_col.currentText()
            row.cb_col.clear()
            row.cb_col.addItems(self.main_app.dest_headers)
            row.cb_col.setCurrentText(curr_col)

    def on_process_complete(self):
        self.btn_run.setEnabled(True)
        self.progress.setValue(100)
        QMessageBox.information(self, "Success", "Dropdown Validation Applied Successfully!")

    def on_process_error(self, msg):
        self.btn_run.setEnabled(True)
        self.progress.setValue(0)
        QMessageBox.critical(self, "Error", msg)

    def run_process(self):
        if not self.main_app.validate_paths(): return
        
        config = {
            'dest_folder': self.main_app.txt_dest.text(),
            'header_row': self.main_app.spin_header.value(),
            'include_subs': self.main_app.chk_sub.isChecked(),
            'mappings': []
        }
        
        for row in self.mapping_rows:
            col = row.cb_col.currentText().strip()
            vals = row.txt_vals.text().strip()
            delim = row.cb_delim.currentText()
            if col and vals:
                config['mappings'].append((col, vals, delim))
                
        if not config['mappings']:
            QMessageBox.warning(self, "Input", "No dropdown rules defined.")
            return

        self.btn_run.setEnabled(False)
        self.progress.setValue(0)
        
        self.worker = DropdownWorker(config)
        self.worker.log_signal.connect(self.main_app.log)
        self.worker.progress_signal.connect(self.progress.setValue)
        self.worker.error_signal.connect(self.on_process_error)
        self.worker.finished_signal.connect(self.on_process_complete)
        self.worker.start()

# =========================================================
#  MAIN WINDOW
# =========================================================
class XcelAgiliteUnifiedApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("ST XcelAgilite 2.0")
        self.source_headers = []
        self.dest_headers = []
        self.mapping_df = None
        
        self.apply_styles()
        self.init_ui()
        self.log("System Ready. Select files to begin.")
        self.showMaximized()

    def apply_styles(self):
        self.setStyleSheet("""
            /* MAIN WINDOW */
            QMainWindow { background-color: #F0F4F8; }
            
            /* LABELS */
            QLabel { font-family: 'Segoe UI'; font-size: 11px; color: #001F3F; }
            QLabel#SectionHeader { font-family: 'Segoe UI'; font-size: 13px; font-weight: bold; color: #001F3F; }
            
            /* INPUTS */
            QLineEdit, QComboBox { 
                border: 1px solid #B0C4DE; 
                border-radius: 4px; 
                padding: 5px; 
                background: #FFFFFF; 
                font-size: 11px; 
                min-height: 22px;
            }
            QLineEdit:focus, QComboBox:focus { border: 1px solid #001F3F; }

            /* BUTTONS - GENERAL */
            QPushButton { 
                border: 1px solid #B0C4DE; 
                border-radius: 4px; 
                background: #FFFFFF; 
                padding: 5px 15px; 
                font-size: 11px; 
                color: #001F3F;
                min-height: 22px;
            }
            QPushButton:hover { background: #E6E6E6; border-color: #001F3F; }
            
            /* BUTTONS - PRIMARY SETUP */
            QGroupBox#SetupGroup QPushButton {
                background-color: #001F3F; /* Navy */
                color: #FFFFFF; /* White Text */
                border: 1px solid #001F3F; 
            }
            QGroupBox#SetupGroup QPushButton:hover {
                background-color: #003366; 
                border: 1px solid #003366;
            }
            
            /* BUTTON WITH DROPDOWN (TARGET BROWSE) */
            QPushButton::menu-indicator {
                subcontrol-origin: padding;
                subcontrol-position: center right;
                right: 8px; 
                width: 8px;
            }

            /* RUN BUTTON */
            QPushButton#RunBtn { 
                background-color: #001F3F; 
                color: #FFFFFF; 
                font-weight: bold; 
                font-size: 13px; 
                border-radius: 5px; 
            }
            QPushButton#RunBtn:hover { background-color: #003366; }

            /* REMOVE BUTTON */
            QPushButton#RemoveBtn { 
                background-color: transparent; 
                color: #C0392B; 
                border: 1px solid #E6B0AA; 
                border-radius: 3px; 
                font-weight: 900; 
                font-size: 14px; 
                padding: 0px; 
            }

            /* FRAMES & GROUPS */
            QFrame#RowFrame { border: none; border-bottom: 1px solid #EEE; }
            QFrame#KeyFrame { background-color: #EBF5FB; border: 1px solid #B0C4DE; border-radius: 6px; }
            
            QGroupBox { 
                background-color: #FFFFFF; 
                font-weight: bold; 
                border: 1px solid #B0C4DE; 
                border-radius: 6px; 
                margin-top: 5px;    
                padding-top: 10px; 
                padding-bottom: 5px;
            }
            QGroupBox::title { subcontrol-origin: margin; left: 15px; padding: 0 5px; color: #001F3F; }
            
            /* TABS */
            QTabWidget::pane { border: 1px solid #B0C4DE; top: -1px; background: #FFFFFF; }
            QTabBar::tab { background: #E0E6ED; border: 1px solid #B0C4DE; padding: 8px 20px; color: #555; }
            QTabBar::tab:selected { background: #FFFFFF; border-bottom-color: #FFFFFF; font-weight: bold; color: #001F3F; }
        """)

    def init_ui(self):
        main_widget = QWidget()
        self.setCentralWidget(main_widget)
        main_layout = QVBoxLayout(main_widget)
        main_layout.setContentsMargins(15, 15, 15, 15)
        main_layout.setSpacing(8) 
        
        # --- TITLE ---
        title = QLabel("ST XcelAgilite")
        title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        title.setStyleSheet("font-family: 'Recoleta'; font-size: 28px; font-weight: bold; color: #001F3F; margin-bottom: 2px;")
        main_layout.addWidget(title)
        
        # --- SETUP SECTION ---
        grp_setup = QGroupBox("1. Primary Setup")
        grp_setup.setObjectName("SetupGroup")
        
        l_setup = QGridLayout()
        l_setup.setContentsMargins(15, 5, 15, 5) 
        l_setup.setVerticalSpacing(4) 
        l_setup.setHorizontalSpacing(10) 
        l_setup.setColumnStretch(1, 5)    

        BTN_WIDTH = 80 

        # ROW 0: Source File
        lbl_src = QLabel("Source File:")
        l_setup.addWidget(lbl_src, 0, 0, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        
        self.txt_source = QLineEdit()
        self.txt_source.setPlaceholderText("Select the source Excel file...")
        self.txt_source.textChanged.connect(self.scan_headers)
        l_setup.addWidget(self.txt_source, 0, 1, Qt.AlignmentFlag.AlignVCenter)
        
        btn_src = QPushButton("Browse")
        btn_src.setFixedWidth(BTN_WIDTH)
        btn_src.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_src.clicked.connect(lambda: self.browse_file(self.txt_source))
        l_setup.addWidget(btn_src, 0, 2, Qt.AlignmentFlag.AlignVCenter)
        
        # ROW 1: Target (File or Folder)
        lbl_dest = QLabel("Target:")
        l_setup.addWidget(lbl_dest, 1, 0, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        
        self.txt_dest = QLineEdit()
        self.txt_dest.setPlaceholderText("Select destination folder or file...")
        self.txt_dest.textChanged.connect(self.scan_headers)
        l_setup.addWidget(self.txt_dest, 1, 1, Qt.AlignmentFlag.AlignVCenter)
        
        h_dest_ctrl = QHBoxLayout()
        h_dest_ctrl.setSpacing(10)
        h_dest_ctrl.setContentsMargins(0, 0, 0, 0)
        
        self.btn_dest = QPushButton("Browse")
        self.btn_dest.setFixedWidth(BTN_WIDTH)
        self.btn_dest.setCursor(Qt.CursorShape.PointingHandCursor)
        
        dest_menu = QMenu(self)
        dest_menu.addAction("Select Folder", lambda: self.browse_dest(self.txt_dest, "folder"))
        dest_menu.addAction("Select Single File", lambda: self.browse_dest(self.txt_dest, "file"))
        self.btn_dest.setMenu(dest_menu)
        
        self.chk_sub = QCheckBox("Subfolders")
        self.chk_sub.setChecked(True)
        self.chk_sub.setCursor(Qt.CursorShape.PointingHandCursor)
        
        h_dest_ctrl.addWidget(self.btn_dest)
        h_dest_ctrl.addWidget(self.chk_sub)
        l_setup.addLayout(h_dest_ctrl, 1, 2, Qt.AlignmentFlag.AlignVCenter)
        
        # ROW 2: Mapping File
        lbl_map = QLabel("Mapping File:")
        l_setup.addWidget(lbl_map, 2, 0, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        
        self.txt_map = QLineEdit()
        self.txt_map.setPlaceholderText("Path to column mapping .xlsx...")
        l_setup.addWidget(self.txt_map, 2, 1, Qt.AlignmentFlag.AlignVCenter)
        
        h_map_ctrl = QHBoxLayout()
        h_map_ctrl.setSpacing(10)
        h_map_ctrl.setContentsMargins(0, 0, 0, 0)
        
        btn_map_browse = QPushButton("Browse")
        btn_map_browse.setFixedWidth(BTN_WIDTH)
        btn_map_browse.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_map_browse.clicked.connect(lambda: self.browse_file(self.txt_map))
        
        btn_map_load = QPushButton("Load")
        btn_map_load.setFixedWidth(BTN_WIDTH)
        btn_map_load.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_map_load.clicked.connect(self.load_mapping_file)
        
        h_map_ctrl.addWidget(btn_map_browse)
        h_map_ctrl.addWidget(btn_map_load)
        l_setup.addLayout(h_map_ctrl, 2, 2, Qt.AlignmentFlag.AlignVCenter)
        
        # ROW 3: Scenario & Header Row
        lbl_scen = QLabel("Scenario / Label:")
        l_setup.addWidget(lbl_scen, 3, 0, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        
        self.combo_scenario = QComboBox()
        self.combo_scenario.currentIndexChanged.connect(self.on_scenario_changed)
        l_setup.addWidget(self.combo_scenario, 3, 1, Qt.AlignmentFlag.AlignVCenter)
        
        h_header_ctrl = QHBoxLayout()
        h_header_ctrl.setContentsMargins(0, 0, 0, 0)
        h_header_ctrl.addWidget(QLabel("Header Row:"))
        
        self.spin_header = QSpinBox()
        self.spin_header.setRange(1, 100)
        self.spin_header.setValue(12)
        self.spin_header.valueChanged.connect(self.scan_headers)
        
        h_header_ctrl.addWidget(self.spin_header, 1) 
        
        l_setup.addLayout(h_header_ctrl, 3, 2, Qt.AlignmentFlag.AlignVCenter)
        
        grp_setup.setLayout(l_setup)
        main_layout.addWidget(grp_setup)
        
        # --- TABS ---
        self.tabs = QTabWidget()
        self.tab_update = TabUpdateUtility(self)
        self.tab_insert = TabInsertionUtility(self)
        self.tab_date = TabDateFormatUtility(self) 
        self.tab_dropdown = TabDropdownUtility(self)

        self.tabs.addTab(self.tab_update, "Update Excel")
        self.tabs.addTab(self.tab_insert, "Insert Column")
        self.tabs.addTab(self.tab_date, "Date Formatting") 
        self.tabs.addTab(self.tab_dropdown, "Insert Dropdown")
        main_layout.addWidget(self.tabs)
        
        # --- LOGGING AREA ---
        self.txt_log = QTextEdit()
        self.txt_log.setFixedHeight(80)
        self.txt_log.setPlaceholderText("Process logs will appear here...")
        self.txt_log.setStyleSheet("color: #333; font-size: 10px; background-color: #FAFAFA; border: 1px solid #CCC;")
        main_layout.addWidget(self.txt_log)
        
    def log(self, msg):
        self.txt_log.append(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}")

    def browse_file(self, line_edit):
        f, _ = QFileDialog.getOpenFileName(self, "Select File", "", "Excel Files (*.xlsx)")
        if f: line_edit.setText(f)

    def browse_dest(self, line_edit, mode):
        if mode == "folder":
            d = QFileDialog.getExistingDirectory(self, "Select Folder")
            if d: 
                line_edit.setText(d)
                self.chk_sub.setEnabled(True)
        else:
            f, _ = QFileDialog.getOpenFileName(self, "Select Target Excel File", "", "Excel Files (*.xlsx)")
            if f:
                line_edit.setText(f)
                self.chk_sub.setChecked(False)
                self.chk_sub.setEnabled(False) 

    def validate_paths(self):
        if not os.path.exists(self.txt_source.text()):
            if self.tabs.currentIndex() == 0: 
                 QMessageBox.critical(self, "Error", "Invalid Source File")
                 return False
        if not os.path.exists(self.txt_dest.text()):
            QMessageBox.critical(self, "Error", "Invalid Target path")
            return False
        return True

    def scan_headers(self):
        src_p = self.txt_source.text()
        dest_p = self.txt_dest.text()
        h_idx = self.spin_header.value() - 1
        
        if os.path.exists(src_p):
            try:
                df = pd.read_excel(src_p, header=h_idx, nrows=0) 
                self.source_headers = sorted([str(c) for c in df.columns if "Unnamed" not in str(c)])
            except: 
                pass 

        self.dest_headers = set()
        if os.path.exists(dest_p):
            try:
                target_files = []
                if os.path.isfile(dest_p):
                    target_files = [dest_p]
                else:
                    include_subs = self.chk_sub.isChecked() if hasattr(self, 'chk_sub') else False
                    pattern = "**/*.xlsx" if include_subs else "*.xlsx"
                    target_files = glob.glob(os.path.join(dest_p, pattern), recursive=include_subs)
                
                target_files = [f for f in target_files if not os.path.basename(f).startswith("~$") and not os.path.basename(f).startswith("Log_")]
                
                if target_files:
                    sample = target_files[0]
                    try:
                        df = pd.read_excel(sample, header=h_idx, nrows=0)
                        for col in df.columns:
                            s = str(col).strip()
                            if s and "Unnamed" not in s: self.dest_headers.add(s)
                    except:
                        wb = load_workbook(sample, read_only=True)
                        ws = wb.active
                        for cell in ws[h_idx + 1]:
                            if cell.value: self.dest_headers.add(str(cell.value).strip())
                        wb.close()
            except Exception as e:
                self.log(f"Header scan warning: {e}")
            
            self.dest_headers = sorted(list(self.dest_headers))
        
        if self.dest_headers:
            self.tab_update.update_dropdowns()
            self.tab_insert.update_dropdowns()
            self.tab_date.update_dropdowns()
            self.tab_dropdown.update_dropdowns()

    def load_mapping_file(self):
        path = self.txt_map.text()
        if not os.path.exists(path): 
             self.log("Mapping file path invalid.")
             return
        
        if not self.dest_headers:
             QMessageBox.warning(self, "Setup Error", 
                 "No destination headers detected!\n\nPlease check:\n1. Is the 'Target' path correct?\n2. Is the 'Header Row' number correct (currently " + str(self.spin_header.value()) + ")?")
             return
        
        try:
            self.mapping_df = pd.read_excel(path, dtype=str)
            self.mapping_df.columns = [normalize(c) for c in self.mapping_df.columns]
            
            col_fname = normalize("Source File Name")
            if col_fname in self.mapping_df.columns:
                scenarios = sorted(self.mapping_df[col_fname].dropna().unique())
                self.combo_scenario.blockSignals(True)
                self.combo_scenario.clear()
                self.combo_scenario.addItems(scenarios)
                self.combo_scenario.setCurrentIndex(-1)
                self.combo_scenario.blockSignals(False)
                
                self.log("Mapping file loaded. Please select a Scenario.")
                QMessageBox.information(self, "Success", "Mapping File Loaded Successfully!")
            else:
                self.log("Mapping file invalid: Missing 'Source File Name' column.")
        except Exception as e:
            self.log(f"Error loading mapping: {e}")

    def on_scenario_changed(self):
        scenario = self.combo_scenario.currentText()
        if not scenario or self.mapping_df is None: return
        
        col_fname = normalize("Source File Name")
        rows = self.mapping_df[self.mapping_df[col_fname] == scenario]
        if rows.empty: return
        
        # 1. Update Tab Detection
        if normalize("Source Key 1") in self.mapping_df.columns:
            first = rows.iloc[0]
            def get_val(c): 
                v = first.get(normalize(c), "")
                v_str = str(v).strip()
                if not v_str or v_str.lower() in ('nan', 'none', '<na>', 'nat'): return ""
                return v_str
            
            self.tab_update.sk1.setText(get_val("Source Key 1"))
            self.tab_update.sk2.setText(get_val("Source Key 2"))
            self.tab_update.sk3.setText(get_val("Source Key 3"))
            self.tab_update.update_combined_keys()

            self.tab_update.dk1.setText(get_val("Destination Key 1"))
            self.tab_update.dk2.setText(get_val("Destination Key 2"))
            self.tab_update.dk3.setText(get_val("Destination Key 3"))
            
            while self.tab_update.mapping_rows:
                self.tab_update.remove_mapping(self.tab_update.mapping_rows[0])
                
            for _, r in rows.iterrows():
                s = str(r.get(normalize("Source Column Name"), "")).strip()
                d = str(r.get(normalize("Destination Column Name"), "")).strip()
                if s.lower() == 'nan': s = ""
                if d.lower() == 'nan': d = ""
                
                if s and d:
                    row = self.tab_update.add_mapping()
                    row.cb_src.setCurrentText(s)
                    row.cb_dest.setCurrentText(d)
            
            for _ in range(10 - len(self.tab_update.mapping_rows)): self.tab_update.add_mapping()
            self.tabs.setCurrentWidget(self.tab_update)

        # 2. Insert Tab Detection
        elif normalize("Insert Column Name") in self.mapping_df.columns:
            while self.tab_insert.mapping_rows:
                self.tab_insert.remove_mapping(self.tab_insert.mapping_rows[0])

            col_new = normalize("Insert Column Name")
            col_anchor = normalize("Anchor Column Name")
            col_pos = normalize("Position")
            
            ins_rows = rows.dropna(subset=[col_new]).drop_duplicates()

            for _, r in ins_rows.iterrows():
                new_col = str(r.get(col_new, "")).strip()
                anchor = str(r.get(col_anchor, "")).strip()
                pos = str(r.get(col_pos, "After")).strip()

                if new_col.lower() == 'nan' or not new_col: continue
                if anchor.lower() == 'nan': anchor = ""
                
                row = self.tab_insert.add_mapping()
                row.cb_src.setCurrentText(new_col)
                row.cb_anchor.setCurrentText(anchor)
                
                if "Before" in pos: row.rb_before.setChecked(True)
                elif "end" in pos.lower(): row.rb_at_last.setChecked(True)
                else: row.rb_after.setChecked(True)

            for _ in range(10 - len(self.tab_insert.mapping_rows)): self.tab_insert.add_mapping()
            self.tabs.setCurrentWidget(self.tab_insert)

        # 3. Date Tab Detection
        elif normalize("Date Column") in self.mapping_df.columns:
            while self.tab_date.mapping_rows:
                self.tab_date.remove_mapping(self.tab_date.mapping_rows[0])
            
            col_date_target = normalize("Date Column")
            col_date_fmt = normalize("Date Format")
            
            date_rows = rows.dropna(subset=[col_date_target]).drop_duplicates()
            
            for _, r in date_rows.iterrows():
                dc = str(r.get(col_date_target, "")).strip()
                dfmt = str(r.get(col_date_fmt, "")).strip()
                
                if dc.lower() == 'nan': continue
                if dfmt.lower() == 'nan': dfmt = ""

                if dc and dfmt:
                    row = self.tab_date.add_mapping()
                    row.cb_col.setCurrentText(dc)
                    row.cb_fmt.setCurrentText(dfmt)

            for _ in range(10 - len(self.tab_date.mapping_rows)): self.tab_date.add_mapping()
            self.tabs.setCurrentWidget(self.tab_date)

        # 4. Dropdown Tab Detection
        elif normalize("Dropdown Target Column") in self.mapping_df.columns:
            for r in self.tab_dropdown.mapping_rows:
                self.tab_dropdown.clear_mapping(r)
            
            col_dd_target = normalize("Dropdown Target Column")
            col_dd_vals = normalize("Dropdown Values")
            col_dd_delim = normalize("Delimiter")
            
            dd_rows = rows.dropna(subset=[col_dd_target]).drop_duplicates()
            
            idx = 0
            for _, r in dd_rows.iterrows():
                if idx >= 10: break # Enforce max 10 rows
                
                target = str(r.get(col_dd_target, "")).strip()
                vals = str(r.get(col_dd_vals, "")).strip()
                delim = str(r.get(col_dd_delim, ",")).strip()
                
                if target.lower() == 'nan': continue
                if vals.lower() == 'nan': vals = ""
                if delim.lower() == 'nan' or not delim: delim = ","

                if target and vals:
                    row = self.tab_dropdown.mapping_rows[idx]
                    row.cb_col.setCurrentText(target)
                    row.txt_vals.setText(vals)
                    row.cb_delim.setCurrentText(delim)
                    idx += 1

            self.tabs.setCurrentWidget(self.tab_dropdown)


# =========================================================
#  MAIN ENTRY POINT
# =========================================================
def main():
    app = QApplication(sys.argv)
    app.setFont(QFont("Segoe UI", 9))
    
    if getattr(sys, 'frozen', False):
        current_name = os.path.basename(sys.executable)
    else:
        current_name = os.path.basename(sys.argv[0])
        
    required_name = "XcelAgilite 2.0"
    
    if required_name.lower() not in current_name.lower():
        msg = QMessageBox()
        msg.setIcon(QMessageBox.Icon.Warning)
        msg.setWindowTitle("Version Mismatch Warning")
        msg.setText(f"<b>Application Name Mismatch!</b><br><br>"
                    f"Current Name: {current_name}<br>"
                    f"Required Name: {required_name}<br><br>"
                    f"You may be using an outdated or unauthorized version.")
        
        msg.setInformativeText("Please download the latest official version from:")
        msg.setDetailedText("Download Location:\nhttps://stmicroelectronics.sharepoint.com/teams/XcelAgilite")
        msg.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        
        btn_continue = msg.addButton("Continue Anyway", QMessageBox.ButtonRole.AcceptRole)
        btn_exit = msg.addButton("Exit", QMessageBox.ButtonRole.RejectRole)
        
        msg.exec()
        
        if msg.clickedButton() == btn_exit:
            sys.exit(0)

    # --- SPLASH SCREEN ---
    splash_path = os.path.join(os.getcwd(), "logo.png")
    if os.path.exists(splash_path):
        pixmap = QPixmap(splash_path)
        pixmap = pixmap.scaled(187, 109, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
        splash = QSplashScreen(pixmap, Qt.WindowType.WindowStaysOnTopHint)
        splash.setMask(pixmap.mask())
        splash.show()
        app.processEvents()
    else:
        splash = None

    def start_app():
        global window
        window = XcelAgiliteUnifiedApp()
        window.showMaximized()
        if splash: splash.finish(window)

    QTimer.singleShot(2000, start_app)
    sys.exit(app.exec())

if __name__ == "__main__":
    main()
