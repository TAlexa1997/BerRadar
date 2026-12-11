from copy import copy
import os
from pathlib import Path
import re
import shutil
import sys
import tempfile
import time
import openpyxl
import openpyxl.styles
import pandas as pd
import pythoncom
import win32com.client as win32

if hasattr(sys.stdout, "reconfigure"):
  sys.stdout.reconfigure(encoding="utf-8", errors="replace", line_buffering=True)
if hasattr(sys.stderr, "reconfigure"):
  sys.stderr.reconfigure(encoding="utf-8", errors="replace", line_buffering=True)

bemeneti_mappa = os.environ.get("BER_INPUT_DIR", str(Path.cwd()))
kimeneti_mappa = os.environ.get("BER_OUTPUT_DIR", str(Path.cwd()))
root_path = Path(bemeneti_mappa)
output_dir = Path(kimeneti_mappa)
output_dir.mkdir(parents=True, exist_ok=True)

combined_path = output_dir / "BerRadar_osszesitett_jelentes.xlsx"
template_sheet_name = "Személyi jellegű ktg összesítő"
result_sheet_name = "Összesített"
source_sheet_name = "Személyi jell ktgek összesítője"

# Helyi gyorsítótár a kimeneti mappában (hálózati fagyás és kvóta elkerülése)
converted_dir = output_dir / "_Konvertalt_Ideiglenes"
converted_dir.mkdir(parents=True, exist_ok=True)

_ILLEGAL_EXCEL_RE = re.compile(
    r"[\x00-\x08\x0b\x0c\x0e-\x1f\ue000-\uf8ff]"
)


def log(msg: str):
  print(msg, flush=True)


def sanitize_text(val):
  if isinstance(val, str):
    return _ILLEGAL_EXCEL_RE.sub("", val)
  return val


def _copy_sheet(src_ws, dst_ws, style_max_row=4):
  dst_ws.views.sheetView[0].showGridLines = src_ws.views.sheetView[0].showGridLines

  for col_letter, dim in src_ws.column_dimensions.items():
    if dim.width is not None:
      dst_ws.column_dimensions[col_letter].width = dim.width
    dst_ws.column_dimensions[col_letter].hidden = dim.hidden

  for row_idx, dim in src_ws.row_dimensions.items():
    if row_idx <= style_max_row and dim.height is not None:
      dst_ws.row_dimensions[row_idx].height = dim.height
    dst_ws.row_dimensions[row_idx].hidden = dim.hidden

  # Csak az első 4 fejlécsornál másolunk stílust, az adatsorokat értékként írjuk (nem fagy le nagy táblánál)
  for r_idx, row in enumerate(src_ws.iter_rows(values_only=False), start=1):
    if r_idx <= style_max_row:
      for c_idx, s_cell in enumerate(row, start=1):
        d_cell = dst_ws.cell(
            row=r_idx, column=c_idx, value=sanitize_text(s_cell.value)
        )
        if s_cell.has_style:
          d_cell.font = copy(s_cell.font)
          d_cell.fill = copy(s_cell.fill)
          d_cell.border = copy(s_cell.border)
          d_cell.alignment = copy(s_cell.alignment)
          d_cell.number_format = s_cell.number_format
    else:
      dst_ws.append([sanitize_text(c.value) for c in row])

  for merged_range in src_ws.merged_cells.ranges:
    dst_ws.merge_cells(str(merged_range))


def write_sheet_to_combined(
    populated_ws, target_sheet_name, target_file, retries=10, delay=0.25
):
  last_err = None
  for _ in range(retries):
    try:
      if target_file.exists():
        dst_wb = openpyxl.load_workbook(target_file)
      else:
        dst_wb = openpyxl.Workbook()
        if len(dst_wb.sheetnames) == 1 and dst_wb.active.title == "Sheet":
          dst_wb.active.title = target_sheet_name
          _copy_sheet(populated_ws, dst_wb.active)
          dst_wb.save(target_file)
          dst_wb.close()
          return

      if target_sheet_name in dst_wb.sheetnames:
        del dst_wb[target_sheet_name]

      new_ws = dst_wb.create_sheet(title=target_sheet_name)
      _copy_sheet(populated_ws, new_ws)

      if "Sheet" in dst_wb.sheetnames and len(dst_wb.sheetnames) > 1:
        ws_def = dst_wb["Sheet"]
        if (
            ws_def.max_row == 1
            and ws_def.max_column == 1
            and ws_def["A1"].value is None
        ):
          del dst_wb["Sheet"]

      dst_wb.save(target_file)
      dst_wb.close()
      return
    except PermissionError as e:
      last_err = e
      time.sleep(delay)

  raise PermissionError(f"Nem sikerült menteni ide ({target_file}): {last_err}")


if not combined_path.exists():
  log(f"HIBA: A közös munkafüzet nem található: {combined_path}")
  exit()

wb_src_tpl = openpyxl.load_workbook(combined_path)
if template_sheet_name not in wb_src_tpl.sheetnames:
  log(
      f"HIBA: A sablonlap ('{template_sheet_name}') nem található itt:"
      f" {combined_path}"
  )
  wb_src_tpl.close()
  exit()

wb = openpyxl.Workbook()
ws = wb.active
ws.title = result_sheet_name
_copy_sheet(wb_src_tpl[template_sheet_name], ws)
wb_src_tpl.close()

ws.merge_cells("V1:V4")
ws["V1"] = "Útvonal"
ws["V1"].alignment = openpyxl.styles.Alignment(
    horizontal="center", vertical="center", wrap_text=True
)

template_headers = {}
template_words_map = {}
for col_idx in range(2, 22):
  parts = []
  for r in range(1, 5):
    val = ws.cell(row=r, column=col_idx).value
    if val and str(val).strip():
      parts.append(str(val).strip().lower())
  t_text = " ".join(parts)
  template_headers[col_idx] = t_text
  template_words_map[col_idx] = set(
      w
      for w in t_text.replace("/", " ").replace("-", " ").split()
      if len(w) > 2
  )

global_sorszam = 1

all_files = [
    f
    for f in root_path.rglob("*.xls*")
    if not f.name.startswith("~$")
    and "_Konvertalt_Ideiglenes" not in str(f)
    and f.resolve() != combined_path.resolve()
]
total_files = len(all_files)
log(f"Összesen {total_files} fájl intelligens feldolgozása kezdődik...\n")

excel_app = None
com_initialized = False


def close_excel_com():
  global excel_app, com_initialized
  if excel_app is not None:
    try:
      excel_app.Interactive = True
      excel_app.Quit()
    except Exception:
      pass
    excel_app = None
  if com_initialized:
    try:
      pythoncom.CoUninitialize()
    except Exception:
      pass
    com_initialized = False


def get_excel_com():
  global excel_app, com_initialized
  if excel_app is None:
    log(
        "  [RENDSZER] Rejtett Microsoft Excel háttérfolyamat indítása a régi"
        " .xls fájlokhoz..."
    )
    pythoncom.CoInitialize()
    com_initialized = True
    excel_app = win32.DispatchEx("Excel.Application")
    excel_app.Visible = False
    excel_app.DisplayAlerts = False
    excel_app.ScreenUpdating = False
    excel_app.EnableEvents = False
    excel_app.Interactive = False
    # Makrók és felugró biztonsági kérdések tiltása
    try:
      excel_app.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
    except Exception:
      pass
  return excel_app


def convert_xls_safe(src_file: Path, target_xlsx: Path):
  excel = get_excel_com()
  wb_excel = None
  with tempfile.TemporaryDirectory() as tmp_dir:
    local_src = Path(tmp_dir) / src_file.name
    shutil.copy2(src_file, local_src)
    try:
      wb_excel = excel.Workbooks.Open(
          str(local_src.resolve()),
          UpdateLinks=0,
          ReadOnly=True,
          IgnoreReadOnlyRecommended=True,
          AddToMru=False,
          CorruptLoad=1,
      )
      wb_excel.SaveAs(str(target_xlsx.resolve()), FileFormat=51)
    finally:
      if wb_excel is not None:
        try:
          wb_excel.Close(SaveChanges=False)
        except Exception:
          pass


for file_idx, file in enumerate(all_files, start=1):
  safe_name = sanitize_text(file.name)
  log(f"[{file_idx}/{total_files}] Olvasás: {safe_name} ...")

  df = None

  for eng in ["calamine", "openpyxl", "xlrd"]:
    try:
      df = pd.read_excel(
          file, sheet_name=source_sheet_name, header=None, engine=eng
      )
      if df is not None and not df.empty:
        break
    except Exception:
      continue

  if (df is None or df.empty) and file.suffix.lower() == ".xls":
    xlsx_target = converted_dir / f"{sanitize_text(file.stem)}_konvertalt.xlsx"
    if xlsx_target.exists():
      try:
        df = pd.read_excel(
            xlsx_target,
            sheet_name=source_sheet_name,
            header=None,
            engine="calamine",
        )
      except Exception:
        df = None

  if (df is None or df.empty) and file.suffix.lower() == ".xls":
    try:
      xlsx_target = converted_dir / f"{sanitize_text(file.stem)}_konvertalt.xlsx"
      if xlsx_target.exists():
        xlsx_target.unlink()

      convert_xls_safe(file, xlsx_target)

      xls_file_obj = pd.ExcelFile(xlsx_target, engine="calamine")
      sheet_to_read = (
          source_sheet_name
          if source_sheet_name in xls_file_obj.sheet_names
          else 0
      )
      df = pd.read_excel(
          xlsx_target,
          sheet_name=sheet_to_read,
          header=None,
          engine="calamine",
      )
    except Exception as e:
      log(f"  [COM Konverziós hiba {safe_name}]: {sanitize_text(str(e))}")
      # Ha egy fájl megakasztotta az Excel COM-ot, újraindítjuk a példányt a következőhöz
      close_excel_com()

  if df is None or df.empty:
    log(f"  -> [HIBA] Nem sikerült olvasni: {safe_name}")
    continue

  try:
    num_src_cols = len(df.columns)
    header_rows = min(12, len(df))
    src_words_map = {}
    for src_col in range(num_src_cols):
      src_parts = [
          str(v).strip().lower()
          for v in df.iloc[:header_rows, src_col].values
          if pd.notna(v) and str(v).strip()
      ]
      src_header_text = " ".join(src_parts)
      src_words_map[src_col] = set(
          w
          for w in src_header_text.replace("/", " ")
          .replace("-", " ")
          .split()
          if len(w) > 2
      )

    column_mapping = {}
    used_source_cols = set()

    for target_col, t_text in template_headers.items():
      best_match_idx = target_col
      best_score = -1
      t_words = template_words_map[target_col]
      penalize_dist = (
          "kifizetés dátuma" in t_text
          or "kifizetést igazoló bizonylat sorszáma" in t_text
      )

      for src_col in range(num_src_cols):
        if src_col in used_source_cols:
          continue

        score = len(t_words.intersection(src_words_map[src_col]))
        if penalize_dist:
          score -= abs(src_col - target_col) * 0.1

        if score > best_score:
          best_score = score
          best_match_idx = src_col

      column_mapping[target_col] = (
          best_match_idx if best_score > -5 else target_col
      )
      used_source_cols.add(column_mapping[target_col])

    try:
      rel_path = sanitize_text(str(file.relative_to(root_path)))
    except ValueError:
      rel_path = sanitize_text(f"{file.parent.name}/{file.name}")

    rows_found = 0
    start_idx = 12 if len(df) > 12 else 0
    data_values = df.iloc[start_idx:].values
    mapped_cols = [column_mapping.get(c, c) for c in range(2, 22)]

    for row_vals in data_values:
      non_null_vals = [v for v in row_vals if pd.notna(v)]
      if not non_null_vals:
        continue

      row_str = " ".join(str(v).lower() for v in non_null_vals)
      if "teljes összeg" in row_str or "összesen" in row_str:
        break

      out_row = [global_sorszam]
      global_sorszam += 1
      row_len = len(row_vals)

      for src_col_idx in mapped_cols:
        if src_col_idx < row_len:
          val = row_vals[src_col_idx]
          if pd.notna(val) and str(val).lower() != "nan":
            out_row.append(sanitize_text(val))
          else:
            out_row.append("")
        else:
          out_row.append("")

      out_row.append(rel_path)
      ws.append(out_row)
      rows_found += 1

    log(f"  -> [OK] Átmásolva: {safe_name} ({rows_found} sor)")

  except Exception as e:
    log(
        f"  -> [FELDOLGOZÁSI HIBA] {safe_name}: {type(e).__name__} -"
        f" {sanitize_text(str(e))}"
    )

close_excel_com()

log("\nÖsszesített munkafüzet mentése...")
write_sheet_to_combined(ws, result_sheet_name, combined_path)
wb.close()
log(
    f"\nKész! Az '{result_sheet_name}' lap bekerült ide:"
    f" {combined_path.absolute()}"
)