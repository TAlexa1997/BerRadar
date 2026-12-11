from copy import copy
from html.parser import HTMLParser
import os
from pathlib import Path
import re
import sys
import time
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
import pandas as pd

if hasattr(sys.stdout, "reconfigure"):
  sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
  sys.stderr.reconfigure(encoding="utf-8", errors="replace")

_ILLEGAL_EXCEL_RE = re.compile(
    r"[\x00-\x08\x0b\x0c\x0e-\x1f\ue000-\uf8ff]"
)


def sanitize_text(val):
  if isinstance(val, str):
    return _ILLEGAL_EXCEL_RE.sub("", val)
  return val


class SimpleHTMLTableParser(HTMLParser):

  def __init__(self):
    super().__init__()
    self.tables = []
    self.current_table = []
    self.current_row = []
    self.current_cell = []
    self.in_table = False
    self.in_row = False
    self.in_cell = False

  def handle_starttag(self, tag, attrs):
    tag = tag.lower()
    if tag == "table":
      self.in_table = True
      self.current_table = []
    elif tag == "tr" and self.in_table:
      self.in_row = True
      self.current_row = []
    elif tag in ("td", "th") and self.in_row:
      self.in_cell = True
      self.current_cell = []

  def handle_endtag(self, tag):
    tag = tag.lower()
    if tag == "table" and self.in_table:
      self.in_table = False
      if self.current_table:
        self.tables.append(self.current_table)
    elif tag == "tr" and self.in_row:
      self.in_row = False
      if self.current_row:
        self.current_table.append(self.current_row)
    elif tag in ("td", "th") and self.in_cell:
      self.in_cell = False
      cell_data = "".join(self.current_cell).strip()
      self.current_row.append(cell_data)

  def handle_data(self, data):
    if self.in_cell:
      self.current_cell.append(data)


def _copy_sheet(src_ws, dst_ws):
  dst_ws.views.sheetView[0].showGridLines = src_ws.views.sheetView[0].showGridLines

  for col_letter, dim in src_ws.column_dimensions.items():
    if dim.width is not None:
      dst_ws.column_dimensions[col_letter].width = dim.width
    dst_ws.column_dimensions[col_letter].hidden = dim.hidden

  for row_idx, dim in src_ws.row_dimensions.items():
    if dim.height is not None:
      dst_ws.row_dimensions[row_idx].height = dim.height
    dst_ws.row_dimensions[row_idx].hidden = dim.hidden

  for r in range(1, src_ws.max_row + 1):
    for c in range(1, src_ws.max_column + 1):
      s_cell = src_ws.cell(row=r, column=c)
      d_cell = dst_ws.cell(row=r, column=c, value=sanitize_text(s_cell.value))
      if s_cell.has_style:
        d_cell.font = copy(s_cell.font)
        d_cell.fill = copy(s_cell.fill)
        d_cell.border = copy(s_cell.border)
        d_cell.alignment = copy(s_cell.alignment)
        d_cell.number_format = s_cell.number_format

  for merged_range in src_ws.merged_cells.ranges:
    dst_ws.merge_cells(str(merged_range))


def write_df_to_combined_sheet(
    df: pd.DataFrame,
    sheet_name: str,
    target_file: Path,
    style_fn=None,
    retries: int = 10,
    delay: float = 0.25,
):
  temp_wb = openpyxl.Workbook()
  temp_ws = temp_wb.active
  temp_ws.title = sheet_name

  for c_idx, col_name in enumerate(df.columns, start=1):
    temp_ws.cell(row=1, column=c_idx, value=sanitize_text(col_name))

  for r_idx, row_vals in enumerate(
      df.itertuples(index=False, name=None), start=2
  ):
    for c_idx, val in enumerate(row_vals, start=1):
      if pd.isna(val):
        val = None
      elif isinstance(val, pd.Timestamp):
        val = val.to_pydatetime()
      else:
        val = sanitize_text(val)
      temp_ws.cell(row=r_idx, column=c_idx, value=val)

  if callable(style_fn):
    style_fn(temp_ws, df)

  last_err = None
  for _ in range(retries):
    try:
      if target_file.exists():
        dst_wb = openpyxl.load_workbook(target_file)
      else:
        dst_wb = openpyxl.Workbook()
        if len(dst_wb.sheetnames) == 1 and dst_wb.active.title == "Sheet":
          dst_wb.active.title = sheet_name
          _copy_sheet(temp_ws, dst_wb.active)
          dst_wb.save(target_file)
          dst_wb.close()
          temp_wb.close()
          return

      if sheet_name in dst_wb.sheetnames:
        del dst_wb[sheet_name]

      new_ws = dst_wb.create_sheet(title=sheet_name)
      _copy_sheet(temp_ws, new_ws)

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
      temp_wb.close()
      return
    except PermissionError as e:
      last_err = e
      time.sleep(delay)

  temp_wb.close()
  raise PermissionError(f"Nem sikerült menteni ide ({target_file}): {last_err}")


bemeneti_mappa = os.environ.get("BER_INPUT_DIR", str(Path.cwd()))
kimeneti_mappa = os.environ.get("BER_OUTPUT_DIR", str(Path.cwd()))
root_path = Path(bemeneti_mappa)
output_dir = Path(kimeneti_mappa)
output_dir.mkdir(parents=True, exist_ok=True)

combined_path = output_dir / "BerRadar_osszesitett_jelentes.xlsx"
sheet_name = "Struktúra ellenőrzés"
target_sheet_name = "Személyi jell ktgek összesítője"

expected_keywords = {
    2: "tevékenység",
    3: "elszámolható költség",
    4: "munkavállaló",
    5: "kezdete",
    6: "vége",
}

all_files = list(root_path.rglob("*.xls*"))
print(f"Összesen {len(all_files)} fájl struktúrájának ellenőrzése kezdődik...\n")

mismatch_count = 0
checked_count = 0
results_rows = []

for file in all_files:
  safe_name = sanitize_text(file.name)
  if file.name.startswith("~$") or "_Konvertalt_Ideiglenes" in str(file):
    continue
  if combined_path.exists() and file.resolve() == combined_path.resolve():
    continue

  try:
    rel_path = sanitize_text(str(file.relative_to(root_path)))
  except ValueError:
    rel_path = sanitize_text(f"{file.parent.name}/{file.name}")

  df = None

  for eng in ["calamine", "openpyxl", "xlrd"]:
    try:
      df = pd.read_excel(
          file, sheet_name=target_sheet_name, header=None, engine=eng
      )
      if df is not None and not df.empty:
        break
    except Exception:
      continue

  if df is None or df.empty:
    for enc in ["utf-8", "latin1", "cp1250", "iso-8859-2"]:
      try:
        with open(file, "r", encoding=enc, errors="ignore") as f:
          html_content = f.read()
        if "<table" in html_content.lower():
          parser = SimpleHTMLTableParser()
          parser.feed(html_content)
          if parser.tables:
            df = pd.DataFrame(max(parser.tables, key=len))
            break
      except Exception:
        continue

  if df is None or df.empty:
    print(f"[FIGYELEM] Nem sikerült megnyitni ellenőrzésre: {safe_name}")
    results_rows.append({
        "Fájlnév": safe_name,
        "Útvonal": rel_path,
        "Státusz": "FIGYELEM (Nem megnyitható)",
        "Részletek": "Nem sikerült beolvasni a fájlt vagy üres.",
    })
    continue

  checked_count += 1
  file_has_issue = False
  mismatch_details = []

  header_row_idx = None
  for r_idx in range(min(5, len(df))):
    row_text = " ".join(
        [str(val).lower() for val in df.iloc[r_idx].values if pd.notna(val)]
    )
    if "tevékenység" in row_text or "elszámolható" in row_text:
      header_row_idx = r_idx
      break

  if header_row_idx is not None:
    header_vals = df.iloc[header_row_idx].values
    for col_idx, keyword in expected_keywords.items():
      if col_idx < len(header_vals):
        cell_val = str(header_vals[col_idx]).lower()
        if keyword not in cell_val and cell_val != "nan":
          found_nearby = any(
              keyword in str(header_vals[c]).lower()
              for c in range(
                  max(0, col_idx - 1), min(len(header_vals), col_idx + 2)
              )
          )
          if not found_nearby:
            file_has_issue = True
            mismatch_details.append(f"{col_idx+1}. oszlop ('{keyword}')")

  if file_has_issue:
    print(
        f"[ELTÉRÉS / ELCSÚSZÁS Gyanú] {safe_name} (A fejléc szerkezete eltér a"
        " sablontól)"
    )
    mismatch_count += 1
    results_rows.append({
        "Fájlnév": safe_name,
        "Útvonal": rel_path,
        "Státusz": "ELTÉRÉS / ELCSÚSZÁS GYANÚ",
        "Részletek": "Eltérő fejléc: " + ", ".join(mismatch_details),
    })
  else:
    results_rows.append({
        "Fájlnév": safe_name,
        "Útvonal": rel_path,
        "Státusz": "RENDBEN",
        "Részletek": "Szerkezet illeszkedik a sablonhoz.",
    })

print("\n--- ELLENŐRZÉSI ÖSSZEGZÉS ---")
print(f"Sikeresen átvizsgált fájlok: {checked_count}")
print(f"Potenciálisan elcsúszott/eltérő szerkezetű fájlok: {mismatch_count}")
if mismatch_count == 0:
  print("Minden fájl oszlop-szerkezete tökéletesen illeszkedik a sablonhoz!")

if not results_rows:
  results_rows.append({
      "Fájlnév": "-",
      "Útvonal": "-",
      "Státusz": "NINCS ADAT",
      "Részletek": "Nem található vizsgálható Excel fájl a mappában.",
  })

df_res = pd.DataFrame(results_rows)


def style_struktura_sheet(ws, df_data):
  header_font = Font(bold=True)
  fill_red = PatternFill(
      start_color="FFC7CE", end_color="FFC7CE", fill_type="solid"
  )
  fill_yellow = PatternFill(
      start_color="FFEB9C", end_color="FFEB9C", fill_type="solid"
  )
  fill_green = PatternFill(
      start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"
  )
  align_center = Alignment(
      horizontal="center", vertical="center", wrap_text=True
  )
  align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)

  ws.row_dimensions[1].height = 35
  for cell in ws[1]:
    cell.font = header_font
    cell.alignment = align_center

  for r_idx in range(2, ws.max_row + 1):
    st_val = str(ws.cell(row=r_idx, column=3).value or "")
    row_fill = None
    if "ELTÉRÉS" in st_val:
      row_fill = fill_red
    elif "FIGYELEM" in st_val:
      row_fill = fill_yellow
    elif "RENDBEN" in st_val:
      row_fill = fill_green

    if row_fill:
      for c_idx in range(1, 5):
        ws.cell(row=r_idx, column=c_idx).fill = row_fill

    ws.cell(row=r_idx, column=1).alignment = align_left
    ws.cell(row=r_idx, column=2).alignment = align_left
    ws.cell(row=r_idx, column=3).alignment = align_center
    ws.cell(row=r_idx, column=4).alignment = align_left

  widths = {"A": 70, "B": 110, "C": 28, "D": 37}
  for col_letter, width in widths.items():
    ws.column_dimensions[col_letter].width = width


write_df_to_combined_sheet(
    df=df_res,
    sheet_name=sheet_name,
    target_file=combined_path,
    style_fn=style_struktura_sheet,
)
print(
    f"\nKész! A '{sheet_name}' lap bekerült ide: {combined_path.absolute()}"
)