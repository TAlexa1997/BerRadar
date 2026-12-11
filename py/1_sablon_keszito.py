from copy import copy
import os
from pathlib import Path
import time
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

kimeneti_mappa = os.environ.get("BER_OUTPUT_DIR", str(Path.cwd()))
output_dir = Path(kimeneti_mappa)
output_dir.mkdir(parents=True, exist_ok=True)

combined_path = output_dir / "BerRadar_osszesitett_jelentes.xlsx"
sheet_name = "Személyi jellegű ktg összesítő"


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
      d_cell = dst_ws.cell(row=r, column=c, value=s_cell.value)
      if s_cell.has_style:
        d_cell.font = copy(s_cell.font)
        d_cell.fill = copy(s_cell.fill)
        d_cell.border = copy(s_cell.border)
        d_cell.alignment = copy(s_cell.alignment)
        d_cell.number_format = s_cell.number_format

  for merged_range in src_ws.merged_cells.ranges:
    dst_ws.merge_cells(str(merged_range))


def write_sheet_to_combined(src_wb, target_sheet_name, target_file, retries=10, delay=0.25):
  src_ws = src_wb.active
  last_err = None

  for _ in range(retries):
    try:
      if target_file.exists():
        dst_wb = openpyxl.load_workbook(target_file)
      else:
        dst_wb = openpyxl.Workbook()
        if len(dst_wb.sheetnames) == 1 and dst_wb.active.title == "Sheet":
          dst_wb.active.title = target_sheet_name
          _copy_sheet(src_ws, dst_wb.active)
          dst_wb.save(target_file)
          dst_wb.close()
          return

      if target_sheet_name in dst_wb.sheetnames:
        del dst_wb[target_sheet_name]

      new_ws = dst_wb.create_sheet(title=target_sheet_name)
      _copy_sheet(src_ws, new_ws)

      if "Sheet" in dst_wb.sheetnames and len(dst_wb.sheetnames) > 1:
        ws_def = dst_wb["Sheet"]
        if ws_def.max_row == 1 and ws_def.max_column == 1 and ws_def["A1"].value is None:
          del dst_wb["Sheet"]

      dst_wb.save(target_file)
      dst_wb.close()
      return
    except PermissionError as e:
      last_err = e
      time.sleep(delay)

  raise PermissionError(f"Nem sikerült menteni ide ({target_file}): {last_err}")


wb = openpyxl.Workbook()
ws = wb.active
ws.title = sheet_name
ws.views.sheetView[0].showGridLines = True

fill_green = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
fill_grey = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
fill_white = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

thin_border = Border(
    left=Side(style="thin", color="000000"),
    right=Side(style="thin", color="000000"),
    top=Side(style="thin", color="000000"),
    bottom=Side(style="thin", color="000000"),
)

font_header = Font(name="Calibri", size=9, bold=True)
font_sub = Font(name="Calibri", size=9, bold=False)
align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)

ws.row_dimensions[1].height = 50
ws.row_dimensions[2].height = 15
ws.row_dimensions[3].height = 15
ws.row_dimensions[4].height = 20

ws.merge_cells("A1:A4")
cell_sorszam = ws.cell(row=1, column=1, value="Sorszám")
cell_sorszam.font = font_header
cell_sorszam.alignment = align_center

for r in range(1, 5):
  c = ws.cell(row=r, column=1)
  c.fill = fill_white
  c.border = thin_border

headers_col2_15 = [
    (2, "Tevékenység", fill_white),
    (3, "Elszámolható költség", fill_white),
    (4, "Munkavállaló, megbízott személy neve", fill_green),
    (5, "Teljesítés időszak\nKEZDETE", fill_green),
    (6, "Teljesítés időszak\nVÉGE", fill_green),
    (7, "Jogcím", fill_green),
    (8, "A projektben milyen\n\"minőségben\" látja el\na feladatait?", fill_white),
    (9, "Heti óraszám", fill_green),
    (10, "Elszámolható\nBruttó bér /\nIlletmény /\nmegbízási díj /\ncéljuttatás / stb.", fill_white),
    (11, "Elszámolható\nszemélyi jellegű\negyéb kifizetések", fill_white),
    (12, "Összes\nmunkáltatói\nközteher,\njárulék", fill_white),
    (13, "Összes személyi\njellegű ráfordítás", fill_grey),
    (14, "Projektre fordított\nmunkaidő aránya (%)", fill_green),
    (15, "Projekt terhére elszámolni\nkívánt bér + Járulék", fill_grey),
]

for col_idx, title, fill_color in headers_col2_15:
  ws.merge_cells(start_row=1, start_column=col_idx, end_row=2, end_column=col_idx)
  cell = ws.cell(row=1, column=col_idx, value=title)
  cell.font = font_header
  cell.alignment = align_center

  for r in range(1, 3):
    c = ws.cell(row=r, column=col_idx)
    c.fill = fill_color
    c.border = thin_border

merged_groups_row1 = [
    (16, 17, "Nettó bér"),
    (18, 19, "Adók és járulékok"),
    (20, 21, "Személyi jellegű egyéb kifizetések és járulékaik"),
]

for start_col, end_col, title in merged_groups_row1:
  ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=end_col)
  top_left = ws.cell(row=1, column=start_col, value=title)
  top_left.font = font_header
  top_left.alignment = align_center

  for col in range(start_col, end_col + 1):
    c = ws.cell(row=1, column=col)
    c.fill = fill_white
    c.border = thin_border

merged_groups_row2 = [
    (16, 17, "14."),
    (18, 19, "15."),
    (20, 21, "16."),
]

for start_col, end_col, sub_val in merged_groups_row2:
  ws.merge_cells(start_row=2, start_column=start_col, end_row=2, end_column=end_col)
  cell_sub = ws.cell(row=2, column=start_col, value=sub_val)
  cell_sub.font = font_sub
  cell_sub.alignment = align_center

  for col in range(start_col, end_col + 1):
    c = ws.cell(row=2, column=col)
    c.fill = fill_white
    c.border = thin_border

row_3_values = [
    "1.", "2.", "3.", "4. a", "4. b", "5.", "6.", "7.",
    "8.", "9.", "10.", "11.", "12.", "13.",
    "Kifizetés dátuma", "Kifizetést igazoló\nbizonylat sorszáma",
    "Kifizetés dátuma", "Kifizetést igazoló\nbizonylat sorszáma",
    "Kifizetés dátuma", "Kifizetést igazoló\nbizonylat sorszáma",
]

fill_colors_list = [c[2] for c in headers_col2_15] + [fill_white] * 6

for idx, val in enumerate(row_3_values, start=2):
  cell = ws.cell(row=3, column=idx, value=val)
  cell.font = font_sub
  cell.alignment = align_center
  cell.border = thin_border
  cell.fill = fill_colors_list[idx - 2]

row_4_values = {
    9: "óra/hét",
    10: "összeg",
    11: "összeg",
    12: "összeg",
    13: "összeg",
    14: "százalék",
    15: "összeg",
}

for col_idx in range(2, 16):
  cell = ws.cell(row=4, column=col_idx)
  cell.font = font_sub
  cell.alignment = align_center
  cell.border = thin_border
  cell.fill = fill_colors_list[col_idx - 2]

  if col_idx in row_4_values:
    cell.value = row_4_values[col_idx]

for col_idx in range(2, 16):
  if col_idx not in row_4_values:
    ws.merge_cells(start_row=3, start_column=col_idx, end_row=4, end_column=col_idx)

for col_idx in range(16, 22):
  ws.merge_cells(start_row=3, start_column=col_idx, end_row=4, end_column=col_idx)
  c_top = ws.cell(row=3, column=col_idx)
  c_top.alignment = align_center
  for r in range(3, 5):
    c = ws.cell(row=r, column=col_idx)
    c.fill = fill_white
    c.border = thin_border

for col in ws.columns:
  max_len = 0
  col_letter = get_column_letter(col[0].column)
  for cell in col:
    if cell.row in [1, 2, 3, 4] and cell.value:
      lines = str(cell.value).split("\n")
      for l in lines:
        if len(l) > max_len:
          max_len = len(l)
  ws.column_dimensions[col_letter].width = max(max_len + 3, 12)

write_sheet_to_combined(wb, sheet_name, combined_path)
wb.close()
print(f"Sablonlap elmentve ide: {combined_path.resolve()} (Lap: '{sheet_name}')")