from collections import defaultdict
from copy import copy
import os
from pathlib import Path
import re
import time
import unicodedata
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

bemeneti_mappa = os.environ.get("BER_INPUT_DIR", str(Path.cwd()))
kimeneti_mappa = os.environ.get("BER_OUTPUT_DIR", str(Path.cwd()))

input_root = Path(bemeneti_mappa)
base_dir = Path(kimeneti_mappa)
base_dir.mkdir(parents=True, exist_ok=True)
converted_dirs = [
    base_dir / "_Konvertalt_Ideiglenes",
    input_root / "_Konvertalt_Ideiglenes",
]

osszesitett_wb_path = base_dir / "BerRadar_osszesitett_jelentes.xlsx"
results_wb_path = base_dir / "vizsgálati_eredmények.xlsx"
result_sheet_name = "AzonosProj_ElteroJogcim"


def _apply_header_outer_border(ws):
  med = Side(style="medium", color="000000")
  thin = Side(style="thin", color="000000")
  for r in range(1, 5):
    for c in range(1, 26):
      cell = ws.cell(row=r, column=c)
      cell.border = Border(
          left=med if c == 1 else thin,
          right=med if c == 25 else thin,
          top=med if r == 1 else thin,
          bottom=med if r == 4 else thin,
      )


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
    for r in range(merged_range.min_row, merged_range.max_row + 1):
      for c in range(merged_range.min_col, merged_range.max_col + 1):
        s_cell = src_ws.cell(row=r, column=c)
        d_cell = dst_ws.cell(row=r, column=c)
        if s_cell.has_style:
          d_cell.border = copy(s_cell.border)

  _apply_header_outer_border(dst_ws)


def write_ws_to_results_wb(
    populated_ws, sheet_name, target_file, retries=20, delay=0.5
):
  last_err = None
  for attempt in range(1, retries + 1):
    tmp_out = target_file.parent / f"~tmp_{target_file.stem}_{os.getpid()}.xlsx"
    try:
      if target_file.exists():
        dst_wb = openpyxl.load_workbook(target_file)
      else:
        dst_wb = openpyxl.Workbook()

      if sheet_name in dst_wb.sheetnames:
        del dst_wb[sheet_name]

      new_ws = dst_wb.create_sheet(title=sheet_name)
      _copy_sheet(populated_ws, new_ws)

      if "Sheet" in dst_wb.sheetnames and len(dst_wb.sheetnames) > 1:
        ws_def = dst_wb["Sheet"]
        if (
            ws_def.max_row == 1
            and ws_def.max_column == 1
            and ws_def["A1"].value is None
        ):
          del dst_wb["Sheet"]

      dst_wb.save(tmp_out)
      dst_wb.close()
      os.replace(tmp_out, target_file)
      return
    except PermissionError as e:
      last_err = e
      if tmp_out.exists():
        try:
          tmp_out.unlink()
        except Exception:
          pass
      print(
          f"[VÁRAKOZÁS {attempt}/{retries}] A fájl zárolva van: {target_file}",
          flush=True,
      )
      time.sleep(delay)
    except Exception as e:
      if tmp_out.exists():
        try:
          tmp_out.unlink()
        except Exception:
          pass
      raise e

  raise PermissionError(f"Nem sikerült menteni ide ({target_file}): {last_err}")


def strip_accents(text):
  nfd_form = unicodedata.normalize("NFD", str(text))
  return "".join(
      [c for c in nfd_form if unicodedata.category(c) != "Mn"]
  )


def normalize_name(name):
  if not name or pd.isna(name):
    return ""
  text = str(name).strip().lower()
  text = re.sub(r"^(dr\.?)\s*", "", text)
  without_accents = strip_accents(text)
  return re.sub(r"[^a-z0-9]", "", without_accents)


def _normalize_label(val) -> str:
  if val is None or (isinstance(val, float) and pd.isna(val)):
    return ""
  s = strip_accents(str(val)).lower().strip()
  return re.sub(r"[^a-z0-9\s]", " ", s)


def _extract_project_id_from_grid(rows_grid) -> str:
  """Megkeresi a 'Projekt azonosító' címkét a táblázat elején, és visszaadja
  a tőle jobbra található első nem üres cella értékét."""
  for row in rows_grid:
    row_len = len(row)
    for c_idx in range(row_len):
      norm_cell = _normalize_label(row[c_idx])
      if norm_cell and "projekt azonosito" in norm_cell:
        for next_c in range(c_idx + 1, row_len):
          next_val = row[next_c]
          if next_val is not None and not (
              isinstance(next_val, float) and pd.isna(next_val)
          ):
            val_str = str(next_val).strip()
            if val_str and val_str != ":":
              return val_str
  return ""


def extract_project_name(path_str):
  if not path_str or pd.isna(path_str):
    return "Ismeretlen projekt"
  parts = Path(str(path_str)).parts
  return parts[0] if parts else "Ismeretlen projekt"


f4_cache = {}


def get_source_f4_project_id(rel_path_str):
  if not rel_path_str or pd.isna(rel_path_str):
    return ""
  key = str(rel_path_str).strip()
  if key in f4_cache:
    return f4_cache[key]

  candidate_paths = [input_root / key]
  for conv_dir in converted_dirs:
    candidate_paths.append(conv_dir / f"{Path(key).stem}_konvertalt.xlsx")

  for cand in candidate_paths:
    if cand.exists() and cand.is_file():
      try:
        if cand.suffix.lower() in [".xlsx", ".xlsm"]:
          wb_src = openpyxl.load_workbook(cand, read_only=True, data_only=True)
          sheets_to_scan = [wb_src.active] + [
              wb_src[s]
              for s in wb_src.sheetnames
              if wb_src[s] != wb_src.active
          ]
          found_id = ""
          for ws_src in sheets_to_scan:
            grid = [
                list(r)
                for r in ws_src.iter_rows(
                    min_row=1, max_row=25, min_col=1, max_col=15, values_only=True
                )
            ]
            found_id = _extract_project_id_from_grid(grid)
            if found_id:
              break
          if not found_id:
            val = wb_src.active["F4"].value
            if val is not None and str(val).strip():
              found_id = str(val).strip()
          wb_src.close()
          if found_id:
            f4_cache[key] = found_id
            return found_id

        elif cand.suffix.lower() == ".xls":
          xls_obj = pd.ExcelFile(cand, engine="xlrd")
          found_id = ""
          for s_name in xls_obj.sheet_names:
            df_src = pd.read_excel(
                xls_obj, sheet_name=s_name, header=None, nrows=25
            )
            grid = df_src.iloc[:, :15].values.tolist()
            found_id = _extract_project_id_from_grid(grid)
            if found_id:
              break
          if not found_id:
            df_first = pd.read_excel(
                xls_obj, sheet_name=xls_obj.sheet_names[0], header=None, nrows=6
            )
            if df_first.shape[0] > 3 and df_first.shape[1] > 5:
              val = df_first.iloc[3, 5]
              if pd.notna(val) and str(val).strip():
                found_id = str(val).strip()
          if found_id:
            f4_cache[key] = found_id
            return found_id
      except Exception:
        continue

  f4_cache[key] = ""
  return ""


def format_cell_val(val):
  if val is None or pd.isna(val) or str(val).strip().lower() == "nan":
    return ""
  return val


def format_percentage_text(val):
  if val is None or pd.isna(val) or str(val).strip() == "":
    return ""
  if isinstance(val, (int, float)):
    pct = float(val) * 100.0 if 0 < abs(float(val)) <= 1.0 else float(val)
    return f"{pct:g}%"
  s = str(val).strip().replace("\xa0", "").replace(" ", "").replace(",", ".")
  if s.endswith("%"):
    num_part = s[:-1].strip()
    try:
      return f"{float(num_part):g}%"
    except Exception:
      return str(val).strip()
  try:
    num = float(s)
    pct = num * 100.0 if 0 < abs(num) <= 1.0 else num
    return f"{pct:g}%"
  except Exception:
    return str(val).strip()


def format_cost_text(val):
  if val is None or pd.isna(val) or str(val).strip() == "":
    return ""
  if isinstance(val, (int, float)):
    return f"{float(val):,.0f} Ft".replace(",", " ")
  s = (
      str(val)
      .replace("Ft", "")
      .replace("ft", "")
      .replace("\xa0", "")
      .replace(" ", "")
      .replace(",", ".")
      .strip()
  )
  try:
    return f"{float(s):,.0f} Ft".replace(",", " ")
  except Exception:
    return str(val).strip()


print("Adatbázisok betöltése és név-szótár felépítése...")

if not osszesitett_wb_path.exists():
  print(f"[HIBA] Nem található a közös munkafüzet: {osszesitett_wb_path}")
  exit()

wb_check = openpyxl.load_workbook(osszesitett_wb_path, read_only=True)
nev_sheet = (
    "Név elemzés"
    if "Név elemzés" in wb_check.sheetnames
    else wb_check.sheetnames[0]
)
ossz_sheet = (
    "Összesített"
    if "Összesített" in wb_check.sheetnames
    else wb_check.sheetnames[0]
)
wb_check.close()

df_nev = pd.read_excel(osszesitett_wb_path, sheet_name=nev_sheet)
target_names = (
    set(df_nev["Normalizált név"].dropna())
    if "Normalizált név" in df_nev.columns
    else set()
)

name_mapping = {}
if (
    "Normalizált név" in df_nev.columns
    and "Milyen módokon szerepelt" in df_nev.columns
):
  for _, row in df_nev.iterrows():
    norm_val = str(row["Normalizált név"]).strip()
    if pd.notna(row["Milyen módokon szerepelt"]):
      variations = (
          str(row["Milyen módokon szerepelt"]).replace("\r", "").split("\n")
      )
      for var in variations:
        var_clean = var.strip()
        if var_clean:
          name_mapping[var_clean] = norm_val

df_ossz = pd.read_excel(osszesitett_wb_path, sheet_name=ossz_sheet, header=None)

grouped_rows = defaultdict(list)

for idx in range(4, len(df_ossz)):
  row_vals = df_ossz.iloc[idx].values
  name_val = row_vals[3]
  path_val = (
      str(row_vals[21]) if len(row_vals) > 21 and pd.notna(row_vals[21]) else ""
  )

  if "masolat" in path_val.lower() or "másolat" in path_val.lower():
    continue

  if pd.notna(name_val) and str(name_val).strip() != "":
    orig_name_str = str(name_val).strip()
    norm_name = name_mapping.get(orig_name_str, normalize_name(orig_name_str))

    if norm_name in target_names:
      start_dt = pd.to_datetime(row_vals[4], errors="coerce")
      end_dt = pd.to_datetime(row_vals[5], errors="coerce")
      project_name = extract_project_name(path_val)
      f4_project_id = get_source_f4_project_id(path_val)
      raw_arany = row_vals[13] if len(row_vals) > 13 else ""
      raw_ber_jarulek = row_vals[14] if len(row_vals) > 14 else ""

      munkaido_arany_str = format_percentage_text(raw_arany)
      ber_jarulek_str = format_cost_text(raw_ber_jarulek)

      grouped_rows[norm_name].append({
          "norm_name": norm_name,
          "start_date": start_dt,
          "end_date": end_dt,
          "job_title": row_vals[6],
          "project": project_name,
          "f4_project_id": f4_project_id,
          "munkaido_arany": munkaido_arany_str,
          "ber_jarulek": ber_jarulek_str,
          "path": path_val,
          "row_data": row_vals,
          "normalized_display": norm_name,
          "overlap_info": [],
      })

print("Átfedések és jogcímek vizsgálata naptár szerinti bontásban...")
overlap_records = []
seen_ids = set()

for norm_name, records in grouped_rows.items():
  n = len(records)
  for i in range(n):
    for j in range(i + 1, n):
      r1 = records[i]
      r2 = records[j]

      if r1["project"] == r2["project"]:
        if (
            pd.notna(r1["start_date"])
            and pd.notna(r1["end_date"])
            and pd.notna(r2["start_date"])
            and pd.notna(r2["end_date"])
        ):
          if (
              r1["start_date"] <= r2["end_date"]
              and r2["start_date"] <= r1["end_date"]
          ):
            job1 = str(r1["job_title"]).strip().lower()
            job2 = str(r2["job_title"]).strip().lower()

            if job1 != job2:
              overlap_start = max(r1["start_date"], r2["start_date"])
              overlap_end = min(r1["end_date"], r2["end_date"])
              overlap_days = (overlap_end - overlap_start).days + 1

              overlap_range = pd.date_range(overlap_start, overlap_end, freq="D")
              month_counts = (
                  overlap_range.to_period("M").value_counts().sort_index()
              )

              breakdown_list = []
              for month_period, count in month_counts.items():
                days_in_this_month = month_period.days_in_month
                if count == days_in_this_month:
                  month_status = "Teljes hónap"
                else:
                  month_status = "Tört hónap"
                breakdown_list.append(
                    f"{month_period}: {count} nap [{month_status}]"
                )

              breakdown_str = ", ".join(breakdown_list)

              jogcim1_eredeti = str(r1["job_title"]).strip()
              jogcim2_eredeti = str(r2["job_title"]).strip()

              msg1 = (
                  f"Ütköző jogcím: [{jogcim2_eredeti}]\n"
                  f"Projektre fordított munkaidő aránya (%):"
                  f" {r2['munkaido_arany']}\n"
                  f"Projekt terhére elszámolni kívánt bér + járulékai:"
                  f" {r2['ber_jarulek']}\n"
                  f"Időszak: {overlap_start.strftime('%Y.%m.%d')} -"
                  f" {overlap_end.strftime('%Y.%m.%d')}\n"
                  f"Összesen: {overlap_days} nap ({breakdown_str})\n"
              )
              msg2 = (
                  f"Ütköző jogcím: [{jogcim1_eredeti}]\n"
                  f"Projektre fordított munkaidő aránya (%):"
                  f" {r1['munkaido_arany']}\n"
                  f"Projekt terhére elszámolni kívánt bér + járulékai:"
                  f" {r1['ber_jarulek']}\n"
                  f"Időszak: {overlap_start.strftime('%Y.%m.%d')} -"
                  f" {overlap_end.strftime('%Y.%m.%d')}\n"
                  f"Összesen: {overlap_days} nap ({breakdown_str})\n"
              )

              r1["overlap_info"].append(msg1)
              r2["overlap_info"].append(msg2)

              if id(r1) not in seen_ids:
                seen_ids.add(id(r1))
                overlap_records.append(r1)
              if id(r2) not in seen_ids:
                seen_ids.add(id(r2))
                overlap_records.append(r2)

df_spj = pd.DataFrame(overlap_records)
if not df_spj.empty:
  df_spj = df_spj.sort_values(by=["norm_name", "project", "start_date"])


def build_template_sheet(ws, title):
  ws.title = title
  ws.views.sheetView[0].showGridLines = True
  fill_olive = PatternFill(
      start_color="EBF1DE", end_color="EBF1DE", fill_type="solid"
  )
  fill_yellow = PatternFill(
      start_color="FFEB9C", end_color="FFEB9C", fill_type="solid"
  )
  thin_side = Side(style="thin", color="000000")
  thin_border = Border(
      left=thin_side, right=thin_side, top=thin_side, bottom=thin_side
  )
  font_header = Font(name="Calibri", size=9, bold=True)
  font_sub = Font(name="Calibri", size=9, bold=False)
  align_center = Alignment(
      horizontal="center", vertical="center", wrap_text=True
  )

  ws.row_dimensions[1].height = 50
  ws.row_dimensions[2].height = 15
  ws.row_dimensions[3].height = 15
  ws.row_dimensions[4].height = 20

  ws.merge_cells("A1:A4")
  c_proj = ws.cell(row=1, column=1, value="Projekt azonosító")
  c_proj.font = font_header
  c_proj.alignment = align_center
  for r in range(1, 5):
    ws.cell(row=r, column=1).fill = fill_olive
    ws.cell(row=r, column=1).border = thin_border

  ws.merge_cells("B1:B4")
  c_seq = ws.cell(row=1, column=2, value="Sorszám")
  c_seq.font = font_header
  c_seq.alignment = align_center
  for r in range(1, 5):
    ws.cell(row=r, column=2).fill = fill_olive
    ws.cell(row=r, column=2).border = thin_border

  headers_def = [
      (3, "Tevékenység", fill_olive, "1.", None),
      (4, "Elszámolható költség", fill_olive, "2.", None),
      (5, "Munkavállaló, megbízott személy neve", fill_olive, "3.", None),
      (6, "Normalizált név", fill_olive, "Normalizált név", None),
      (7, "Teljesítés időszak\nKEZDETE", fill_olive, "4. a", None),
      (8, "Teljesítés időszak\nVÉGE", fill_olive, "4. b", None),
      (9, "Jogcím", fill_olive, "5.", None),
      (
          10,
          'A projektben milyen\n"minőségben" látja el\na feladatait?',
          fill_olive,
          "6.",
          None,
      ),
      (11, "Heti óraszám", fill_olive, "7.", "óra/hét"),
      (
          12,
          "Elszámolható\nBruttó bér /\nIlletmény /\nmegbízási díj /\ncéljuttatás / stb.",
          fill_olive,
          "8.",
          "összeg",
      ),
      (
          13,
          "Elszámolható\nszemélyi jellegű\negyéb kifizések",
          fill_olive,
          "9.",
          "összeg",
      ),
      (
          14,
          "Összes\nmunkáltatói\nközteher,\njárulék",
          fill_olive,
          "10.",
          "összeg",
      ),
      (
          15,
          "Összes személyi\njellegű ráfordítás",
          fill_olive,
          "11.",
          "összeg",
      ),
      (
          16,
          "Projektre fordított\nmunkaidő aránya (%)",
          fill_olive,
          "12.",
          "százalék",
      ),
      (
          17,
          "Projekt terhére elszámolni\nkívánt bér + Járulék",
          fill_olive,
          "13.",
          "összeg",
      ),
  ]

  for col_idx, h_title, fill_color, r3_val, r4_val in headers_def:
    ws.merge_cells(
        start_row=1, start_column=col_idx, end_row=2, end_column=col_idx
    )
    cell = ws.cell(row=1, column=col_idx, value=h_title)
    cell.font = font_header
    cell.alignment = align_center
    for r in range(1, 3):
      c = ws.cell(row=r, column=col_idx)
      c.fill = fill_color
      c.border = thin_border
    c3 = ws.cell(row=3, column=col_idx, value=r3_val)
    c3.font, c3.alignment, c3.border, c3.fill = (
        font_sub,
        align_center,
        thin_border,
        fill_color,
    )
    c4 = ws.cell(row=4, column=col_idx, value=r4_val)
    c4.font, c4.alignment, c4.border, c4.fill = (
        font_sub,
        align_center,
        thin_border,
        fill_color,
    )
    if r4_val is None:
      ws.merge_cells(
          start_row=3, start_column=col_idx, end_row=4, end_column=col_idx
      )

  right_groups = [
      (18, 19, "Nettó bér", "14."),
      (20, 21, "Adók és járulékok", "15."),
      (22, 23, "Személyi jellegű egyéb kifizetések és járulékaik", "16."),
  ]

  for start_col, end_col, group_title, group_num in right_groups:
    ws.merge_cells(
        start_row=1, start_column=start_col, end_row=1, end_column=end_col
    )
    top1 = ws.cell(row=1, column=start_col, value=group_title)
    top1.font, top1.alignment = font_header, align_center
    ws.merge_cells(
        start_row=2, start_column=start_col, end_row=2, end_column=end_col
    )
    top2 = ws.cell(row=2, column=start_col, value=group_num)
    top2.font, top2.alignment = font_sub, align_center

    for col in range(start_col, end_col + 1):
      for r in range(1, 3):
        c = ws.cell(row=r, column=col)
        c.fill, c.border = fill_olive, thin_border

    c_left_3 = ws.cell(row=3, column=start_col, value="Kifizetés dátuma")
    c_right_3 = ws.cell(
        row=3, column=end_col, value="Kifizetést igazoló\nbizonylat sorszáma"
    )
    for c in [c_left_3, c_right_3]:
      c.font, c.alignment, c.border, c.fill = (
          font_sub,
          align_center,
          thin_border,
          fill_olive,
      )

    for r in range(3, 5):
      for col in range(start_col, end_col + 1):
        ws.cell(row=r, column=col).border = thin_border
        ws.cell(row=r, column=col).fill = fill_olive
        ws.cell(row=r, column=col).alignment = align_center
    for col in range(start_col, end_col + 1):
      ws.merge_cells(start_row=3, start_column=col, end_row=4, end_column=col)

  ws.merge_cells("X1:X4")
  cw = ws.cell(row=1, column=24, value="Útvonal")
  cw.font, cw.alignment = font_header, align_center
  for r in range(1, 5):
    c = ws.cell(row=r, column=24)
    c.fill, c.border = fill_olive, thin_border

  ws.merge_cells("Y1:Y4")
  cx = ws.cell(
      row=1,
      column=25,
      value="Átfedés Részletei\n(Azonos projekt, eltérő jogcím)",
  )
  cx.font, cx.alignment = font_header, align_center
  for r in range(1, 5):
    c = ws.cell(row=r, column=25)
    c.fill = fill_yellow
    c.border = thin_border

  _apply_header_outer_border(ws)


print("Közös vizsgálati munkafüzet lapjának felépítése...")
wb_out = openpyxl.Workbook()
ws_spj = wb_out.active
build_template_sheet(ws_spj, result_sheet_name)

target_row = 5
sorszam = 1
align_center_all = Alignment(
    horizontal="center", vertical="center", wrap_text=True
)
align_y_data = Alignment(horizontal="left", vertical="center", wrap_text=True)
font_data_regular = Font(name="Calibri", size=11, bold=False)
font_data_bold_italic = Font(name="Calibri", size=11, bold=True, italic=True)

if not df_spj.empty:
  for _, item in df_spj.iterrows():
    row_vals = item["row_data"]
    norm_display = item["normalized_display"]
    ws_spj.cell(row=target_row, column=1, value=item["f4_project_id"])
    ws_spj.cell(row=target_row, column=2, value=sorszam)
    sorszam += 1

    for col_idx in range(3, 6):
      src_idx = col_idx - 2
      if src_idx < len(row_vals):
        ws_spj.cell(
            row=target_row,
            column=col_idx,
            value=format_cell_val(row_vals[src_idx]),
        )

    ws_spj.cell(row=target_row, column=6, value=norm_display)

    for col_idx in range(7, 24):
      src_idx = col_idx - 3
      if src_idx < len(row_vals):
        ws_spj.cell(
            row=target_row,
            column=col_idx,
            value=format_cell_val(row_vals[src_idx]),
        )

    if len(row_vals) > 21:
      ws_spj.cell(
          row=target_row, column=24, value=format_cell_val(row_vals[21])
      )

    info_text = "\n".join(item["overlap_info"]).strip()
    ws_spj.cell(row=target_row, column=25, value=info_text)

    for col_idx in range(1, 26):
      cell = ws_spj.cell(row=target_row, column=col_idx)
      cell.alignment = align_y_data if col_idx == 25 else align_center_all
      cell.border = Border(
          left=Side(style="thin", color="000000"),
          right=Side(style="thin", color="000000"),
          top=Side(
              style="medium" if target_row == 5 else "thin", color="000000"
          ),
          bottom=Side(style="thin", color="000000"),
      )
      cell.font = font_data_bold_italic if col_idx == 25 else font_data_regular

    target_row += 1

for col in ws_spj.columns:
  max_len = 0
  col_letter = get_column_letter(col[0].column)
  for cell in col:
    if cell.value:
      for line in str(cell.value).split("\n"):
        if len(line) > max_len:
          max_len = len(line)
  set_width = max(max_len + 3, 12)
  ws_spj.column_dimensions[col_letter].width = min(set_width, 95)

write_ws_to_results_wb(ws_spj, result_sheet_name, results_wb_path)
wb_out.close()

print(
    f"\nKész! A '{result_sheet_name}' lap bekerült ide:"
    f" {results_wb_path.absolute()}"
)
if df_spj.empty:
  print(
      "JÓ HÍR: Nem találtam olyan munkavállalót, akit azonos projektben,"
      " átfedő időszakban, eltérő jogcímen számoltak el!"
  )
else:
  print(
      f"FIGYELEM: Találtam {len(df_spj)} darab sornyi ütközést (Azonos"
      " projekt, átfedő dátum, de eltérő jogcím)!"
  )