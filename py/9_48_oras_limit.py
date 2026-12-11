from copy import copy
import os
from pathlib import Path
import re
import time
import unicodedata
import numpy as np
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd

bemeneti_mappa = os.environ.get("BER_INPUT_DIR", str(Path.cwd()))
kimeneti_mappa = os.environ.get("BER_OUTPUT_DIR", str(Path.cwd()))
feor_fajl_utvonal = os.environ.get("BER_FEOR_FILE", "")

input_dir = Path(bemeneti_mappa)
output_dir = Path(kimeneti_mappa)
output_dir.mkdir(parents=True, exist_ok=True)
converted_dirs = [
    output_dir / "_Konvertalt_Ideiglenes",
    input_dir / "_Konvertalt_Ideiglenes",
]

osszesitett_wb_path = output_dir / "BerRadar_osszesitett_jelentes.xlsx"
results_wb_path = output_dir / "vizsgálati_eredmények.xlsx"
result_sheet_name = "48_Ora_Reszletes"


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


def write_df_to_results_wb(
    df_out: pd.DataFrame,
    sheet_name: str,
    target_file: Path,
    style_fn=None,
    retries: int = 20,
    delay: float = 0.5,
):
  temp_wb = openpyxl.Workbook()
  temp_ws = temp_wb.active
  temp_ws.title = sheet_name

  for c_idx, col_name in enumerate(df_out.columns, start=1):
    temp_ws.cell(row=1, column=c_idx, value=col_name)

  for r_idx, row_vals in enumerate(
      df_out.itertuples(index=False, name=None), start=2
  ):
    for c_idx, val in enumerate(row_vals, start=1):
      if pd.isna(val):
        val = None
      elif isinstance(val, pd.Timestamp):
        val = val.to_pydatetime()
      temp_ws.cell(row=r_idx, column=c_idx, value=val)

  if callable(style_fn):
    style_fn(temp_ws, df_out)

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
      _copy_sheet(temp_ws, new_ws)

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
      temp_wb.close()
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
      temp_wb.close()
      raise e

  temp_wb.close()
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


def parse_cost(val):
  if pd.isna(val) or str(val).strip() == "":
    return 0.0
  s = (
      str(val)
      .replace("Ft", "")
      .replace("ft", "")
      .replace(" ", "")
      .replace("\xa0", "")
      .replace(",", ".")
      .strip()
  )
  try:
    return float(s)
  except Exception:
    return 0.0


def parse_float_safe(val):
  if val is None or pd.isna(val) or str(val).strip() == "":
    return None
  if isinstance(val, (int, float)):
    return float(val)
  s = str(val).replace("\xa0", "").replace(" ", "").replace(",", ".").strip()
  s = re.sub(r"[^0-9.\-]", "", s)
  if not s or s in {".", "-"}:
    return None
  try:
    return float(s)
  except Exception:
    return None


def parse_percentage(val):
  if pd.isna(val) or str(val).strip() == "":
    return ""
  if isinstance(val, (int, float)):
    return float(val) / 100.0 if val > 1 else float(val)
  s = (
      str(val)
      .replace("\xa0", "")
      .replace(" ", "")
      .strip()
      .replace(",", ".")
  )
  if s.endswith("%"):
    try:
      return float(s.replace("%", "")) / 100.0
    except Exception:
      return ""
  try:
    v = float(s)
    return v / 100.0 if v > 1 else v
  except Exception:
    return ""


def get_work_ratio(val):
  pct = parse_percentage(val)
  if pct == "" or pct is None:
    return 1.0
  try:
    return float(pct)
  except Exception:
    return 1.0


def extract_project(path_str):
  if not path_str or pd.isna(path_str):
    return "Ismeretlen"
  parts = Path(str(path_str)).parts
  return parts[0] if parts else "Ismeretlen"


f4_cache = {}


def get_source_f4_project_id(rel_path_str):
  if not rel_path_str or pd.isna(rel_path_str):
    return ""
  key = str(rel_path_str).strip()
  if key in f4_cache:
    return f4_cache[key]

  candidate_paths = [input_dir / key]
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


def resolve_feor_file():
  if feor_fajl_utvonal:
    p = Path(feor_fajl_utvonal)
    if p.exists():
      return p

  explicit_candidates = [
      output_dir / "ber_felulvizsgalat_FEOR.xlsx",
      input_dir / "ber_felulvizsgalat_FEOR.xlsx",
      Path.cwd() / "ber_felulvizsgalat_FEOR.xlsx",
      input_dir / "GINOP_ellenorzo_lista_egyetemek_berek.xlsx",
  ]
  for c in explicit_candidates:
    if c.exists():
      return c

  for search_dir in [output_dir, input_dir]:
    if search_dir.exists():
      for f in search_dir.glob("*feor*.xlsx"):
        if not f.name.startswith("~$"):
          return f
  return None


def load_feor_lookup(feor_file_path, name_mapping):
  """
  Betölti a FEOR táblát (A=Név, F=Kezdet, G=Vége, J=Elszámolt összeg, K=Heti óraszám).
  """
  by_name_dates_cost = {}
  by_name_dates = {}
  by_name_cost = {}
  by_name = {}

  if not feor_file_path or not feor_file_path.exists():
    return by_name_dates_cost, by_name_dates, by_name_cost, by_name

  wb_feor = openpyxl.load_workbook(feor_file_path, data_only=True)
  sheet_name = (
      "FEOR_2"
      if "FEOR_2" in wb_feor.sheetnames
      else ("FEOR" if "FEOR" in wb_feor.sheetnames else wb_feor.sheetnames[0])
  )
  ws_feor = wb_feor[sheet_name]

  loaded_rows = 0
  for r_idx in range(2, ws_feor.max_row + 1):
    nev_a = ws_feor.cell(row=r_idx, column=1).value
    kezdet_f = ws_feor.cell(row=r_idx, column=6).value
    vege_g = ws_feor.cell(row=r_idx, column=7).value
    osszeg_j = parse_cost(ws_feor.cell(row=r_idx, column=10).value)
    k_val = parse_float_safe(ws_feor.cell(row=r_idx, column=11).value)

    if k_val is None or nev_a is None or str(nev_a).strip() == "":
      continue

    orig_nev = str(nev_a).strip()
    norm_n = name_mapping.get(orig_nev, normalize_name(orig_nev))
    if not norm_n:
      continue

    loaded_rows += 1
    dt_start = pd.to_datetime(kezdet_f, errors="coerce")
    dt_end = pd.to_datetime(vege_g, errors="coerce")
    s_iso = dt_start.strftime("%Y-%m-%d") if pd.notna(dt_start) else ""
    e_iso = dt_end.strftime("%Y-%m-%d") if pd.notna(dt_end) else ""
    cost_key = round(osszeg_j, 0)

    if s_iso and e_iso and cost_key > 0:
      by_name_dates_cost[(norm_n, s_iso, e_iso, cost_key)] = k_val
    if s_iso and e_iso:
      by_name_dates[(norm_n, s_iso, e_iso)] = k_val
    if cost_key > 0 and (norm_n, cost_key) not in by_name_cost:
      by_name_cost[(norm_n, cost_key)] = k_val
    if norm_n not in by_name:
      by_name[norm_n] = k_val

  wb_feor.close()
  print(
      f"   -> {sheet_name} lap: {loaded_rows} érvényes név + K-oszlopos óraszám"
      " beolvasva."
  )
  return by_name_dates_cost, by_name_dates, by_name_cost, by_name


print("LÉPÉS 1: Adatbázisok és FEOR tábla betöltése...")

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
name_mapping = {}
if (
    "Normalizált név" in df_nev.columns
    and "Milyen módokon szerepelt" in df_nev.columns
):
  for _, row in df_nev.iterrows():
    norm_val = str(row["Normalizált név"]).strip()
    if pd.notna(row["Milyen módokon szerepelt"]):
      for var in (
          str(row["Milyen módokon szerepelt"]).replace("\r", "").split("\n")
      ):
        if var.strip():
          name_mapping[var.strip()] = norm_val

resolved_feor_path = resolve_feor_file()
feor_name_dates_cost_map, feor_name_dates_map, feor_name_cost_map, feor_name_map = (
    load_feor_lookup(resolved_feor_path, name_mapping)
)

if resolved_feor_path:
  print(f"FEOR tábla betöltve innen: {resolved_feor_path}")
else:
  print(
      "[FIGYELMEZTETÉS] Nem található FEOR Excel fájl, az 'NR' sorokhoz nem"
      " lesz FEOR K-oszlop érték!"
  )

df_ossz = pd.read_excel(osszesitett_wb_path, sheet_name=ossz_sheet, header=None)
records = []

for idx in range(4, len(df_ossz)):
  row = df_ossz.iloc[idx].values
  name_val = row[3]
  path_val = (
      str(row[21]) if len(row) > 21 and pd.notna(row[21]) else ""
  )

  if "masolat" in path_val.lower() or "másolat" in path_val.lower():
    continue

  if pd.notna(name_val) and str(name_val).strip():
    orig_name = str(name_val).strip()
    norm_name = name_mapping.get(orig_name, normalize_name(orig_name))

    start_dt = pd.to_datetime(row[4], errors="coerce")
    end_dt = pd.to_datetime(row[5], errors="coerce")

    if pd.notna(start_dt) and pd.notna(end_dt) and end_dt >= start_dt:
      f4_proj_id = get_source_f4_project_id(path_val)
      project = f4_proj_id if f4_proj_id else extract_project(path_val)
      total_cost = parse_cost(row[14])

      records.append({
          "Norm_Név": norm_name,
          "Projektazonosító": project,
          "F4_Projektazonosító": f4_proj_id,
          "Munkavállaló, megbízott személy neve": orig_name,
          "Teljesítés kezdete (év.hónap.nap)": start_dt.strftime("%Y.%m.%d"),
          "Teljesítés vége (év.hónap.nap)": end_dt.strftime("%Y.%m.%d"),
          "Jogcím": str(row[6]).strip() if pd.notna(row[6]) else "",
          "Projektben való foglalkoztatás": (
              str(row[7]).strip() if pd.notna(row[7]) else ""
          ),
          "Heti óraszám (óra/hét)": (
              str(row[8]).strip() if pd.notna(row[8]) else ""
          ),
          "Elszámolható bruttó bér / illetmény / megbízási dij / céljuttatás /"
          " stb.": (parse_cost(row[9])),
          "Elszámolható személyi jellegű egyéb kifizetések": parse_cost(
              row[10]
          ),
          "Összes munkáltatói közteher, járulék": parse_cost(row[11]),
          "Összes személy jellegű ráfordítás": parse_cost(row[12]),
          "Projektre fordított munkaidő aránya (%)": parse_percentage(row[13]),
          "Projekt terhére elszámolni kívánt bér + járulékai": total_cost,
          "Forrásfájl útvonala": path_val,
          "_Start_dt": start_dt,
          "_End_dt": end_dt,
      })

df_base = pd.DataFrame(records)

print(
    "LÉPÉS 2: Duplikációk törlése és arányosított heti óraszám ('NR' ->"
    " FEOR név + K oszlop * arány) meghatározása..."
)
if not df_base.empty:
  df_base["Projekt terhére elszámolni kívánt bér + járulékai"] = df_base[
      "Projekt terhére elszámolni kívánt bér + járulékai"
  ].round(0)

  df_base = df_base.drop_duplicates(
      subset=[
          "Norm_Név",
          "Forrásfájl útvonala",
          "Teljesítés kezdete (év.hónap.nap)",
          "Teljesítés vége (év.hónap.nap)",
          "Projekt terhére elszámolni kívánt bér + járulékai",
      ]
  )

  for idx, row in df_base.iterrows():
    total_days = (row["_End_dt"] - row["_Start_dt"]).days + 1
    honapok_szama = total_days / 30.4166
    df_base.at[idx, "Projektben eltöltött idő (hónap)"] = round(honapok_szama, 1)

    raw_ora_str = str(row["Heti óraszám (óra/hét)"]).strip()
    is_nr = raw_ora_str.lower() == "nr"

    heti_ora = 0.0
    if is_nr:
      norm_n = row["Norm_Név"]
      s_iso = row["_Start_dt"].strftime("%Y-%m-%d")
      e_iso = row["_End_dt"].strftime("%Y-%m-%d")
      cost_key = round(
          float(row["Projekt terhére elszámolni kívánt bér + járulékai"]), 0
      )

      feor_k_val = (
          feor_name_dates_cost_map.get((norm_n, s_iso, e_iso, cost_key))
          or feor_name_dates_map.get((norm_n, s_iso, e_iso))
          or feor_name_cost_map.get((norm_n, cost_key))
          or feor_name_map.get(norm_n)
      )

      if feor_k_val is not None:
        heti_ora = float(feor_k_val)
      else:
        heti_ora = 0.0
    else:
      parsed_num = parse_float_safe(raw_ora_str)
      heti_ora = float(parsed_num) if parsed_num is not None else 0.0

    work_ratio = get_work_ratio(row["Projektre fordított munkaidő aránya (%)"])
    effective_weekly_hours = heti_ora * work_ratio

    df_base.at[idx, "Számított heti óraszám (Program)"] = round(
        effective_weekly_hours, 2
    )

print("LÉPÉS 3: Napra pontos (Sweep-line) 48 órás limit vizsgálat...")
tullepesek_kulcsok = set()
tullepes_uzenetek = {}

if not df_base.empty:
  for name, group in df_base.groupby("Norm_Név"):
    min_date = group["_Start_dt"].min()
    max_date = group["_End_dt"].max()
    date_range = pd.date_range(min_date, max_date, freq="D")

    daily_hours = pd.Series(0.0, index=date_range)

    for _, row in group.iterrows():
      mask = (daily_hours.index >= row["_Start_dt"]) & (
          daily_hours.index <= row["_End_dt"]
      )
      daily_hours[mask] += row["Számított heti óraszám (Program)"] / 5.0

    months = daily_hours.index.to_period("M")
    for month in months.unique():
      mask_month = months == month
      max_weekly_in_month = round(float(daily_hours[mask_month].max()) * 5.0, 2)

      if max_weekly_in_month > 48.01:
        month_str = str(month)
        tullepesek_kulcsok.add((name, month_str))
        tullepes_uzenetek[(name, month_str)] = (
            f"TÚLLÉPÉS: (Maximum: {max_weekly_in_month:.2f} óra/hét)"
        )

print("LÉPÉS 4: Részletes táblázat generálása...")
summary = []
if not df_base.empty:
  for idx, r in df_base.iterrows():
    start_m = r["_Start_dt"].to_period("M")
    end_m = r["_End_dt"].to_period("M")
    affected_months = pd.period_range(start_m, end_m, freq="M")

    for m in affected_months:
      m_str = str(m)
      kulcs = (r["Norm_Név"], m_str)
      if kulcs in tullepesek_kulcsok:
        row_dict = {
            "Projektazonosító": r["Projektazonosító"],
            "Munkavállaló, megbízott személy neve": r[
                "Munkavállaló, megbízott személy neve"
            ],
            "Teljesítés kezdete (év.hónap.nap)": r[
                "Teljesítés kezdete (év.hónap.nap)"
            ],
            "Teljesítés vége (év.hónap.nap)": r[
                "Teljesítés vége (év.hónap.nap)"
            ],
            "Projektben eltöltött idő (hónap)": r[
                "Projektben eltöltött idő (hónap)"
            ],
            "Számított heti óraszám (Program)": r[
                "Számított heti óraszám (Program)"
            ],
            "Jogcím": r["Jogcím"],
            "Projektben való foglalkoztatás": r["Projektben való foglalkoztatás"],
            "Heti óraszám (Eredeti)": r["Heti óraszám (óra/hét)"],
            "Elszámolható bruttó bér / illetmény / megbízási dij / céljuttatás /"
            " stb.": r[
                "Elszámolható bruttó bér / illetmény / megbízási dij / céljuttatás /"
                " stb."
            ],
            "Összes személy jellegű ráfordítás": r[
                "Összes személy jellegű ráfordítás"
            ],
            "Projekt terhére elszámolni kívánt bér + járulékai": r[
                "Projekt terhére elszámolni kívánt bér + járulékai"
            ],
            "Vizsgált hónap (amikor a túllépés történt)": m_str,
            "Ellenőrzés eredménye": tullepes_uzenetek[kulcs],
            "Forrásfájl útvonala": r["Forrásfájl útvonala"],
        }
        summary.append(row_dict)

df_summary = pd.DataFrame(summary)

if not df_summary.empty:
  df_summary = df_summary.sort_values(
      by=[
          "Munkavállaló, megbízott személy neve",
          "Vizsgált hónap (amikor a túllépés történt)",
          "Teljesítés kezdete (év.hónap.nap)",
      ]
  )
else:
  print("JÓ HÍR: Nincs heti 48 órás túllépés!")
  df_summary = pd.DataFrame(
      [{"Eredmény": "Minden rendben, senki nem lépte túl a 48 órát."}]
  )


def style_48_ora_sheet(ws, df_data):
  ws.views.sheetView[0].showGridLines = True
  fill_olive = PatternFill(
      start_color="EBF1DE", end_color="EBF1DE", fill_type="solid"
  )
  fill_yellow = PatternFill(
      start_color="FFEB9C", end_color="FFEB9C", fill_type="solid"
  )
  header_font = Font(name="Calibri", size=9, bold=True)
  data_font = Font(name="Calibri", size=11, bold=False)
  result_font = Font(name="Calibri", size=11, bold=True, italic=True)
  align_center = Alignment(
      horizontal="center", vertical="center", wrap_text=True
  )
  align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)

  med = Side(style="medium", color="000000")
  thin = Side(style="thin", color="000000")

  max_row = ws.max_row
  max_col = ws.max_column
  has_results = "Eredmény" not in df_data.columns

  ws.row_dimensions[1].height = 65
  for col_idx in range(1, max_col + 1):
    cell = ws.cell(row=1, column=col_idx)
    cell.font = header_font
    is_n_col = has_results and col_idx == 14
    cell.alignment = align_left if is_n_col else align_center
    cell.fill = fill_yellow if is_n_col else fill_olive
    cell.border = Border(
        left=med if col_idx == 1 else thin,
        right=med if col_idx == max_col else thin,
        top=med,
        bottom=med,
    )

  for row_idx in range(2, max_row + 1):
    for col_idx in range(1, max_col + 1):
      cell = ws.cell(row=row_idx, column=col_idx)
      is_n_col = has_results and col_idx == 14
      cell.alignment = align_left if is_n_col else align_center
      cell.font = result_font if is_n_col else data_font
      cell.border = Border(
          left=thin,
          right=thin,
          top=med if row_idx == 2 else thin,
          bottom=thin,
      )

  if has_results:
    for row in range(2, max_row + 1):
      for col_idx in [10, 11, 12]:
        if isinstance(ws.cell(row=row, column=col_idx).value, (int, float)):
          ws.cell(row=row, column=col_idx).number_format = '#,##0 "Ft"'

      if isinstance(ws.cell(row=row, column=5).value, (int, float)):
        ws.cell(row=row, column=5).number_format = "0.0"
      if isinstance(ws.cell(row=row, column=6).value, (int, float)):
        ws.cell(row=row, column=6).number_format = '0 "óra/hét"'

    widths = {
        "A": 25,
        "B": 25,
        "C": 15,
        "D": 15,
        "E": 15,
        "F": 15,
        "G": 15,
        "H": 25,
        "I": 15,
        "J": 18,
        "K": 18,
        "L": 18,
        "M": 15,
        "N": 40,
        "O": 90,
    }
    for col_letter, width in widths.items():
      ws.column_dimensions[col_letter].width = width


write_df_to_results_wb(
    df_out=df_summary,
    sheet_name=result_sheet_name,
    target_file=results_wb_path,
    style_fn=style_48_ora_sheet,
)

print(
    f"Kész! A '{result_sheet_name}' lap bekerült ide:"
    f" {results_wb_path.absolute()}"
)