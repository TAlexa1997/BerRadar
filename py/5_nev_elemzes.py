from collections import defaultdict
from copy import copy
import itertools
import os
from pathlib import Path
import re
import time
import unicodedata
import openpyxl
import pandas as pd

bemeneti_mappa = os.environ.get("BER_INPUT_DIR", str(Path.cwd()))
kimeneti_mappa = os.environ.get("BER_OUTPUT_DIR", str(Path.cwd()))

input_root = Path(bemeneti_mappa)
output_dir = Path(kimeneti_mappa)
output_dir.mkdir(parents=True, exist_ok=True)
converted_dirs = [
    output_dir / "_Konvertalt_Ideiglenes",
    input_root / "_Konvertalt_Ideiglenes",
]

combined_path = output_dir / "BerRadar_osszesitett_jelentes.xlsx"
source_sheet_name = "Összesített"
result_sheet_name = "Név elemzés"

f4_f6_cache = {}


def strip_accents(text):
  nfd_form = unicodedata.normalize("NFD", str(text))
  return "".join(
      [c for c in nfd_form if unicodedata.category(c) != "Mn"]
  )


def _normalize_label(val) -> str:
  if val is None or (isinstance(val, float) and pd.isna(val)):
    return ""
  s = strip_accents(str(val)).lower().strip()
  return re.sub(r"[^a-z0-9\s]", " ", s)


def _extract_meta_from_grid(rows_grid) -> tuple[str, str]:
  """Megkeresi a 'Projekt azonosító' és 'Kifizetési igénylés sorszáma' címkéket,
  és visszaadja a tőlük jobbra lévő első nem üres cella értékét."""
  proj_id = ""
  kif_sorszam = ""

  for row in rows_grid:
    row_len = len(row)
    for c_idx in range(row_len):
      norm_cell = _normalize_label(row[c_idx])
      if not norm_cell:
        continue

      # 1. Projekt azonosító keresése
      if not proj_id and "projekt azonosito" in norm_cell:
        for next_c in range(c_idx + 1, row_len):
          next_val = row[next_c]
          if next_val is not None and not (
              isinstance(next_val, float) and pd.isna(next_val)
          ):
            val_str = str(next_val).strip()
            if val_str and val_str != ":":
              proj_id = val_str
              break

      if not kif_sorszam and (
          "kifizetesi igenyles sorszama" in norm_cell
          or "kifizetesi igenyles" in norm_cell
      ):
        for next_c in range(c_idx + 1, row_len):
          next_val = row[next_c]
          if next_val is not None and not (
              isinstance(next_val, float) and pd.isna(next_val)
          ):
            val_str = str(next_val).strip()
            if val_str and val_str != ":":
              if isinstance(next_val, float) and next_val.is_integer():
                val_str = str(int(next_val))
              kif_sorszam = val_str
              break

    if proj_id and kif_sorszam:
      break

  return proj_id, kif_sorszam


def get_source_f4_f6(rel_path_str):
  if (
      not rel_path_str
      or pd.isna(rel_path_str)
      or str(rel_path_str).strip() == "Ismeretlen forrás"
  ):
    return "", ""

  key = str(rel_path_str).strip()
  if key in f4_f6_cache:
    return f4_f6_cache[key]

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
          res_f4, res_f6 = "", ""
          for ws_src in sheets_to_scan:
            grid = [
                list(r)
                for r in ws_src.iter_rows(
                    min_row=1, max_row=25, min_col=1, max_col=15, values_only=True
                )
            ]
            p_id, k_num = _extract_meta_from_grid(grid)
            if not res_f4 and p_id:
              res_f4 = p_id
            if not res_f6 and k_num:
              res_f6 = k_num
            if res_f4 and res_f6:
              break
          wb_src.close()
          if res_f4 or res_f6:
            f4_f6_cache[key] = (res_f4, res_f6)
            return res_f4, res_f6

        elif cand.suffix.lower() == ".xls":
          xls_obj = pd.ExcelFile(cand, engine="xlrd")
          res_f4, res_f6 = "", ""
          for s_name in xls_obj.sheet_names:
            df_src = pd.read_excel(
                xls_obj, sheet_name=s_name, header=None, nrows=25
            )
            grid = df_src.iloc[:, :15].values.tolist()
            p_id, k_num = _extract_meta_from_grid(grid)
            if not res_f4 and p_id:
              res_f4 = p_id
            if not res_f6 and k_num:
              res_f6 = k_num
            if res_f4 and res_f6:
              break
          if res_f4 or res_f6:
            f4_f6_cache[key] = (res_f4, res_f6)
            return res_f4, res_f6
      except Exception:
        continue

  f4_f6_cache[key] = ("", "")
  return "", ""


def strip_dr_prefix(text):
  s = strip_accents(str(text).strip().lower())
  while True:
    new_s = re.sub(r"^(?:dr\.+(?:\s*|$)|dr(?:\s+|$))", "", s).strip()
    if new_s == s:
      break
    s = new_s
  return s


def extract_tokens(name):
  if not name or pd.isna(name):
    return []
  cleaned = strip_dr_prefix(name)
  cleaned = re.sub(r"(?:\s+dr\.?)+$", "", cleaned).strip()
  s_clean = re.sub(r"[^a-z0-9\s\-]", " ", cleaned)
  return [t for t in re.split(r"[\s\-]+", s_clean) if t]


def get_pair_keys(tokens):
  keys = set()
  if len(tokens) >= 2:
    for a, b in itertools.combinations(sorted(tokens), 2):
      if len(a) >= 2 and len(b) >= 2:
        keys.add(f"pair:{a}_{b}")
  return keys


def normalize_name(name):
  if not name or pd.isna(name):
    return ""
  cleaned = strip_dr_prefix(name)
  return re.sub(r"[^a-z0-9]", "", cleaned)


def get_name_candidates(name):
  tokens = extract_tokens(name)
  if not tokens:
    return []

  candidates = set()
  candidates.add("".join(tokens))
  candidates.update(get_pair_keys(tokens))

  if len(tokens) >= 3:
    for i, tok in enumerate(tokens):
      if len(tok) > 2 and tok.endswith("ne"):
        without_ne = tokens[:i] + tokens[i + 1 :]
        if without_ne:
          candidates.add("".join(without_ne))
          candidates.update(get_pair_keys(without_ne))

    candidates.add("".join(tokens[1:]))
    candidates.add("".join([tokens[0]] + tokens[2:]))
    candidates.add("".join([tokens[0], tokens[-1]]))

  return [c for c in candidates if len(c) >= 3]


class UnionFind:
  def __init__(self, n):
    self.parent = list(range(n))

  def find(self, x):
    while self.parent[x] != x:
      self.parent[x] = self.parent[self.parent[x]]
      x = self.parent[x]
    return x

  def union(self, a, b):
    ra, rb = self.find(a), self.find(b)
    if ra != rb:
      self.parent[rb] = ra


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


def write_df_to_combined_sheet(
    df_out: pd.DataFrame,
    sheet_name: str,
    target_file: Path,
    style_fn=None,
    retries: int = 10,
    delay: float = 0.25,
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


def _sort_record_key(rec):
  file_val, proj, kif = rec
  num_match = re.search(r"\d+", str(kif))
  kif_num = int(num_match.group()) if num_match else float("inf")
  return (str(proj), kif_num, str(kif), str(file_val))


print(
    "Adatok betöltése, nevek elemzése és forrásfájlok metaadatainak keresése..."
)

if not combined_path.exists():
  print(f"[HIBA] Nem található a közös munkafüzet: {combined_path}")
  exit()

wb_check = openpyxl.load_workbook(combined_path, read_only=True)
sheet_to_read = (
    source_sheet_name
    if source_sheet_name in wb_check.sheetnames
    else wb_check.sheetnames[0]
)
wb_check.close()

df = pd.read_excel(combined_path, sheet_name=sheet_to_read, header=None)

names_data = []
for idx in range(4, len(df)):
  original_name = df.iloc[idx, 3]
  file_path = (
      df.iloc[idx, 21]
      if df.shape[1] > 21 and pd.notna(df.iloc[idx, 21])
      else "Ismeretlen forrás"
  )

  if pd.notna(original_name) and str(original_name).strip() != "":
    orig_str = str(original_name).strip()
    norm_str = normalize_name(orig_str)
    candidates = get_name_candidates(orig_str)
    if norm_str or candidates:
      file_str = str(file_path).strip()
      f4_val, f6_val = get_source_f4_f6(file_str)
      names_data.append({
          "original": orig_str,
          "normalized": (
              norm_str if norm_str else (candidates[0] if candidates else "")
          ),
          "candidates": candidates,
          "file": file_str,
          "f4": f4_val,
          "f6": f6_val,
      })

unique_variants = {}
for item in names_data:
  orig = item["original"]
  if orig not in unique_variants:
    unique_variants[orig] = {
        "normalized": item["normalized"],
        "candidates": set(item["candidates"]),
        "records": set(),  # (fájl, projekt azonosító, kifizetés sorszáma) egyedi hármasok
        "total_count": 0,
    }
  else:
    unique_variants[orig]["candidates"].update(item["candidates"])

  unique_variants[orig]["records"].add(
      (item["file"], item["f4"], item["f6"])
  )
  unique_variants[orig]["total_count"] += 1

variant_list = list(unique_variants.keys())
uf = UnionFind(len(variant_list))
candidate_owner = {}

for idx, var_name in enumerate(variant_list):
  cands = unique_variants[var_name]["candidates"]
  for c in cands:
    if c in candidate_owner:
      uf.union(candidate_owner[c], idx)
    else:
      candidate_owner[c] = idx

clusters = defaultdict(list)
for idx, var_name in enumerate(variant_list):
  clusters[uf.find(idx)].append(var_name)

sorted_clusters = sorted(
    clusters.values(),
    key=lambda members: sum(unique_variants[v]["total_count"] for v in members),
    reverse=True,
)

results = []
group_count = 0
for member_variants in sorted_clusters:
  total_count = sum(unique_variants[v]["total_count"] for v in member_variants)
  if total_count > 1:
    group_count += 1
    norm_candidates = [
        unique_variants[v]["normalized"]
        for v in member_variants
        if unique_variants[v]["normalized"]
    ]
    canonical_norm = max(norm_candidates, key=len) if norm_candidates else ""

    for v in sorted(member_variants):
      v_info = unique_variants[v]
      sorted_records = sorted(v_info["records"], key=_sort_record_key)

      for file_val, proj_val, kif_val in sorted_records:
        results.append({
            "Normalizált név": canonical_norm,
            "Összes előfordulás": total_count,
            "Eltérő írásmódok száma": len(member_variants),
            "Milyen módokon szerepelt": v,
            "Írásmód előfordulás": v_info["total_count"],
            "Melyik fájlokban szerepel": file_val,
            "Projekt azonosító": proj_val,
            "Kifizetési igénylés sorszáma": kif_val,
        })

result_df = pd.DataFrame(results)
if result_df.empty:
  result_df = pd.DataFrame([{
      "Normalizált név": "",
      "Összes előfordulás": 0,
      "Eltérő írásmódok száma": 0,
      "Milyen módokon szerepelt": "Nincs többször szereplő név.",
      "Írásmód előfordulás": 0,
      "Melyik fájlokban szerepel": "",
      "Projekt azonosító": "",
      "Kifizetési igénylés sorszáma": "",
  }])


def style_nev_sheet(ws, df_data):
  header_font = openpyxl.styles.Font(bold=True)
  thin_border_side = openpyxl.styles.Side(style="thin", color="D9D9D9")
  group_border_side = openpyxl.styles.Side(style="medium", color="808080")

  for cell in ws[1]:
    cell.font = header_font
    cell.alignment = openpyxl.styles.Alignment(
        horizontal="center", vertical="center", wrap_text=True
    )

  for col_letter in ["A", "B", "C", "D", "E", "F", "G", "H"]:
    for cell in ws[col_letter]:
      if cell.row > 1:
        if col_letter in ["A", "B", "C", "D", "E"]:
          cell.alignment = openpyxl.styles.Alignment(
              wrap_text=True,
              vertical="center",
              horizontal="center" if col_letter in ["A", "B", "C", "D", "E"] else "left",
          )
        else:
          cell.alignment = openpyxl.styles.Alignment(
              wrap_text=True,
              vertical="center",
              horizontal="left",
          )

  max_r = ws.max_row

  # Azonos névváltozathoz tartozó sorok összevonása (A-E oszlopok)
  if max_r >= 2:
    start_r = 2
    while start_r <= max_r:
      curr_norm = ws.cell(row=start_r, column=1).value
      curr_variant = ws.cell(row=start_r, column=4).value
      end_r = start_r
      while (
          end_r + 1 <= max_r
          and ws.cell(row=end_r + 1, column=1).value == curr_norm
          and ws.cell(row=end_r + 1, column=4).value == curr_variant
      ):
        end_r += 1

      if end_r > start_r:
        for col_idx in range(1, 6):
          ws.merge_cells(
              start_row=start_r,
              start_column=col_idx,
              end_row=end_r,
              end_column=col_idx,
          )
      start_r = end_r + 1

  # Szegélyek beállítása (névcsoportok között erősebb alsó vonal)
  for r in range(2, max_r + 1):
    curr_norm = ws.cell(row=r, column=1).value
    next_norm = ws.cell(row=r + 1, column=1).value if r < max_r else None
    bottom_side = group_border_side if curr_norm != next_norm else thin_border_side
    for c in range(1, 9):
      ws.cell(row=r, column=c).border = openpyxl.styles.Border(
          left=thin_border_side,
          right=thin_border_side,
          top=thin_border_side,
          bottom=bottom_side,
      )

  widths = {
      "A": 32,
      "B": 12,
      "C": 15,
      "D": 32,
      "E": 14,
      "F": 95,
      "G": 30,
      "H": 18,
  }
  for col_letter, w in widths.items():
    ws.column_dimensions[col_letter].width = w


write_df_to_combined_sheet(
    df_out=result_df,
    sheet_name=result_sheet_name,
    target_file=combined_path,
    style_fn=style_nev_sheet,
)

print(
    f"\nKész! A '{result_sheet_name}' lap bekerült ide:"
    f" {combined_path.absolute()}"
)
print(
    f"Összesen {group_count} olyan nevet/névcsoportot találtam, ami többször"
    " szerepel."
)