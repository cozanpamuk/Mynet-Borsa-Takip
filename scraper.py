from collections import Counter
from datetime import datetime, timedelta, timezone
import os
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
import requests

URL = "https://finans.mynet.com/borsa/en-cok-artan-hisseler/"
EXCEL_FILE = "Daily.xlsx"
SHEET_NAME = "Sayfa1"
MAX_ROWS = 70
MAX_COLS = 3
INITIAL_START_COL = 3  # C sütunu (1=A, 2=B, 3=C)
YELLOW_FILL = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
NO_FILL = PatternFill(fill_type=None)


def fetch_mynet_top70_3cols() -> list[list[str]]:
  headers = {
      "User-Agent": (
          "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
          "AppleWebKit/537.36 (KHTML, like Gecko) "
          "Chrome/124.0.0.0 Safari/537.36"
      )
  }
  resp = requests.get(URL, headers=headers, timeout=20)
  resp.raise_for_status()

  soup = BeautifulSoup(resp.text, "html.parser")
  table = soup.find("table")
  if not table:
    raise ValueError(
        "Sayfada tablo bulunamadı; sayfa yapısı değişmiş olabilir."
    )

  rows_out: list[list[str]] = []
  for tr in table.select("tbody tr"):
    cols = [td.get_text(" ", strip=True) for td in tr.find_all("td")]
    if len(cols) >= MAX_COLS:
      rows_out.append(cols[:MAX_COLS])
    if len(rows_out) >= MAX_ROWS:
      break

  if not rows_out:
    raise ValueError("İlk 70 satır ve 3 sütun için veri ayrıştırılamadı.")

  return rows_out


def is_cfi_column(col_idx: int) -> bool:
  """3 (C), 6 (F), 9 (I), 12 (L)... sütunlarını kontrol eder."""
  return col_idx >= INITIAL_START_COL and (col_idx - INITIAL_START_COL) % MAX_COLS == 0


def highlight_duplicate_cfi_cells(ws) -> int:
  """C, F, I... sütunlarındaki (2. satırdan itibaren) tekrarlayan hücreleri sarıya boyar."""
  cfi_cols = [
      col_idx
      for col_idx in range(INITIAL_START_COL, ws.max_column + 1)
      if is_cfi_column(col_idx)
  ]

  counts: Counter[str] = Counter()
  cell_keys: dict[tuple[int, int], str] = {}

  for col_idx in cfi_cols:
    for row_idx in range(2, ws.max_row + 1):
      val = ws.cell(row=row_idx, column=col_idx).value
      if val is not None and str(val).strip() != "":
        norm_val = str(val).strip().upper()
        counts[norm_val] += 1
        cell_keys[(row_idx, col_idx)] = norm_val

  highlighted_count = 0
  for (row_idx, col_idx), norm_val in cell_keys.items():
    cell = ws.cell(row=row_idx, column=col_idx)
    if counts[norm_val] > 1:
      cell.fill = YELLOW_FILL
      highlighted_count += 1
    else:
      cell.fill = NO_FILL

  return highlighted_count


def update_excel(rows: list[list[str]]) -> None:
  if os.path.exists(EXCEL_FILE):
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb[SHEET_NAME] if SHEET_NAME in wb.sheetnames else wb.active
  else:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHEET_NAME

  last_used_col = 0
  for row in ws.iter_rows(values_only=False):
    for cell in row:
      if cell.value is not None and str(cell.value).strip() != "":
        if cell.column > last_used_col:
          last_used_col = cell.column

  start_col = max(INITIAL_START_COL, last_used_col + 1)
  end_col = start_col + MAX_COLS - 1

  tr_tz = timezone(timedelta(hours=3))
  today_str = datetime.now(tr_tz).strftime("%d.%m.%Y")

  ws.merge_cells(
      start_row=1, start_column=start_col, end_row=1, end_column=end_col
  )
  header_cell = ws.cell(row=1, column=start_col, value=today_str)
  header_cell.font = Font(bold=True)
  header_cell.alignment = Alignment(horizontal="center", vertical="center")

  for r_idx, row_data in enumerate(rows, start=2):
    for c_offset, val in enumerate(row_data):
      ws.cell(row=r_idx, column=start_col + c_offset, value=val)

  dup_cells = highlight_duplicate_cfi_cells(ws)

  wb.save(EXCEL_FILE)
  start_letter = get_column_letter(start_col)
  end_letter = get_column_letter(end_col)
  print(
      f"{today_str} verileri {start_letter}1:{end_letter}{len(rows) + 1}"
      f" aralığına yazıldı; C, F, I... sütunlarında {dup_cells} tekrarlayan"
      " hücre sarıya boyandı."
  )


if __name__ == "__main__":
  data = fetch_mynet_top70_3cols()
  update_excel(data)
