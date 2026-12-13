from pathlib import Path
from openpyxl import load_workbook,Workbook
totalfp = "/run/media/acerswifter/DC646F57646F3384/data/movement-xpy/src/movement_xpy/total.xlsx"


def create_total_wbandsheet():
    file_path = Path(totalfp)
    file_path.unlink(missing_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "data"

    wb.save(totalfp)

def append_rows(fp):
    wb_source = load_workbook(fp, data_only=True)
    ws_source = wb_source["data"]

    wb_result = load_workbook(totalfp)
    ws_result = wb_result.active

    # Копіюємо значення, пропускаючи перший рядок (заголовки)
    for row in ws_source.iter_rows(min_row=2):
        ws_result.append([cell.value for cell in row])

    # Зберігаємо результат
    wb_result.save(totalfp)

if __name__=='__main__':
    create_total_wbandsheet()
    append_rows("/run/media/acerswifter/DC646F57646F3384/data/movement-xpy/src/movement_xpy/5depdata/10.12.2026 РБпАК.xlsx"
)
