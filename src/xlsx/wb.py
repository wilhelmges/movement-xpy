from pathlib import Path
from datetime import datetime
import re
from openpyxl import load_workbook


class WB:
    def __init__(self, file_path: str):
        self.file_path = file_path
        self.stem = (Path(file_path).stem).strip()
        if not file_path.endswith(".xlsx") or not self.stem or len(self.stem)<2:
            raise  ValueError("Файл не називається як звіт з підрозділу."
                              "Будь-ласка, перевірти чи є він звітом і якщо є, правильно назвіть файл")

    @property
    def date(self):
        s = self.stem.split(" ")[0]
        return datetime.strptime(s, "%d.%m.%Y").date()

    @property
    def deptitle(self):
        s = self.stem[10:]
        s = re.sub(r"\s*\(.*?\)", "", s).strip().replace(" ", "").lower()
        if len(s)<2:
            raise Exception('Можливо неправильно вказаний підрозділ')
        return s

    @property
    def has_old_data(self):# Load the Excel workbook
        wb = load_workbook(self.file_path)
        sheets = wb.sheetnames
        sheets = [el.lower() for el in sheets]
        print(self.deptitle, sheets)
        if len(sheets)<0:
            raise Exception('no sheet with')
        if self.deptitle not in sheets:
            raise Exception('no sheet with raw data')
        return True

    @property
    def is_ok_before_data_reading(self):
        return self.date and self.has_old_data


if __name__=='__main__':
    wb = WB("/run/media/acerswifter/DC646F57646F3384/data/movement-xpy/src/movement_xpy/5depdata/10.12.2026 РБпАК.xlsx")
    print(wb.date, wb.deptitle, wb.is_ok_before_data_reading)