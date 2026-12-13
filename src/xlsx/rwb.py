from pathlib import Path
from datetime import datetime
import re
from openpyxl import load_workbook


class Rwb:
    def __init__(self, file_path: str, data_only=True):
        self.file_path = file_path
        self.stem = (Path(file_path).stem).strip()
        if not file_path.endswith(".xlsx") or not self.stem or len(self.stem)<2:
            raise  ValueError("Файл не називається як звіт з підрозділу."
                              "Будь-ласка, перевірти чи є він звітом і якщо є, правильно назвіть файл")
        self.wb = load_workbook(Path(file_path), data_only=data_only)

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
    def oldsheetname(self):
        d = self.deptitle
        for el in self.wb.sheetnames:
            if d==el.lower():
                return el
        return None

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

    def clear_wb(self):
        hidden_sheets = [
            sheet for sheet in self.wb.worksheets if sheet.sheet_state != "visible"
        ]
        for sheet in hidden_sheets:
            # Ensure at least one visible sheet remains so Excel doesn't corrupt the file
            if len(self.wb.worksheets) > 1:
                self.wb.remove(sheet)
        self.wb.save(self.file_path)


        ws = self.wb[self.oldsheetname]
        ws.freeze_panes = None
        ws.auto_filter.ref = None
        ws.delete_cols(17,25)
        self.wb.save(self.file_path)


if __name__=='__main__':
    rwb = Rwb("/run/media/acerswifter/DC646F57646F3384/data/movement-xpy/src/movement_xpy/5depdata/10.12.2026 РБпАК.xlsx")
    print(rwb.oldsheetname, rwb.is_ok_before_data_reading)
    rwb.clear_wb()