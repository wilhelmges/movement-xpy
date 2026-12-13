from openpyxl.worksheet.worksheet import Worksheet
import openpyxl
from pathlib import Path
from openpyxl import load_workbook
from xlsx.rwb import Rwb

class Row:
    def __init__(self, ws: Worksheet, row):
        self.ws = ws
        self.row = row

    @property
    def is_correct_person(self):
        pass


if __name__=='__main__':
    fp = "/run/media/acerswifter/DC646F57646F3384/data/movement-xpy/src/movement_xpy/5depdata/10.12.2026 РБпАК.xlsx"
    wb = Rwb(fp)
    sheet = wb.wb[wb.oldsheetname]