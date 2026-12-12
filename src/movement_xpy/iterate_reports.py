from pathlib import Path
from xlsx.wb import WB

dir = "/run/media/acerswifter/DC646F57646F3384/data/movement-xpy/src/movement_xpy/5depdata/"
folder = Path(dir)
for file_path in folder.glob("*.xlsx"):
    print(str(file_path))
    wb = WB(str(file_path))
    print(wb.deptitle, wb.is_ok_before_data_reading)