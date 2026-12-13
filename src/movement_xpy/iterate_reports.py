from pathlib import Path
from xlsx.rwb import Rwb
from xlsx.prepare_sheet import main as prepare_sheet
from xlsx.integrator import create_total_wbandsheet, append_rows

dir = "/run/media/acerswifter/DC646F57646F3384/data/movement-xpy/src/movement_xpy/5depdata/"

folder = Path(dir)
deps = []
create_total_wbandsheet()
for file_path in folder.glob("*.xlsx"):
    print(str(file_path))
    append_rows(str(file_path))



    # wb = Rwb(str(file_path))
    # print(wb.deptitle, wb.is_ok_before_data_reading)

