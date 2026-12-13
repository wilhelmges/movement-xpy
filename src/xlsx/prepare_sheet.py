from openpyxl.workbook import Workbook
from openpyxl.cell.cell import MergedCell
from xlsx.rwb import Rwb

fp = "/run/media/acerswifter/DC646F57646F3384/data/movement-xpy/src/movement_xpy/5depdata/10.12.2026 РБпАК.xlsx"

def prepeareSheet():
    rwb: Rwb = Rwb(fp)
    rwb.clear_wb()
    ws_source = rwb.wb[rwb.oldsheetname]

    for merged_range in list(ws_source.merged_cells.ranges):
        for row in range(merged_range.min_row, merged_range.max_row + 1):
            for col in range(merged_range.min_col, merged_range.max_col + 1):
                if (row, col) not in ws_source._cells:
                    ws_source._cells[(row, col)] = MergedCell(
                        ws_source, row, col
                    )
    for merged_range in list(ws_source.merged_cells.ranges):
        ws_source.unmerge_cells(str(merged_range))
    rwb.wb.save(fp)

    sheetname = "data"
    if "data" in rwb.wb.sheetnames:
        rwb.wb.remove(rwb.wb["data"])
    ws = rwb.wb.create_sheet("data")
    rwb.wb.save(fp)

    # for merged_range in list(ws.merged_cells.ranges):
    #     for row in range(merged_range.min_row, merged_range.max_row + 1):
    #         for col in range(merged_range.min_col, merged_range.max_col + 1):
    #             if (row, col) not in ws._cells:
    #                 ws._cells[(row, col)] = MergedCell(ws, row, col)
    #
    #     ws.unmerge_cells(str(merged_range))
    # rwb.wb.save(fp)

def copy_valuesonly():
    rwb: Rwb = Rwb(fp)
    ws_source = rwb.wb[rwb.oldsheetname]
    ws = rwb.wb["data"]
    position = None
    status = "на позиції"
    for row in ws_source.iter_rows():
        print(row[0].value, row[1].value, row[3].value, row[14].value)
        if row[3].value and row[14].value:
            if row[1].value:
                position = row[1].value
            else:
                row[1].value = position
            row[15].value = status

            print(row[1].value, row[3].value, row[14].value, row[15].value)
            ws.append([cell.value for cell in row])
        if isinstance(row[0].value, str) and row[0].value.lower().startswith('виведе'):
            status = "виведенні"
    rwb.wb.save(fp)


if __name__=='__main__':
    prepeareSheet()
    copy_valuesonly()