# import xlwings as xlw
# wb = xlw.Book("acs-expenses-2026.xlsx")
# sht = xlw.sheets["INVOICES"]
# print(sht.range("B2").value)
# def format_tin(value):
#     s = ''.join(ch for ch in str(value) if ch.isdigit())
#     n = len(s)
#     if n == 0:
#         return ""
#
#     positions = set()
#     if n > 2:
#         positions.add(1)
#
#     if n > 3:
#         positions.add(n - 2)
#
#     if n > 5:
#         positions.add (n - 3)
#
#     out = []
#     for i, ch in enumerate(s):
#         out.append(ch)
#         if i in positions:
#             out.append('-')
#
#     res = ''.join(out)
#     return res
#
# for row in range (2,100):
#     tin = sht.range(f"O{row}").value
#     sht.range(f"O{row}").value = format_tin(tin)

import xlwings as xlw


wb = xlw.Book("acs-expenses-2026.xlsx")
sht_kpi = wb.sheets["KPI"]


for row in range(2, 87):
    cell_value = sht_kpi.range(f"A{row}").value
    name_box = str(cell_value)

    try:
        wb.names[name_box].delete()
    except:
        pass

    wb.names.add(name=name_box,
                 refers_to=f"='{sht_kpi.name}'!$B${row}"
                )


