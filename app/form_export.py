"""Export Formulir Muat ke Excel: 5 formulir keamanan muat kontainer, kolom mengikuti formulir perusahaan.

Tampilan V1.30:
- kepala formulir: pita navy dengan nama perusahaan, judul dua bahasa, baris info BL/PO/tanggal muat;
- baris selang-seling, header navy, kolom isian lapangan diberi warna kuning muda kalau masih kosong;
- pilihan Normal/Tidak normal, OK/Tidak OK, dan √/N/A memakai dropdown, nilai buruk otomatis merah;
- Pemantauan dan Timbang memakai rumus, jadi tetap jalan kalau angka diketik ulang di Excel;
- kotak tanda tangan, header tabel diulang tiap halaman, cetak A4 pas lebar dengan nomor halaman.
"""
import datetime

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

VERSION = "1.30"
NAVY = "0F2C59"
NAVY_2 = "1F3F72"
SAND = "EADBC8"
CREAM = "F7F2EA"
INK = "16202E"
MUTED = "5E6675"
WHITE = "FFFFFF"
ZEBRA = PatternFill("solid", fgColor="F8F5F0")
HEAD_FILL = PatternFill("solid", fgColor=NAVY)
GROUP_FILL = PatternFill("solid", fgColor=NAVY_2)
META_FILL = PatternFill("solid", fgColor=SAND)
INPUT_FILL = PatternFill("solid", fgColor="FFF6DB")
AUTO_FILL = PatternFill("solid", fgColor="EAF1FB")
CALC_FILL = PatternFill("solid", fgColor="E6F4E8")
BAD_FILL = PatternFill("solid", fgColor="FBE0DB")
GOOD_FONT = "1D5A1B"
BAD_FONT = "9A3412"
THIN = Side(style="thin", color="A9B2C3")
MEDIUM = Side(style="medium", color=NAVY)
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FONT = "Microsoft YaHei"
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
TOP_LEFT = Alignment(horizontal="left", vertical="top", wrap_text=True)

KONDISI = ("正常 / Normal", "异常 / Tidak normal")
VVTT = ("OK", "Tidak OK")
CEK = ("√", "N/A", "×")


def f(size=10, bold=False, color=INK, italic=False):
    return Font(name=FONT, size=size, bold=bold, color=color, italic=italic)


def setup(ws, widths, landscape=True):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.35
    ws.page_margins.top = 0.45
    ws.page_margins.bottom = 0.55
    ws.oddFooter.left.text = f"Dibuat dengan Dockit V{VERSION}"
    ws.oddFooter.left.size = 8
    ws.oddFooter.right.text = "Halaman &P dari &N"
    ws.oddFooter.right.size = 8


def band(ws, row, cols, value, fill, font, height, align=CENTER):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=cols)
    cell = ws.cell(row=row, column=1, value=value)
    cell.font, cell.alignment = font, align
    for col in range(1, cols + 1):
        ws.cell(row=row, column=col).fill = fill
    ws.row_dimensions[row].height = height


def title(ws, cols, zh, idn, company, meta):
    """Kepala formulir 4 baris: perusahaan, judul Mandarin, judul Indonesia, info dokumen."""
    band(ws, 1, cols, company or "", HEAD_FILL, f(13, True, WHITE), 26)
    band(ws, 2, cols, zh, PatternFill(fill_type=None), f(15, True, NAVY), 26)
    band(ws, 3, cols, idn, PatternFill(fill_type=None), f(10, False, MUTED), 18)
    band(ws, 4, cols, meta, META_FILL, f(9, True, NAVY), 20)
    for col in range(1, cols + 1):
        ws.cell(row=4, column=col).border = Border(bottom=MEDIUM)
    ws.row_dimensions[5].height = 6
    return 6


def head_cell(ws, row, col, text, fill=HEAD_FILL):
    cell = ws.cell(row=row, column=col, value=text)
    cell.font = f(9, True, WHITE)
    cell.fill = fill
    cell.alignment = CENTER
    cell.border = BOX
    return cell


def headers(ws, row, items, height=40):
    """items: teks, atau (judul grup, [sub]) untuk header dua tingkat. Mengembalikan baris data pertama."""
    two = any(isinstance(i, tuple) for i in items)
    col = 1
    for item in items:
        if isinstance(item, tuple):
            group, subs = item
            ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + len(subs) - 1)
            for k in range(len(subs)):
                head_cell(ws, row, col + k, group if k == 0 else None, GROUP_FILL)
                head_cell(ws, row + 1, col + k, subs[k])
            col += len(subs)
        else:
            if two:
                ws.merge_cells(start_row=row, start_column=col, end_row=row + 1, end_column=col)
                head_cell(ws, row + 1, col, None)
            head_cell(ws, row, col, item)
            col += 1
    ws.row_dimensions[row].height = height if not two else 30
    if two:
        ws.row_dimensions[row + 1].height = height
    return row + (2 if two else 1)


def data_row(ws, row, values, height=30, centers=(), inputs=(), autos=(), calcs=(), index=0):
    """Satu baris data. inputs/autos/calcs: nomor kolom (mulai 1) yang diberi warna penanda."""
    stripe = index % 2 == 1
    for col, value in enumerate(values, start=1):
        cell = ws.cell(row=row, column=col, value=value)
        cell.font = f(9)
        cell.alignment = CENTER if col in centers else LEFT
        cell.border = BOX
        if col in inputs and value in (None, ""):
            cell.fill = INPUT_FILL
        elif col in calcs:
            cell.fill = CALC_FILL
        elif col in autos:
            cell.fill = AUTO_FILL
        elif stripe:
            cell.fill = ZEBRA
    ws.row_dimensions[row].height = height


def outline(ws, first_row, last_row, cols):
    """Garis tebal navy di sekeliling tabel."""
    for r in range(first_row, last_row + 1):
        for c in (1, cols):
            cell = ws.cell(row=r, column=c)
            b = cell.border
            cell.border = Border(left=MEDIUM if c == 1 else b.left, right=MEDIUM if c == cols else b.right, top=b.top, bottom=b.bottom)
    for c in range(1, cols + 1):
        for r, side in ((first_row, "top"), (last_row, "bottom")):
            cell = ws.cell(row=r, column=c)
            b = cell.border
            cell.border = Border(left=b.left, right=b.right, top=MEDIUM if side == "top" else b.top, bottom=MEDIUM if side == "bottom" else b.bottom)


def dropdown(ws, options, ref, prompt):
    dv = DataValidation(type="list", formula1='"' + ",".join(options) + '"', allow_blank=True)
    dv.promptTitle = "Pilih"
    dv.prompt = prompt
    dv.showInputMessage = True
    ws.add_data_validation(dv)
    dv.add(ref)


def mark_bad(ws, ref, bad_text):
    first = ref.split(":")[0]
    ws.conditional_formatting.add(ref, FormulaRule(formula=[f'ISNUMBER(SEARCH("{bad_text}",{first}))'], fill=BAD_FILL, font=Font(name=FONT, size=9, bold=True, color=BAD_FONT)))


def legend(ws, row, cols):
    """Keterangan warna di bawah tabel."""
    parts = [("Isian lapangan (kosong)", INPUT_FILL), ("Otomatis dari Dockit", AUTO_FILL), ("Dihitung rumus", CALC_FILL), ("Perlu perhatian", BAD_FILL)]
    col = 1
    for text, fill in parts:
        if col + 2 > cols:
            break
        ws.cell(row=row, column=col).fill = fill
        ws.cell(row=row, column=col).border = BOX
        ws.merge_cells(start_row=row, start_column=col + 1, end_row=row, end_column=min(col + 2, cols))
        label = ws.cell(row=row, column=col + 1, value=text)
        label.font = f(8, False, MUTED)
        label.alignment = LEFT
        col += 4
    ws.row_dimensions[row].height = 16
    return row + 1


def note(ws, row, cols, text):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=cols)
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = f(8, False, MUTED, italic=True)
    cell.alignment = LEFT
    ws.row_dimensions[row].height = 26
    return row + 1


def signatures(ws, row, cols, labels=(("记录人", "Dicatat oleh"), ("审核人", "Diperiksa oleh"), ("日期", "Tanggal"))):
    """Tiga kotak tanda tangan selebar tabel."""
    row += 1
    spans = []
    width = cols // len(labels)
    start = 1
    for i in range(len(labels)):
        end = cols if i == len(labels) - 1 else start + width - 1
        spans.append((start, end))
        start = end + 1
    for (c1, c2), (zh, idn) in zip(spans, labels):
        ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
        head = ws.cell(row=row, column=c1, value=f"{zh} / {idn}")
        head.font = f(9, True, NAVY)
        head.alignment = CENTER
        ws.merge_cells(start_row=row + 1, start_column=c1, end_row=row + 1, end_column=c2)
        line = ws.cell(row=row + 1, column=c1, value="Nama & TTD" if zh != "日期" else "Tgl / bln / thn")
        line.font = f(7, False, "9AA0AB")
        line.alignment = Alignment(horizontal="center", vertical="bottom")
        for c in range(c1, c2 + 1):
            ws.cell(row=row, column=c).fill = PatternFill("solid", fgColor=CREAM)
            ws.cell(row=row, column=c).border = Border(left=THIN if c == c1 else None, right=THIN if c == c2 else None, top=THIN)
            ws.cell(row=row + 1, column=c).border = Border(left=THIN if c == c1 else None, right=THIN if c == c2 else None, bottom=THIN)
    ws.row_dimensions[row].height = 20
    ws.row_dimensions[row + 1].height = 46
    return row + 2


def finish(ws, header_rows, first_data_row, last_row, cols):
    ws.freeze_panes = ws.cell(row=first_data_row, column=1)
    ws.print_title_rows = f"{header_rows[0]}:{header_rows[1]}"
    ws.print_area = f"A1:{get_column_letter(cols)}{last_row}"


def blank_rows(count, total):
    return max(0, total - count)


# ------------------------------------------------------------------ sheet 1
def sheet_container(wb, company, meta, containers, manual):
    ws = wb.active
    ws.title = "1 Cek Kontainer"
    cols = 16
    setup(ws, [5, 11, 12, 10, 14, 13, 15, 16, 9, 10, 9, 24, 9, 13, 15, 12])
    top = title(ws, cols, "年进出货柜检查登记表", "Formulir Pencatatan Pemeriksaan Kontainer Masuk dan Keluar Tahunan", company, meta)
    first = headers(ws, top, ["序号\nNo.", "日期\nTanggal", "货柜车牌号\nNopol truk", "拖车号\nNo. trailer", "货柜号\nNo. kontainer",
                              "司机姓名\nNama sopir", "货运公司\nPerusahaan transp.", "驾驶证号(身份证号)\nNo. SIM / KTP", "来访时间\nJam datang",
                              "访客证号\nKartu tamu", "出厂时间\nJam keluar",
                              ("货物检查情况 / Pemeriksaan barang", ["货物名称\nNama barang", "数量（箱）\nJml karton", "封条号码\nNo. segel", "检查状况\nKondisi"]),
                              "检查人\nPemeriksa"])
    row = first
    inputs = (3, 4, 6, 7, 8, 9, 10, 11, 15, 16)
    for n, c in enumerate(containers):
        m = manual.get(c["code"], {})
        data_row(ws, row, [n + 1, c["load_date"], m.get("nopol", ""), m.get("trailer", ""), c["container"], m.get("driver", ""), m.get("trucking", ""),
                           m.get("license", ""), m.get("arrive", ""), m.get("visitor", ""), m.get("leave", ""),
                           f"{c['goods']}\n{len(c['items'])} SKU · {c['code']}", c["cartons"], c["seal"], m.get("condition", ""), m.get("checker", "")],
                 height=38, centers=(1, 2, 3, 4, 5, 9, 10, 11, 13, 14, 15), inputs=inputs, autos=(2, 5, 12, 13, 14), index=n)
        row += 1
    for k in range(blank_rows(len(containers), 8)):
        data_row(ws, row, [row - first + 1] + [""] * 15, height=30, centers=(1,), index=row - first)
        row += 1
    last = row - 1
    dropdown(ws, KONDISI, f"O{first}:O{last}", "Kondisi barang dan kontainer saat diperiksa")
    mark_bad(ws, f"O{first}:O{last}", "异常")
    outline(ws, top, last, cols)
    row = legend(ws, row + 1, cols)
    row = signatures(ws, row, cols)
    finish(ws, (top, first - 1), first, row, cols)


# ------------------------------------------------------------------ sheet 2
def sheet_seal(wb, company, meta, containers, manual):
    ws = wb.create_sheet("2 Catatan Segel")
    cols = 11
    setup(ws, [5, 11, 15, 24, 13, 13, 13, 17, 13, 18, 22])
    top = title(ws, cols, "封条使用记录表", "Formulir Catatan Penggunaan Segel", company, meta)
    top = note(ws, top, cols, "说明：本表用于登记每个封条编号与其对应货物、集装箱/车辆及运输单据的对应关系，确保封条使用可追溯、账物相符。\n"
                              "Petunjuk: formulir ini mencatat hubungan setiap nomor segel dengan barang, kontainer/kendaraan, dan dokumen transportasi, "
                              "agar penggunaan segel dapat ditelusuri dan sesuai kondisi aktual.") + 1
    first = headers(ws, top, ["序号\nNo.", "日期\nTanggal", "封条编号\nNo. segel", "集装箱编号/车辆号牌\nNo. kontainer / nopol", "领用人\nPenerima",
                              "领用时间\nWaktu ambil", "使用时间\nWaktu pakai", "施封人签字\nTTD pemasang segel", "VVTT验证\nVerifikasi VVTT",
                              "放行确认签字\nTTD konfirmasi pelepasan", "备注\nCatatan"])
    row = first
    for n, c in enumerate(containers):
        m = manual.get(c["code"], {})
        plate = m.get("nopol", "")
        data_row(ws, row, [n + 1, c["load_date"], c["seal"], c["container"] + (f" / {plate}" if plate else ""), m.get("receiver", ""),
                           m.get("taken", ""), m.get("used", ""), "", m.get("vvtt", ""), "", f"{c['code']} · BL {c['bl']}"],
                 height=34, centers=(1, 2, 3, 6, 7, 9), inputs=(5, 6, 7, 9), autos=(2, 3, 4, 11), index=n)
        row += 1
    for _ in range(blank_rows(len(containers), 8)):
        data_row(ws, row, [row - first + 1] + [""] * 10, height=30, centers=(1,), index=row - first)
        row += 1
    last = row - 1
    dropdown(ws, VVTT, f"I{first}:I{last}", "VVTT: lihat → periksa → tarik → putar")
    mark_bad(ws, f"I{first}:I{last}", "Tidak")
    outline(ws, top, last, cols)
    row = legend(ws, row + 1, cols)
    row = signatures(ws, row, cols)
    finish(ws, (top, first - 1), first, row, cols)


# ------------------------------------------------------------------ sheet 3
def sheet_transport(wb, company, meta, containers, manual):
    ws = wb.create_sheet("3 Pemantauan")
    cols = 17
    setup(ws, [5, 11, 12, 14, 10, 11, 10, 9, 13, 9, 13, 9, 13, 10, 16, 15, 12])
    top = title(ws, cols, "年运输监控登记表", "Formulir Pemantauan Transportasi Tahunan", company, meta)
    items = ["序号\nNo.", "日期\nTanggal", "车牌号码\nNopol", "货柜号\nNo. kontainer", "离开时间\nWaktu berangkat", "预计到达\nPerkiraan tiba",
             "合理时间\nWaktu wajar"]
    for k, idn in (("第一次", "pertama"), ("第二次", "kedua"), ("第三次", "ketiga")):
        items.append((f"{k}电话询问 / Panggilan {idn}", ["时间\nWaktu", "到达地点\nLokasi"]))
    items += ["到达终点时间\nTiba di tujuan", "延误原因\nAlasan terlambat", "封条核查情况\nKondisi segel", "监控员工签名\nTTD petugas"]
    first = headers(ws, top, items)
    rows = list(containers) + [None] * blank_rows(len(containers), 8)
    row = first
    for n, c in enumerate(rows):
        m = manual.get(c["code"], {}) if c else {}
        trip = c["trip"] if c else 75
        e = f"E{row}"
        depart = parse_time(m.get("depart")) if c else None
        values = [n + 1, c["load_date"] if c else "", m.get("nopol", ""), c["container"] if c else "", depart,
                  f'=IF({e}="","",{e}+TIME({trip // 60},{trip % 60},0))', f'=IF({e}="","",{e}+TIME(1,30,0))',
                  m.get("call1", ""), "", m.get("call2", ""), "", m.get("call3", ""), "", parse_time(m.get("arrived")) or f'=IF({e}="","",F{row})',
                  m.get("late", ""), m.get("seal_state", ""), ""]
        data_row(ws, row, values, height=32, centers=(1, 2, 3, 4, 5, 6, 7, 8, 10, 12, 14, 16),
                 inputs=(3, 5, 8, 9, 10, 11, 12, 13, 15, 16, 17) if c else (), autos=(2, 4) if c else (), calcs=(6, 7, 14) if c else (), index=n)
        for col in (5, 6, 7, 8, 10, 12, 14):
            ws.cell(row=row, column=col).number_format = "hh:mm"
        row += 1
    last = row - 1
    dropdown(ws, KONDISI, f"P{first}:P{last}", "Kondisi segel saat tiba")
    mark_bad(ws, f"P{first}:P{last}", "异常")
    # tiba lebih lambat dari waktu wajar → merah
    ws.conditional_formatting.add(f"N{first}:N{last}", FormulaRule(formula=[f'AND(N{first}<>"",G{first}<>"",N{first}>G{first})'], fill=BAD_FILL,
                                                                   font=Font(name=FONT, size=9, bold=True, color=BAD_FONT)))
    outline(ws, top, last, cols)
    row = note(ws, row, cols, f"Isi jam berangkat (jj:mm). Perkiraan tiba = berangkat + waktu tempuh, waktu wajar = berangkat + 1 jam 30 menit. "
                              f"Tiba di tujuan otomatis = perkiraan tiba; ketik jam sebenarnya kalau berbeda, merah kalau melewati waktu wajar.")
    row = legend(ws, row, cols)
    row = signatures(ws, row, cols)
    finish(ws, (top, first - 1), first, row, cols)


# ------------------------------------------------------------------ sheet 4
def sheet_weight(wb, company, customer, meta, containers, samples, manual):
    ws = wb.create_sheet("4 Timbang")
    cols = 15
    setup(ws, [5, 11, 22, 13, 34, 9, 8, 11, 16, 10, 10, 10, 12, 22, 12])
    top = title(ws, cols, "货物称重记录表", "Formulir Pencatatan Penimbangan Barang", company, meta)
    first = headers(ws, top, ["NO", "日期\nTanggal", "客户名称\nNama pelanggan", "PO/DI号\nNo. PO/DI", "产品名称\nNama produk (SKU)", "总箱数\nTotal karton",
                              "抽样数\nSampel", "标准重量\nBerat standar", "重量误差范围 ±3%\nToleransi",
                              ("实际重量 / Berat aktual (Kg)", ["1", "2", "3"]), "有无异常\nKelainan", "异常描述\nDeskripsi", "称重人\nPenimbang"])
    row = first
    n = 0
    for c in containers:
        for item in c["items"]:
            sample = samples.get(str(item["sku"]).upper(), {})
            gw = list((sample.get("gw") or [])[:3]) + [None] * 3
            r = row
            values = [n + 1, c["load_date"], customer, c["code"], f"{item['sku']}\n{item['name']}", item["qty"], 3, item["gw"],
                      f'=IF(H{r}="","",TEXT(H{r}*0.97,"0.00")&" ~ "&TEXT(H{r}*1.03,"0.00"))', gw[0], gw[1], gw[2],
                      f'=IF(COUNT(J{r}:L{r})=0,"",IF(OR(MIN(J{r}:L{r})<H{r}*0.97,MAX(J{r}:L{r})>H{r}*1.03),"有 / Ada","无 / Tidak"))',
                      f'=IF(M{r}="有 / Ada","超出误差范围 / Di luar toleransi","")', ""]
            data_row(ws, r, values, height=32, centers=(1, 2, 4, 6, 7, 8, 9, 10, 11, 12, 13), inputs=(10, 11, 12, 15),
                     autos=(2, 3, 4, 5, 6, 8), calcs=(9, 13), index=n)
            for col in (8, 10, 11, 12):
                ws.cell(row=r, column=col).number_format = "0.00"
            n += 1
            row += 1
    last = max(row - 1, first)
    if row > first:
        red = Font(name=FONT, size=9, bold=True, color=BAD_FONT)
        ws.conditional_formatting.add(f"J{first}:L{last}", FormulaRule(formula=[f'AND(J{first}<>"",OR(J{first}<$H{first}*0.97,J{first}>$H{first}*1.03))'], fill=BAD_FILL, font=red))
        ws.conditional_formatting.add(f"M{first}:N{last}", FormulaRule(formula=[f'$M{first}="有 / Ada"'], fill=BAD_FILL, font=red))
        ws.conditional_formatting.add(f"M{first}:M{last}", CellIsRule(operator="equal", formula=['"无 / Tidak"'], font=Font(name=FONT, size=9, bold=True, color=GOOD_FONT)))
    outline(ws, top, last, cols)
    row = note(ws, last + 1, cols, "Berat standar = GW per karton dari menu CBM & Berat. Aktual 1–3 = GW dari file timbang terbaru (kosong kalau SKU belum ditimbang). "
                                   "Toleransi ±3% dan Kelainan dihitung rumus; sel merah = di luar toleransi.")
    row = legend(ws, row, cols)
    row = signatures(ws, row, cols)
    finish(ws, (top, first - 1), first, row, cols)


# ------------------------------------------------------------------ sheet 5
CHECKLIST = [
    ("已完成施封，使用符合ISO17712标准的高安全性封条", "Segel dipasang dengan segel keamanan tinggi yang memenuhi standar ISO 17712"),
    ("已完成VVTT验证（目视→核对→拉开→扭动）", "Verifikasi VVTT telah dilakukan (lihat → periksa → tarik → putar)"),
    ("已拍摄集装箱、封条、车辆等多角度照片并存档", "Foto kontainer, segel, dan kendaraan dari berbagai sudut telah diambil dan disimpan"),
    ("负责人已完成出口放行前二次VVTT验证", "Penanggung jawab telah menyelesaikan verifikasi VVTT kedua sebelum pelepasan ekspor"),
    ("集装箱编号与运输文件一致", "Nomor kontainer sesuai dengan dokumen transportasi"),
    ("车辆号牌与运输文件一致", "Nomor polisi kendaraan sesuai dengan dokumen transportasi"),
    ("封条编号与运输文件一致", "Nomor segel sesuai dengan dokumen transportasi"),
    ("封条安装位置正确、锁紧牢固、外观完好，无人为损", "Segel berada pada posisi yang benar, terkunci kuat, tampak utuh, dan tidak dirusak"),
    ("集装箱门锁杆、搭扣及柜门结构正常，无异常", "Batang pengunci, kait, dan struktur pintu kontainer dalam kondisi normal"),
    ("车辆及货柜外观检查无异常", "Pemeriksaan luar kendaraan dan kontainer tidak menemukan kelainan"),
    ("封条编号已记录于运输文件", "Nomor segel telah dicatat pada dokumen transportasi"),
    ("封条编号已通知收货方（电子邮件/EDI/运输文件等）", "Nomor segel telah diberitahukan kepada penerima (email/EDI/dokumen transportasi, dll.)"),
]


def section(ws, row, cols, text):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=cols)
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = f(10, True, WHITE)
    cell.fill = GROUP_FILL
    cell.alignment = LEFT
    for c in range(2, cols + 1):
        ws.cell(row=row, column=c).fill = GROUP_FILL
    ws.row_dimensions[row].height = 22
    return row + 1


def sheet_release(wb, company, meta, c, manual):
    ws = wb.create_sheet(f"5 Checklist {c['code'].split('柜')[-1]}"[:31])
    cols = 8
    setup(ws, [6, 22, 26, 20, 22, 12, 12, 24], landscape=False)
    m = manual.get(c["code"], {})
    row = title(ws, cols, "装柜完成后放行检查表", "Daftar Pemeriksaan Pelepasan Kendaraan Setelah Pemuatan Kontainer", company, meta)
    info = [(("装柜日期", "Tanggal pemuatan"), c["load_date"], ("装柜结束时间", "Waktu selesai pemuatan"), m.get("finish", "")),
            (("集装箱编号", "Nomor kontainer"), c["container"], ("封条编号", "Nomor segel"), c["seal"]),
            (("订单/PO号", "Nomor pesanan/PO"), f"{c['code']}  ·  BL {c['bl']}", ("承运商", "Pengangkut"), m.get("trucking", "")),
            (("司机姓名", "Nama pengemudi"), m.get("driver", ""), ("车辆号牌", "Nomor polisi kendaraan"), m.get("nopol", ""))]
    info_top = row
    for left_label, left_value, right_label, right_value in info:
        for (c1, c2, end), label, value in (((1, 2, 4), left_label, left_value), ((5, 5, 8), right_label, right_value)):
            ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
            cell = ws.cell(row=row, column=c1, value=f"{label[0]}\n{label[1]}")
            cell.font = f(8, True, NAVY)
            cell.fill = PatternFill("solid", fgColor="E8EEF7")
            cell.alignment = LEFT
            ws.merge_cells(start_row=row, start_column=c2 + 1, end_row=row, end_column=end)
            v = ws.cell(row=row, column=c2 + 1, value=value)
            v.font = f(10, True)
            v.alignment = LEFT
            for col in range(c1, end + 1):
                ws.cell(row=row, column=col).border = BOX
                if col > c2:
                    ws.cell(row=row, column=col).fill = INPUT_FILL if value in (None, "") else AUTO_FILL
        ws.row_dimensions[row].height = 32
        row += 1
    outline(ws, info_top, row - 1, cols)
    row += 1
    row = section(ws, row, cols, "一、放行检查项目    I. Daftar Pemeriksaan Sebelum Pelepasan")
    for col, text in ((1, "NO."), (2, "检查项目\nItem pemeriksaan"), (6, "确认\nKonfirmasi"), (7, "签名\nParaf"), (8, "备注\nCatatan")):
        head_cell(ws, row, col, text)
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=5)
    for col in range(3, 6):
        ws.cell(row=row, column=col).border = BOX
    ws.row_dimensions[row].height = 30
    row += 1
    first = row
    for n, (zh, idn) in enumerate(CHECKLIST, start=1):
        remark = {5: f"Master: {c['container']}", 7: f"Master: {c['seal']}"}.get(n, "")
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=5)
        values = {1: n, 2: f"{zh}\n{idn}", 6: m.get(f"check{n}", ""), 7: "", 8: remark}
        for col in range(1, 9):
            cell = ws.cell(row=row, column=col, value=values.get(col))
            cell.font = f(12 if col == 6 else 9, col == 6, NAVY if col == 6 else INK)
            cell.alignment = CENTER if col in (1, 6, 7) else LEFT
            cell.border = BOX
            if col == 6 and not values.get(6):
                cell.fill = INPUT_FILL
            elif col == 8 and remark:
                cell.fill = AUTO_FILL
            elif n % 2 == 0:
                cell.fill = ZEBRA
        ws.row_dimensions[row].height = 32
        row += 1
    dropdown(ws, CEK, f"F{first}:F{row - 1}", "√ = sesuai, N/A = tidak berlaku, × = tidak sesuai")
    mark_bad(ws, f"F{first}:F{row - 1}", "×")
    outline(ws, first - 1, row - 1, cols)
    row += 1
    row = section(ws, row, cols, "二、异常记录（如有）    II. Catatan Ketidakwajaran (Jika Ada)")
    spans = ((1, 3, "异常内容\nKeterangan ketidakwajaran"), (4, 5, "处理措施\nTindakan penanganan"), (6, 7, "责任人\nPenanggung jawab"), (8, 8, "完成日期\nTanggal selesai"))
    for c1, c2, text in spans:
        if c2 > c1:
            ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
        for k in range(c1, c2 + 1):
            head_cell(ws, row, k, text if k == c1 else None)
    ws.row_dimensions[row].height = 30
    row += 1
    for _ in range(3):
        for c1, c2, _text in spans:
            if c2 > c1:
                ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
            for k in range(c1, c2 + 1):
                ws.cell(row=row, column=k).border = BOX
        ws.row_dimensions[row].height = 24
        row += 1
    row += 1
    row = section(ws, row, cols, "三、放行确认    III. Konfirmasi Pelepasan")
    for zh, idn in (("□ 以上检查项目全部符合要求，同意车辆放行。", "Semua item di atas memenuhi persyaratan; kendaraan disetujui berangkat."),
                    ("□ 存在异常，已停止放行，并通知安全经理处理。", "Ada ketidakwajaran; pelepasan dihentikan dan manajer keamanan sudah diberi tahu.")):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=cols)
        cell = ws.cell(row=row, column=1, value=f"{zh}\n      {idn}")
        cell.font = f(10)
        cell.alignment = LEFT
        ws.row_dimensions[row].height = 32
        row += 1
    row = signatures(ws, row, cols, (("检查人", "Pemeriksa"), ("负责人", "Penanggung jawab"), ("日期", "Tanggal")))
    ws.print_area = f"A1:H{row}"


def parse_time(text):
    """'08:15' atau '8.15' menjadi datetime.time supaya rumus jam di Excel jalan."""
    if isinstance(text, datetime.time):
        return text
    raw = str(text or "").strip().replace(".", ":")
    if not raw:
        return None
    try:
        hour, minute = (raw.split(":") + ["0"])[:2]
        return datetime.time(int(hour), int(minute))
    except ValueError:
        return None


def export_forms(path, company, customer, containers, samples=None, manual=None):
    """containers: list dict code, bl, container, seal, load_date, goods, cartons, trip (menit), items [{sku, name, qty, gw}].
    samples: {SKU: {"gw": [g1, g2, g3]}}. manual: {code: {nopol, trailer, driver, ...}}."""
    samples, manual = samples or {}, manual or {}
    bls = sorted({str(c["bl"]) for c in containers if c.get("bl")})
    days = sorted({str(c["load_date"]) for c in containers if c.get("load_date")})
    meta = (f"BL {', '.join(bls) or '-'}   ·   {len(containers)} kontainer: {', '.join(c['code'].split('柜')[-1] for c in containers)}"
            f"   ·   Tanggal muat {', '.join(days) or '-'}   ·   Dibuat {datetime.date.today():%d/%m/%Y}")
    wb = Workbook()
    sheet_container(wb, company, meta, containers, manual)
    sheet_seal(wb, company, meta, containers, manual)
    sheet_transport(wb, company, meta, containers, manual)
    sheet_weight(wb, company, customer, meta, containers, samples, manual)
    for c in containers:
        sheet_release(wb, company, meta, c, manual)
    wb.properties.creator = f"Dockit V{VERSION}"
    wb.save(path)
    return path
