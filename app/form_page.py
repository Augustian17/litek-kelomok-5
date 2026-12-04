"""Halaman Formulir Muat (V1.30): 5 formulir keamanan muat kontainer per BL/PO, diexport ke Excel."""
import collections
import datetime
import json
import os
import re
from tkinter import filedialog, messagebox

import customtkinter as ctk

import di_data as data
import form_export

PAGE_FORM = "Formulir Muat"
PAGE_FORM_PO = "Formulir Muat PO"
TRIP_MINUTES = 75
SHEETS = ["1 Cek Kontainer", "2 Catatan Segel", "3 Pemantauan", "4 Timbang", "5 Checklist"]
CALC = ("#DDF1E1", "#1D5A1B")
BAD = ("#FBE0DB", "#9A3412")
OK = ("#E6F2EA", "#14563F")
MANUAL_FILE = "formulir_muat.json"
C = data.Column


def col(key, label, kind="text", editable=False, width=110):
    return C(key, ("✎ " if editable else "") + label, kind, editable, width)


# Kolom tiap sheet. Kolom ✎ diketik di sini dan ikut ke Excel; sisanya otomatis dari Dockit.
VIEWS = {
    SHEETS[0]: [col("code", "PO/DI", width=105), col("load_date", "Tanggal", width=90), col("nopol", "Nopol truk", editable=True),
                col("trailer", "No. trailer", editable=True, width=95), col("container", "No. kontainer", width=120),
                col("driver", "Nama sopir", editable=True), col("trucking", "Perusahaan transport", editable=True, width=150),
                col("license", "No. SIM / KTP", editable=True, width=120), col("arrive", "Jam datang", editable=True, width=95),
                col("visitor", "Kartu tamu", editable=True, width=95), col("leave", "Jam keluar", editable=True, width=95),
                col("goods", "Nama barang", width=200), col("cartons", "Karton", "num", width=70), col("seal", "No. segel", width=110),
                col("condition", "Kondisi", editable=True, width=110), col("checker", "Pemeriksa", editable=True)],
    SHEETS[1]: [col("code", "PO/DI", width=105), col("load_date", "Tanggal", width=90), col("seal", "No. segel", width=115),
                col("container", "No. kontainer", width=120), col("nopol", "Nopol", editable=True),
                col("receiver", "Penerima segel", editable=True, width=130), col("taken", "Waktu ambil", editable=True, width=100),
                col("used", "Waktu pakai", editable=True, width=100), col("vvtt", "Verifikasi VVTT", editable=True, width=120), col("bl", "BL", width=130)],
    SHEETS[2]: [col("code", "PO/DI", width=105), col("container", "No. kontainer", width=120), col("nopol", "Nopol", editable=True),
                col("depart", "Jam berangkat", editable=True, width=115), col("eta", "Perkiraan tiba", width=110), col("limit", "Waktu wajar", width=100),
                col("arrived", "Tiba di tujuan", editable=True, width=115), col("late", "Alasan terlambat", editable=True, width=150),
                col("seal_state", "Kondisi segel", editable=True, width=115)],
    SHEETS[3]: [col("code", "PO/DI", width=105), col("sku", "SKU", width=190), col("name", "Nama produk", width=260), col("qty", "Karton", "num", width=70),
                col("gw", "Berat standar", "num", width=105), col("tol", "Toleransi ±3%", width=120), col("a1", "Aktual 1", "num", True, 85),
                col("a2", "Aktual 2", "num", True, 85), col("a3", "Aktual 3", "num", True, 85), col("bad", "Kelainan", width=95)],
    SHEETS[4]: [col("code", "PO/DI", width=105), col("container", "No. kontainer", width=120), col("seal", "No. segel", width=110),
                col("finish", "Jam selesai muat", editable=True, width=125), col("driver", "Sopir", editable=True), col("nopol", "Nopol", editable=True),
                col("trucking", "Pengangkut", editable=True, width=140), col("progress", "Checklist √", width=110)],
}
SHARED = {"nopol", "driver", "trucking"}  # truk yang sama: boleh disalin ke kontainer lain


def manual_path():
    return os.path.join(data.settings_dir(), MANUAL_FILE)


def load_manual():
    try:
        with open(manual_path(), encoding="utf-8") as file:
            return json.load(file)
    except (OSError, ValueError):
        return {}


def save_manual(values):
    try:
        os.makedirs(os.path.dirname(manual_path()), exist_ok=True)
        with open(manual_path(), "w", encoding="utf-8") as file:
            json.dump(values, file, ensure_ascii=False, indent=1)
    except OSError:
        pass


def to_date(value):
    if isinstance(value, datetime.datetime):
        return value.date()
    if isinstance(value, datetime.date):
        return value
    if isinstance(value, (int, float)) and value > 20000:
        return datetime.date(1899, 12, 30) + datetime.timedelta(days=int(value))
    text = str(value or "").strip()
    for pattern in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d"):
        try:
            return datetime.datetime.strptime(text[:10], pattern).date()
        except ValueError:
            continue
    return None


def add_minutes(text, minutes):
    time = form_export.parse_time(text)
    if time is None:
        return ""
    moment = datetime.datetime.combine(datetime.date.today(), time) + datetime.timedelta(minutes=minutes)
    return moment.strftime("%H:%M")


def goods_summary(names):
    """'Foam Mattress / Spring Mattress' dari nama-nama barang."""
    kinds = collections.Counter()
    for name in names:
        match = re.search(r"([A-Za-z]+\s+Mattress)", str(name or ""), re.I)
        kinds[match.group(1).title() if match else " ".join(str(name or "").split()[:2])] += 1
    return " / ".join(k for k, _ in kinds.most_common(2) if k) or "-"


class FormPage(ctk.CTkFrame):
    def __init__(self, parent, manager, profile=None):
        super().__init__(parent, fg_color="transparent")
        self.manager = manager
        self.profile = profile or data.PROFILES["DI"]
        ui = manager.ui
        self.codes = []
        self.sheet = SHEETS[0]
        self.samples = {}
        self.sample_name = ""
        self.manual = load_manual()
        self.rows = []
        self.number = ctk.StringVar()
        self.bl = ctk.StringVar()
        settings = data.load_settings()
        self.folder = ctk.StringVar(value=settings.get("form_folder") or settings.get("output_folder", ""))
        self.company = ctk.StringVar(value=settings.get("form_company", ""))
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(3, weight=1)

        top = ctk.CTkFrame(self, fg_color="transparent")
        top.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        ctk.CTkLabel(top, text="Formulir Muat", font=ui.font(26, "bold"), text_color=ui.TEXT).pack(side="left", padx=(0, 22))
        ctk.CTkLabel(top, text="Nomor BL", font=ui.font(14, "bold"), text_color=ui.TEXT).pack(side="left")
        bl_entry = ctk.CTkEntry(top, textvariable=self.bl, width=170, height=42, corner_radius=9, border_color=ui.BORDER, font=ui.font(14))
        bl_entry.pack(side="left", padx=(8, 6))
        bl_entry.bind("<Return>", lambda _: self.open_bl())
        ui.button(top, "Ambil BL", self.open_bl, primary=True, width=96, height=42).pack(side="left", padx=(0, 16))
        ctk.CTkLabel(top, text=f"atau Nomor {self.profile.name}", font=ui.font(14, "bold"), text_color=ui.TEXT).pack(side="left")
        number_entry = ctk.CTkEntry(top, textvariable=self.number, width=100, height=42, corner_radius=9, border_color=ui.BORDER, font=ui.font(14))
        number_entry.pack(side="left", padx=8)
        number_entry.bind("<Return>", lambda _: self.add_number())
        ui.button(top, "+ Tambah", self.add_number, width=90, height=42).pack(side="left")
        self.info = ctk.CTkLabel(top, text="", font=ui.font(12), text_color=ui.MUTED, anchor="w")
        self.info.pack(side="left", padx=10, fill="x", expand=True)

        self.chips = ctk.CTkFrame(self, fg_color="transparent")
        self.chips.grid(row=1, column=0, sticky="ew")

        bar = ctk.CTkFrame(self, fg_color="transparent")
        bar.grid(row=2, column=0, sticky="ew", pady=(4, 8))
        self.tabs = ctk.CTkSegmentedButton(bar, values=SHEETS, command=self.set_sheet, font=ui.font(13), height=34,
                                           selected_color=ui.ACCENT, selected_hover_color=ui.ACCENT_HOVER)
        self.tabs.set(self.sheet)
        self.tabs.pack(side="left")
        ui.button(bar, "Isi dari file timbang", self.load_samples, width=150).pack(side="right")
        ui.button(bar, "Salin truk ke semua", self.copy_truck, width=150).pack(side="right", padx=6)
        self.hint = ctk.CTkLabel(bar, text="✎ = diketik di sini · hijau = dihitung · merah = perlu dicek",
                                 font=ui.font(12), text_color=ui.MUTED)
        self.hint.pack(side="right", padx=10)

        holder = ctk.CTkFrame(self, fg_color=ui.CARD, border_color=ui.BORDER, border_width=1, corner_radius=12)
        holder.grid(row=3, column=0, sticky="nsew")
        holder.grid_columnconfigure(0, weight=1)
        holder.grid_rowconfigure(0, weight=1)
        self.holder = holder
        self.grids = {}
        self.build_grid()

        bottom = ctk.CTkFrame(self, fg_color="transparent")
        bottom.grid(row=4, column=0, sticky="ew", pady=(8, 0))
        bottom.grid_columnconfigure(3, weight=1)
        ctk.CTkLabel(bottom, text="Perusahaan", font=ui.font(13, "bold"), text_color=ui.TEXT).grid(row=0, column=0, padx=(0, 8))
        ctk.CTkEntry(bottom, textvariable=self.company, width=260, height=34, font=ui.font(13),
                     placeholder_text="Nama di kepala formulir").grid(row=0, column=1, padx=(0, 14))
        ctk.CTkLabel(bottom, text="Simpan ke", font=ui.font(13, "bold"), text_color=ui.TEXT).grid(row=0, column=2, padx=(0, 8))
        ctk.CTkEntry(bottom, textvariable=self.folder, height=34, font=ui.font(13)).grid(row=0, column=3, sticky="ew")
        ui.button(bottom, "Pilih...", self.choose_folder, width=70).grid(row=0, column=4, padx=6)
        self.excel_button = ui.button(bottom, "Export Excel", lambda: self.export(False), width=130, height=38)
        self.excel_button.grid(row=0, column=5)
        self.pdf_button = ui.button(bottom, "Excel + PDF", lambda: self.export(True), primary=True, width=140, height=38)
        self.pdf_button.grid(row=0, column=6, padx=(6, 0))

    # ------------------------------------------------------------ data
    def build_grid(self):
        from di_ui import Grid
        for name in SHEETS:
            grid = Grid(self.holder, VIEWS[name], self.edit, flag_column=False, name=f"form_{self.profile.name}_{name[:1]}")
            grid.grid(row=0, column=0, sticky="nsew", padx=6, pady=6)
            grid.grid_remove()
            self.grids[name] = grid
        self.grids[self.sheet].grid()

    def master_row(self, key):
        return self.manager.store.index_of(self.profile).get(key)

    def container_of(self, key):
        """Data otomatis satu kontainer dari Master + item (file loading atau tab Harga)."""
        store = self.manager.store
        master = self.master_row(key)
        if master is None:
            return None
        di = self.profile.name == "DI"
        keys = {"container": "G", "seal": "H", "bl": "N", "etd": "K", "ctns": "U"} if di else {"container": "H", "seal": "I", "bl": "F", "etd": "D", "ctns": "N"}
        lines, _ = store.check_items(key, store.lines_for(key), self.profile)
        items = [{"sku": line.get("sku"), "name": " ".join(str(line.get("name") or "").split()), "qty": line.get("qty") or 0,
                  "gw": line.get("gw") if isinstance(line.get("gw"), (int, float)) else None} for line in lines if line.get("sku")]
        etd = to_date(master.get(keys["etd"]))
        load = etd - datetime.timedelta(days=1) if etd else None  # selalu berangkat H-1 dari ETD
        ctns = master.get(keys["ctns"])
        return {
            "code": key, "bl": data.format_value(master.get(keys["bl"])), "container": data.format_value(master.get(keys["container"])),
            "seal": data.format_value(master.get(keys["seal"])), "load_date": load.strftime("%d/%m/%Y") if load else "",
            "goods": goods_summary([i["name"] for i in items]), "trip": TRIP_MINUTES, "items": items,
            "cartons": int(ctns) if isinstance(ctns, (int, float)) and ctns else int(sum(i["qty"] for i in items if isinstance(i["qty"], (int, float)))),
            "shipper": data.format_value(master.get("AF")), "customer": "" if di else data.format_value(master.get("Y")),
        }

    def containers(self):
        return [c for c in (self.container_of(k) for k in self.codes) if c]

    def manual_of(self, key):
        return self.manual.setdefault(key, {})

    def filled_count(self, key):
        names = [c.key for name in SHEETS[:3] for c in VIEWS[name] if c.editable]
        values = self.manual.get(key, {})
        names = list(dict.fromkeys(names))
        return sum(1 for n in names if str(values.get(n, "")).strip()), len(names)

    # ------------------------------------------------------------ actions
    def open_bl(self):
        store = self.manager.store
        members = store.bl_of(self.profile).get(data.unique_key(self.bl.get()), [])
        if not members:
            messagebox.showinfo("Dockit", f"BL {self.bl.get().strip()} tidak ada di Master {self.profile.name}.")
            return
        self.codes = list(members)
        self.refresh()
        self.manager.ui.status.configure(text=f"BL {self.bl.get().strip()}: {len(members)} kontainer. Isi kolom ✎, lalu Export Excel.")

    def add_number(self):
        text = self.number.get().strip()
        if not text:
            return
        key = f"{self.profile.prefix}{text.split('柜')[-1]}"
        if self.master_row(key) is None:
            messagebox.showinfo("Dockit", f"{key} tidak ada di Master {self.profile.name}.")
            return
        if key not in self.codes:
            self.codes.append(key)
        self.number.set("")
        self.refresh()

    def remove_key(self, key):
        self.codes = [k for k in self.codes if k != key]
        self.refresh()

    def set_sheet(self, name):
        self.grids[self.sheet].grid_remove()
        self.sheet = name
        self.grids[name].grid()
        self.refresh()

    def copy_truck(self):
        if len(self.codes) < 2:
            return
        source = self.manual.get(self.codes[0], {})
        values = {k: source[k] for k in SHARED if str(source.get(k, "")).strip()}
        if not values:
            messagebox.showinfo("Dockit", f"Isi dulu nopol, sopir, atau perusahaan transport di baris {self.codes[0]}.")
            return
        for key in self.codes[1:]:
            self.manual_of(key).update(values)
        save_manual(self.manual)
        self.refresh()

    def load_samples(self):
        path = filedialog.askopenfilename(title="Pilih file hasil timbang (SKU, NW, GW)", filetypes=[("File Excel", "*.xlsx *.xlsm")])
        if not path:
            return
        try:
            weights = data.read_weight_file(path)
        except Exception as error:
            messagebox.showerror("Dockit", f"File timbang tidak bisa dibaca.\n\n{error}")
            return
        self.samples = {sku: {"gw": entry.get("gws") or [entry["gw"]], "date": entry.get("date")} for sku, entry in weights.items()}
        self.sample_name = os.path.basename(path)
        self.set_sheet(SHEETS[3])
        self.tabs.set(SHEETS[3])
        skus = {str(i["sku"]).upper() for c in self.containers() for i in c["items"]}
        found = len(skus & set(self.samples))
        self.manager.notify("File timbang dimuat", f"{self.sample_name} · {found} dari {len(skus)} SKU ada timbangannya")

    def choose_folder(self):
        folder = filedialog.askdirectory(title="Pilih folder penyimpanan")
        if folder:
            self.folder.set(os.path.normpath(folder))

    # ------------------------------------------------------------ table
    def edit(self, iid, column, text, check=False):
        if check:
            return column.editable
        row = self.rows[int(iid)] if int(iid) < len(self.rows) else None
        if row is None:
            return False
        value = text.strip()
        if column.key in ("arrive", "leave", "depart", "arrived", "taken", "used", "finish") and value:
            time = form_export.parse_time(value)
            if time is None:
                messagebox.showwarning("Dockit", "Isi jam dengan format jj:mm, misalnya 08:15.")
                return False
            value = time.strftime("%H:%M")
        if column.key in ("condition", "seal_state") and value:
            value = form_export.KONDISI[1] if re.search(r"tidak|异常|rusak|bad", value, re.I) else form_export.KONDISI[0]
        if column.key == "vvtt" and value:
            value = form_export.VVTT[1] if re.search(r"tidak|no|gagal", value, re.I) else form_export.VVTT[0]
        if column.key in ("a1", "a2", "a3"):
            try:
                number = data.parse_value(value, "num") if value else None
            except ValueError as exc:
                messagebox.showwarning("Dockit", str(exc))
                return False
            entry = self.samples.setdefault(row["sku"].upper(), {"gw": []})
            gws = (list(entry.get("gw") or []) + [None] * 3)[:3]
            gws[int(column.key[1]) - 1] = number
            entry["gw"] = gws
        else:
            self.manual_of(row["code"])[column.key] = value
            save_manual(self.manual)
        self.refresh()
        return True

    def table_rows(self, containers):
        rows = []
        if self.sheet == SHEETS[3]:
            for c in containers:
                for item in c["items"]:
                    gws = (list(self.samples.get(str(item["sku"]).upper(), {}).get("gw") or []) + [None] * 3)[:3]
                    gw = item["gw"]
                    tol = f"{gw * 0.97:.2f} ~ {gw * 1.03:.2f}" if gw else ""
                    actual = [g for g in gws if isinstance(g, (int, float))]
                    bad = "" if not actual or not gw else ("Ada" if min(actual) < gw * 0.97 or max(actual) > gw * 1.03 else "Tidak")
                    rows.append({"code": c["code"], "sku": item["sku"], "name": item["name"], "qty": item["qty"], "gw": gw, "tol": tol,
                                 "a1": gws[0], "a2": gws[1], "a3": gws[2], "bad": bad})
            return rows
        for c in containers:
            m = self.manual.get(c["code"], {})
            row = dict(c, **m)
            row["eta"] = add_minutes(m.get("depart"), c["trip"])
            row["limit"] = add_minutes(m.get("depart"), 90)
            checks = sum(1 for n in range(1, 13) if m.get(f"check{n}"))
            row["progress"] = f"{checks}/12 (isi di Excel)"
            rows.append(row)
        return rows

    def refresh(self):
        ui = self.manager.ui
        containers = self.containers()
        self.codes = [c["code"] for c in containers]
        if containers and not self.company.get().strip():
            self.company.set(containers[0]["shipper"])
        self.update_chips(containers)
        columns = VIEWS[self.sheet]
        self.rows = self.table_rows(containers)
        values = [[self.show(row.get(c.key), c) for c in columns] for row in self.rows]
        styles = {CALC: [], BAD: [], OK: []}
        for r, row in enumerate(self.rows):
            for i, c in enumerate(columns):
                if c.key in ("eta", "limit", "tol") and values[r][i]:
                    styles[CALC].append((r, i))
                if c.key == "bad" and row.get("bad"):
                    styles[BAD if row["bad"] == "Ada" else OK].append((r, i))
                if c.key in ("a1", "a2", "a3") and isinstance(row.get(c.key), (int, float)) and row.get("gw"):
                    if not row["gw"] * 0.97 <= row[c.key] <= row["gw"] * 1.03:
                        styles[BAD].append((r, i))
                if c.key == "arrived" and row.get("arrived") and row.get("limit") and row["arrived"] > row["limit"]:
                    styles[BAD].append((r, i))
        self.grids[self.sheet].fill(values, [""] * len(values), styles)
        if not containers:
            self.info.configure(text=f"Isi nomor BL untuk semua kontainernya, atau tambahkan nomor {self.profile.name} satu per satu.")
        else:
            bls = sorted({c["bl"] for c in containers if c["bl"]})
            days = sorted({c["load_date"] for c in containers if c["load_date"]})
            extra = f" · timbang: {self.sample_name}" if self.sample_name else ""
            self.info.configure(text=f"BL {', '.join(bls) or '-'} · muat {', '.join(days) or '-'} (H-1 ETD) · {len(containers)} kontainer{extra}")
        state = "normal" if containers else "disabled"
        self.excel_button.configure(state=state)
        self.pdf_button.configure(state=state)

    @staticmethod
    def show(value, column):
        if value is None or value == "":
            return ""
        if column.kind == "num" and isinstance(value, (int, float)):
            return f"{value:,.2f}".rstrip("0").rstrip(".") if isinstance(value, float) else f"{value:,}"
        return str(value)

    def update_chips(self, containers):
        ui = self.manager.ui
        for child in self.chips.winfo_children():
            child.destroy()
        for index, c in enumerate(containers):
            done, total = self.filled_count(c["code"])
            ready = done == total
            box = ctk.CTkFrame(self.chips, fg_color=OK[0] if ready else ui.CARD, border_color=ui.BORDER, border_width=1, corner_radius=10)
            box.pack(side="left", padx=(0, 8), pady=(0, 6))
            text = f"{c['code'].split('柜')[-1]} · {c['container'] or '-'}\nSegel {c['seal'] or '-'} · {c['cartons']} ctn · isian {done}/{total}"
            ctk.CTkLabel(box, text=text, font=ui.font(12, "bold"), text_color=OK[1] if ready else ui.TEXT, justify="left").pack(side="left", padx=(12, 4), pady=6)
            ctk.CTkButton(box, text="✕", width=26, height=26, corner_radius=8, fg_color="transparent", hover_color=ui.NEUTRAL, text_color=ui.MUTED,
                          font=ui.font(12), command=lambda k=c["code"]: self.remove_key(k)).pack(side="left", padx=(0, 6))

    # ------------------------------------------------------------ export
    def export(self, with_pdf):
        containers = self.containers()
        folder = self.folder.get().strip()
        if not containers:
            messagebox.showwarning("Dockit", "Isi nomor BL atau nomor PO/DI dulu.")
            return
        if not folder:
            messagebox.showwarning("Dockit", "Pilih folder penyimpanan dulu.")
            return
        empty = [c["code"].split("柜")[-1] for c in containers if not self.manual.get(c["code"], {}).get("nopol")]
        if empty and not messagebox.askyesno("Dockit", f"Nopol truk belum diisi untuk {', '.join(empty)}.\nKolom kosong bisa diisi nanti di Excel. Tetap export?"):
            return
        bls = sorted({c["bl"] for c in containers if c["bl"]})
        name = re.sub(r'[<>:"/\\|?*]', "_", f"Formulir_Muat_{'_'.join(bls) or containers[0]['code']}.xlsx")
        path = os.path.join(folder, name)
        if os.path.exists(path) and not messagebox.askyesno("Dockit", f"{name} sudah ada dan akan ditimpa. Lanjut?"):
            return
        customer = next((c["customer"] for c in containers if c["customer"]), "")
        try:
            os.makedirs(folder, exist_ok=True)
            form_export.export_forms(path, self.company.get().strip(), customer, containers, self.samples, self.manual)
        except PermissionError:
            messagebox.showerror("Dockit", f"{name} sedang dibuka di Excel. Tutup dulu, lalu export lagi.")
            return
        except Exception as exc:
            self.manager.notify("Formulir gagal dibuat", str(exc), "error")
            return
        settings = data.load_settings()
        settings["form_folder"] = folder
        settings["form_company"] = self.company.get().strip()
        data.save_settings(settings)
        sheets = 4 + len(containers)
        open_folder = (lambda: os.startfile(folder)) if os.name == "nt" else None
        self.manager.notify("Formulir Muat selesai dibuat" + (", lanjut PDF" if with_pdf else ""), f"{name} · {sheets} sheet", "ok",
                            action=open_folder, action_text="Buka folder" if open_folder else "")
        self.manager.ui.status.configure(text=f"Formulir Muat dibuat: {path}")
        if with_pdf:
            self.manager.open_generated([path], True)
