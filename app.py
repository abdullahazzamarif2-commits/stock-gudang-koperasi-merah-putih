from flask import Flask, jsonify, request, render_template
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime
import os, json

app = Flask(__name__)
DATA_FILE   = os.path.join(os.path.dirname(__file__), "data.xlsx")
TRX_FILE    = os.path.join(os.path.dirname(__file__), "transaksi.json")

# ── helpers: barang ────────────────────────────────────────────────────────────

def load_data():
    if not os.path.exists(DATA_FILE):
        return []
    wb = load_workbook(DATA_FILE, data_only=True)
    ws = wb["Daftar Barang"]
    items = []
    for row in ws.iter_rows(min_row=5, values_only=True):
        no = row[0]
        if no is None or str(no).upper() == "TOTAL":
            break
        kode, nama, kat, sat, stok, beli, jual = (
            row[1], row[2], row[3], row[4], row[5], row[6], row[7]
        )
        if not kode:
            break
        stok  = int(stok  or 0)
        beli  = int(beli  or 0)
        jual  = int(jual  or 0)
        margin = round(((jual - beli) / beli * 100), 2) if beli else 0
        items.append(dict(
            kode=kode, nama=nama, kategori=kat, satuan=sat,
            stok=stok, harga_beli=beli, harga_jual=jual, margin=margin
        ))
    return items


def save_data(items):
    wb = Workbook()
    ws = wb.active
    ws.title = "Daftar Barang"

    HEADER_BG  = "1F4E79"
    SUBHDR_BG  = "2E75B6"
    ALT_ROW_BG = "D6E4F0"
    WHITE      = "FFFFFF"
    TOTAL_BG   = "BDD7EE"

    header_font = Font(name="Arial", bold=True, color=WHITE, size=11)
    subhdr_font = Font(name="Arial", bold=True, color=WHITE, size=10)
    body_font   = Font(name="Arial", size=10)
    total_font  = Font(name="Arial", bold=True, size=10)
    title_font  = Font(name="Arial", bold=True, size=14, color="1F4E79")
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left   = Alignment(horizontal="left",   vertical="center")
    right  = Alignment(horizontal="right",  vertical="center")
    thin   = Side(style="thin", color="AAAAAA")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.merge_cells("A1:J1")
    ws["A1"] = "SPREADSHEET BARANG DAGANGAN"
    ws["A1"].font = title_font
    ws["A1"].alignment = center
    ws["A1"].fill = PatternFill("solid", start_color="DDEEFF")
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:J2")
    ws["A2"] = "Toko / Perusahaan Anda"
    ws["A2"].font = Font(name="Arial", italic=True, size=10, color="555555")
    ws["A2"].alignment = center

    headers = [
        ("No.", 5), ("Kode Barang", 14), ("Nama Barang", 28),
        ("Kategori", 16), ("Satuan", 9), ("Stok", 9),
        ("Harga Beli\n(Rp)", 14), ("Harga Jual\n(Rp)", 14),
        ("Margin\n(%)", 11), ("Total Nilai\nInventory (Rp)", 20),
    ]
    for col, (hdr, width) in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col, value=hdr)
        cell.font = subhdr_font
        cell.fill = PatternFill("solid", start_color=SUBHDR_BG)
        cell.alignment = center
        cell.border = border
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.row_dimensions[4].height = 32

    alt = False
    for i, d in enumerate(items, 1):
        row = i + 4
        bg  = ALT_ROW_BG if alt else WHITE
        alt = not alt
        values = [
            i, d["kode"], d["nama"], d["kategori"], d["satuan"],
            d["stok"], d["harga_beli"], d["harga_jual"],
            f"=((H{row}-G{row})/G{row})*100",
            f"=F{row}*G{row}",
        ]
        aligns = [center, center, left, center, center, center, right, right, center, right]
        for col, (val, aln) in enumerate(zip(values, aligns), 1):
            cell = ws.cell(row=row, column=col, value=val)
            cell.font = body_font
            cell.fill = PatternFill("solid", start_color=bg)
            cell.alignment = aln
            cell.border = border
            if col in (7, 8, 10):
                cell.number_format = '#,##0'
            elif col == 9:
                cell.number_format = '0.0"%"'

    last_data = 4 + len(items)
    total_row = last_data + 1
    ws.merge_cells(f"A{total_row}:E{total_row}")
    tc = ws.cell(row=total_row, column=1, value="TOTAL")
    tc.font = total_font
    tc.fill = PatternFill("solid", start_color=TOTAL_BG)
    tc.alignment = center
    tc.border = border
    for col in range(6, 11):
        c = ws.cell(row=total_row, column=col)
        c.fill = PatternFill("solid", start_color=TOTAL_BG)
        c.font = total_font
        c.border = border
        if col == 6:
            c.value = f"=SUM(F5:F{last_data})"
            c.alignment = center
        elif col == 9:
            c.value = f"=AVERAGE(I5:I{last_data})"
            c.alignment = center
            c.number_format = '0.0"%"'
        elif col == 10:
            c.value = f"=SUM(J5:J{last_data})"
            c.alignment = right
            c.number_format = '#,##0'

    ws.freeze_panes = "A5"
    wb.save(DATA_FILE)


# ── helpers: transaksi ─────────────────────────────────────────────────────────

def load_transaksi():
    if not os.path.exists(TRX_FILE):
        return []
    with open(TRX_FILE, "r", encoding="utf-8") as f:
        return json.load(f)


def save_transaksi(data):
    with open(TRX_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def next_no_transaksi(transaksi_list):
    if not transaksi_list:
        return "TRX-0001"
    last = transaksi_list[-1].get("no_transaksi", "TRX-0000")
    num  = int(last.split("-")[-1]) + 1
    return f"TRX-{num:04d}"


# ── routes: barang ─────────────────────────────────────────────────────────────

@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/barang", methods=["GET"])
def get_barang():
    items = load_data()
    q   = request.args.get("q", "").lower()
    kat = request.args.get("kategori", "")
    if q:
        items = [d for d in items if q in d["nama"].lower() or q in d["kode"].lower()]
    if kat:
        items = [d for d in items if d["kategori"] == kat]
    return jsonify(items)


@app.route("/api/barang", methods=["POST"])
def add_barang():
    body  = request.get_json()
    items = load_data()
    if any(d["kode"] == body.get("kode") for d in items):
        return jsonify({"error": "Kode sudah ada"}), 400
    beli = int(body.get("harga_beli", 0))
    jual = int(body.get("harga_jual", 0))
    item = dict(
        kode=body["kode"], nama=body["nama"],
        kategori=body.get("kategori", "Lainnya"),
        satuan=body.get("satuan", "Pcs"),
        stok=int(body.get("stok", 0)),
        harga_beli=beli, harga_jual=jual,
        margin=round(((jual - beli) / beli * 100), 2) if beli else 0,
    )
    items.append(item)
    save_data(items)
    return jsonify(item), 201


@app.route("/api/barang/<kode>", methods=["PUT"])
def update_barang(kode):
    body  = request.get_json()
    items = load_data()
    idx   = next((i for i, d in enumerate(items) if d["kode"] == kode), None)
    if idx is None:
        return jsonify({"error": "Tidak ditemukan"}), 404
    beli = int(body.get("harga_beli", items[idx]["harga_beli"]))
    jual = int(body.get("harga_jual", items[idx]["harga_jual"]))
    items[idx].update(dict(
        kode=body.get("kode", kode),
        nama=body.get("nama", items[idx]["nama"]),
        kategori=body.get("kategori", items[idx]["kategori"]),
        satuan=body.get("satuan", items[idx]["satuan"]),
        stok=int(body.get("stok", items[idx]["stok"])),
        harga_beli=beli, harga_jual=jual,
        margin=round(((jual - beli) / beli * 100), 2) if beli else 0,
    ))
    save_data(items)
    return jsonify(items[idx])


@app.route("/api/barang/<kode>", methods=["DELETE"])
def delete_barang(kode):
    items = load_data()
    new   = [d for d in items if d["kode"] != kode]
    if len(new) == len(items):
        return jsonify({"error": "Tidak ditemukan"}), 404
    save_data(new)
    return jsonify({"deleted": kode})


# ── routes: kasir / transaksi ──────────────────────────────────────────────────

@app.route("/api/transaksi", methods=["GET"])
def get_transaksi():
    """Ambil semua riwayat transaksi, opsional filter tanggal (YYYY-MM-DD)."""
    semua  = load_transaksi()
    tanggal = request.args.get("tanggal", "")
    if tanggal:
        semua = [t for t in semua if t.get("tanggal", "").startswith(tanggal)]
    return jsonify(semua)


@app.route("/api/transaksi", methods=["POST"])
def buat_transaksi():
    """
    Proses transaksi kasir.

    Body JSON:
    {
        "items": [
            {"kode": "BRG-001", "qty": 2},
            ...
        ],
        "bayar": 100000
    }
    """
    body  = request.get_json()
    keranjang = body.get("items", [])
    bayar     = int(body.get("bayar", 0))

    if not keranjang:
        return jsonify({"error": "Keranjang kosong"}), 400

    barang_db = load_data()
    barang_map = {b["kode"]: b for b in barang_db}

    detail_items = []
    total = 0

    for entry in keranjang:
        kode = entry.get("kode")
        qty  = int(entry.get("qty", 1))
        if kode not in barang_map:
            return jsonify({"error": f"Barang {kode} tidak ditemukan"}), 404
        b = barang_map[kode]
        if b["stok"] < qty:
            return jsonify({"error": f"Stok {b['nama']} tidak cukup (sisa {b['stok']})"}), 400
        subtotal = b["harga_jual"] * qty
        total   += subtotal
        detail_items.append({
            "kode"       : kode,
            "nama"       : b["nama"],
            "satuan"     : b["satuan"],
            "harga_jual" : b["harga_jual"],
            "qty"        : qty,
            "subtotal"   : subtotal,
        })

    if bayar < total:
        return jsonify({"error": f"Uang kurang. Total: {total}, Bayar: {bayar}"}), 400

    # Kurangi stok
    for entry in keranjang:
        barang_map[entry["kode"]]["stok"] -= int(entry["qty"])
    save_data(list(barang_map.values()))

    # Simpan transaksi
    semua = load_transaksi()
    trx = {
        "no_transaksi": next_no_transaksi(semua),
        "tanggal"     : datetime.now().isoformat(),
        "items"       : detail_items,
        "total"       : total,
        "bayar"       : bayar,
        "kembalian"   : bayar - total,
    }
    semua.append(trx)
    save_transaksi(semua)

    return jsonify(trx), 201


@app.route("/api/transaksi/<no_transaksi>", methods=["GET"])
def get_transaksi_detail(no_transaksi):
    semua = load_transaksi()
    trx   = next((t for t in semua if t["no_transaksi"] == no_transaksi), None)
    if not trx:
        return jsonify({"error": "Transaksi tidak ditemukan"}), 404
    return jsonify(trx)


# ── routes: stats ──────────────────────────────────────────────────────────────

@app.route("/api/stats", methods=["GET"])
def stats():
    items = load_data()
    total_item  = len(items)
    total_stok  = sum(d["stok"] for d in items)
    total_inv   = sum(d["stok"] * d["harga_beli"] for d in items)
    avg_margin  = round(sum(d["margin"] for d in items) / total_item, 2) if total_item else 0
    per_kategori = {}
    for d in items:
        k = d["kategori"]
        per_kategori[k] = per_kategori.get(k, 0) + 1

    semua = load_transaksi()
    hari_ini = datetime.now().strftime("%Y-%m-%d")
    trx_hari_ini = [t for t in semua if t.get("tanggal", "").startswith(hari_ini)]
    omset_hari_ini = sum(t["total"] for t in trx_hari_ini)

    return jsonify(dict(
        total_item       = total_item,
        total_stok       = total_stok,
        total_inventori  = total_inv,
        avg_margin       = avg_margin,
        per_kategori     = per_kategori,
        total_transaksi  = len(semua),
        trx_hari_ini     = len(trx_hari_ini),
        omset_hari_ini   = omset_hari_ini,
    ))


if __name__ == "__main__":
    app.run(debug=True, port=5000)