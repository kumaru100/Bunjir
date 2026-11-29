# Sistem Monitoring Risiko Banjir Bandung Timur | Kelompok 7
from calendar import monthrange
from contextlib import closing
from datetime import timedelta
from math import isclose, isfinite, sqrt
from pathlib import Path

BULAN = ("Januari", "Februari", "Maret", "April", "Mei", "Juni",
         "Juli", "Agustus", "September", "Oktober", "November", "Desember")
JUMLAH_BULAN = {2024: 12, 2025: 12, 2026: 6}
SATU_JAM = timedelta(hours=1)
Hujan = "Hujan (mm/jam)"
Luas = "Luas Tangkapan (ha)"
C = "Koefisien Limpasan C"
Lebar, Dalam = "Lebar (m)", "Kedalaman Efektif (m)"
Kemiringan, Manning = "Kemiringan (%)", "Manning n"
Lokasi, Jenis = "Lokasi/Ruas", "Jenis Data"
KAPASITAS_TERLAMPAUI = "KAPASITAS TERLAMPAUI"
NASA_KOSONG = -999
ISIAN_MANUAL = (
    (Luas, "Luas tangkapan (ha)", lambda nilai: nilai > 0),
    (C, "Koefisien limpasan C (0–1)", lambda nilai: 0 <= nilai <= 1),
    (Lebar, "Lebar saluran (m)", lambda nilai: nilai > 0),
    (Dalam, "Kedalaman saluran (m)", lambda nilai: nilai > 0),
    (Kemiringan, "Kemiringan saluran (%)", lambda nilai: nilai > 0),
    (Manning, "Manning n", lambda nilai: nilai > 0),
)


# Menghitung kecepatan dan kapasitas saluran dengan persamaan Manning.
def kapasitas_saluran(saluran):
    lebar, kedalaman = saluran[Lebar], saluran[Dalam]
    penampang = lebar * kedalaman
    radius = penampang / (lebar + 2 * kedalaman)
    kecepatan = radius ** (2 / 3) * sqrt(saluran[Kemiringan] / 100) / saluran[Manning]
    kapasitas = penampang * kecepatan * 1000
    if kapasitas <= 0:
        raise ValueError("Kapasitas saluran harus lebih dari nol.")
    return kecepatan, kapasitas


# Menghitung debit limpasan dengan Metode Rasional.
def debit_limpasan(saluran, hujan):
    return saluran[C] * hujan * saluran[Luas] * (10000 / 3600)


# Menentukan status dari persentase kapasitas yang terpakai.
def status_debit(limpasan, kapasitas):
    pemakaian = limpasan / kapasitas
    # Abaikan selisih karena pembulatan floating point di kedua ambang.
    if pemakaian > 1 and not isclose(pemakaian, 1, rel_tol=1e-12):
        return KAPASITAS_TERLAMPAUI
    return "WASPADA" if pemakaian >= 0.8 or isclose(pemakaian, 0.8, rel_tol=1e-12) else "AMAN"


# Memasangkan setiap baris Excel dengan nama kolomnya.
def baris_excel(sheet):
    baris = sheet.iter_rows(values_only=True)
    header = next(baris)
    return (dict(zip(header, nilai)) for nilai in baris)


# Mengambil parameter saluran untuk tahun dan bulan yang dipilih.
def baca_kecamatan(sheet, tahun, bulan):
    return [saluran for saluran in baris_excel(sheet)
            if saluran["Bulan"] == bulan and saluran["Tahun"] == tahun]


# Mengambil dan mengurutkan data hujan per jam untuk bulan terpilih.
def baca_hujan(sheet, tahun, bulan):
    waktu_wib, curah_hujan = "Waktu WIB", "PRECTOTCORR (mm/jam)"
    seri = []
    for row in baris_excel(sheet):
        waktu, hujan = row[waktu_wib], row[curah_hujan]
        if waktu and (waktu.year, waktu.month) == (tahun, bulan) and hujan not in (None, NASA_KOSONG):
            seri.append((waktu, hujan))
    return sorted(seri)


# Menggabungkan jam berturut-turut saat limpasan melebihi kapasitas.
def cari_jam_rawan(saluran, seri):
    periode = []
    _, kapasitas = kapasitas_saluran(saluran)
    for waktu, hujan in seri:
        limpasan = debit_limpasan(saluran, hujan)
        if status_debit(limpasan, kapasitas) != KAPASITAS_TERLAMPAUI:
            continue
        lebih = limpasan - kapasitas
        selesai = waktu + SATU_JAM
        # Jam hilang atau jam yang aman membuat waktu tidak menyambung.
        if periode and waktu == periode[-1][1]:
            mulai, _, puncak = periode[-1]
            periode[-1] = (mulai, selesai, max(puncak, lebih))
        else:
            periode.append((waktu, selesai, lebih))
    return periode


# Meminta angka lagi sampai masukan memenuhi syarat.
def minta_angka(pesan, konversi, valid):
    while True:
        try:
            nilai = konversi(input(pesan).replace(",", "."))
            if isfinite(nilai) and valid(nilai):
                return nilai
        except (ValueError, OverflowError):
            pass
        print("Masukkan angka dalam rentang yang diminta.")


# Mencetak judul dan isi tabel dengan kolom yang rata.
def tabel(header, isi):
    baris = [header, *isi]
    lebar = [max(map(len, kolom)) for kolom in zip(*baris)]
    print(" | ".join(nilai.ljust(panjang) for nilai, panjang in zip(header, lebar)))
    print("-+-".join("-" * panjang for panjang in lebar))
    for row in isi:
        print(" | ".join(nilai.ljust(panjang) for nilai, panjang in zip(row, lebar)))


# Menampilkan ringkasan, detail jam rawan, dan menyiapkan data grafik.
def tampilkan(data, seri, tahun, bulan):
    puncak_hujan = None
    if seri is not None:
        jumlah_jam = monthrange(tahun, bulan)[1] * 24
        print(f"Data hujan WIB: {len(seri)}/{jumlah_jam} jam tersedia.")
        if len(seri) < jumlah_jam:
            print("Jam dengan data hilang memutus periode.")
        print("Waktu selesai adalah batas akhir jam terakhir.")
        puncak_hujan = max(hujan for _, hujan in seri)
    ringkasan, parameter, detail, grafik, catatan_data = [], [], [], [], []
    nama_daerah = [saluran["Kecamatan"] for saluran in data]
    for nomor, saluran in enumerate(data, 1):
        nama = saluran["Kecamatan"]
        label = f"{nomor}. {nama}" if nama_daerah.count(nama) > 1 else nama
        hujan = saluran[Hujan] if seri is None else puncak_hujan
        v, kapasitas = kapasitas_saluran(saluran)
        q = debit_limpasan(saluran, hujan)
        grafik.append((label, q, kapasitas))
        row = [str(nomor), nama, saluran[Jenis], f"{hujan:.2f}", f"{q:.2f}",
               f"{kapasitas:.2f}", f"{max(0, q - kapasitas):.2f}", f"{q / kapasitas:.1%}",
               status_debit(q, kapasitas)]
        parameter.append([str(nomor), saluran[Lokasi] or "-", f"{saluran[Luas]:g}", f"{saluran[C]:g}",
                          f"{saluran[Lebar]:g} × {saluran[Dalam]:g}", f"{v:.2f}"])
        if seri is not None:
            periode = cari_jam_rawan(saluran, seri)
            row.append(str(sum((akhir - awal) // SATU_JAM for awal, akhir, _ in periode)))
            for mulai, selesai, puncak in periode:
                detail.append([str(nomor), nama, f"{mulai:%d/%m %H:%M}", f"{selesai:%d/%m %H:%M}",
                               str((selesai - mulai) // SATU_JAM), f"{puncak:.2f}"])
        ringkasan.append(row)
        catatan = saluran.get("Keterangan") or ""
        if saluran[Jenis] != "AKTUAL" and "belum terverifikasi" not in catatan:
            catatan = f"Kondisi drainase aktual belum terverifikasi. {catatan}".strip()
        if catatan:
            catatan_data.append((nomor, catatan))
    print("\nDebit dalam L/dtk. Ringkasan memakai intensitas puncak untuk menu Jam Rawan.")
    header = ["No", "Kecamatan", "Data", "mm/jam", "Limpasan", "Kapasitas", "Lebih", "Pakai", "Status"]
    tabel(header + (["Jam rawan"] if seri is not None else []), ringkasan)
    if detail:
        print("\nPeriode potensi kelebihan kapasitas")
        tabel(["No", "Kecamatan", "Mulai WIB", "Selesai WIB", "Jam", "Lebih maks."], detail)
    elif seri is not None:
        print("\nTidak ada jam rawan pada data yang tersedia.")
    print("\nRuas dan cakupan data")
    tabel(["No", "Ruas", "A (ha)", "C", "b × h (m)", "V (m/dtk)"], parameter)
    for nomor, catatan in catatan_data:
        print(f"{nomor}. {catatan}")
    print("Hasil simulasi. Ambang WASPADA: 80–100%.")
    return grafik


# Menyimpan grafik perbandingan limpasan dan kapasitas sebagai PNG.
def simpan_grafik(data, tahun, bulan, nama_menu):
    import matplotlib

    matplotlib.use("Agg")
    from matplotlib import pyplot as plt

    nama, limpasan, kapasitas = zip(*data)
    posisi = range(len(nama))
    fig, ax = plt.subplots(figsize=(10, max(4, 0.60 * len(nama) + 1.7)), layout="constrained")
    ax.barh([i - 0.17 for i in posisi], limpasan, height=0.32, color="#176A95", label="Debit limpasan puncak")
    ax.barh([i + 0.17 for i in posisi], kapasitas, height=0.32, color="#9AAFC0", label="Kapasitas saluran")
    ax.set_yticks(posisi, nama)
    ax.invert_yaxis()
    ax.set_xlabel("Debit (L/detik)")
    judul = f"{BULAN[bulan - 1]} {tahun}"
    ax.set_title(f"Perbandingan debit antar kecamatan\n{judul} · Simulasi", loc="left")
    ax.set_axisbelow(True)
    ax.grid(axis="x", alpha=0.24)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.14), ncols=2, frameon=False)
    folder = Path.cwd() / "grafik"
    folder.mkdir(exist_ok=True)
    file = folder / f"debit_{tahun}-{bulan:02d}_{nama_menu}.png"
    fig.savefig(file, dpi=160)
    plt.close(fig)
    print(f"Grafik: {file}")


# Membuka Excel dan membaca parameter saluran serta hujan per jam.
def impor_excel(tahun, bulan):
    from openpyxl import load_workbook

    path = Path(__file__).with_name("Data_Bandung_Timur_NASA_2024_2026.xlsx")
    with closing(load_workbook(path, read_only=True, data_only=True)) as wb:
        data = baca_kecamatan(wb["Data"], tahun, BULAN[bulan - 1])
        seri = baca_hujan(wb["NASA per Jam"], tahun, bulan)
    return data, seri


# Menjalankan pilihan tahun, bulan, dan menu analisis.
def main():
    print("=== MONITORING RISIKO BANJIR BANDUNG TIMUR ===")
    print("1. Analisis jam rawan pada wilayah Bandung Timur\n2. Simulasi manual wilayah custom")
    mode = minta_angka("Pilih mode (1–2): ", int, lambda nilai: 1 <= nilai <= 2)
    if mode == 1:
        tahun = minta_angka(f"Pilih tahun ({'/'.join(map(str, JUMLAH_BULAN))}): ", int,
                            lambda nilai: nilai in JUMLAH_BULAN)
        jumlah_bulan = JUMLAH_BULAN[tahun]
        for i, nama in enumerate(BULAN[:jumlah_bulan], 1):
            print(f"{i}. {nama}")
        bulan = minta_angka(f"Pilih bulan (1–{jumlah_bulan}): ", int,
                            lambda nilai: 1 <= nilai <= jumlah_bulan)
        data, seri = impor_excel(tahun, bulan)
    else:
        tahun = minta_angka("Tahun simulasi: ", int, lambda nilai: nilai > 0)
        bulan = minta_angka("Bulan simulasi (1–12): ", int, lambda nilai: 1 <= nilai <= 12)
        jumlah_daerah = minta_angka("Jumlah daerah: ", int, lambda nilai: nilai > 0)
        data, seri = [], None
        print("Contoh Manning n tipikal untuk beberapa kondisi saluran:")
        tabel(["Permukaan saluran", "n"], [
            ["Beton halus", "0.013"],
            ["Pasangan semen diplester", "0.020"],
            ["Baja/besi halus", "0.012"],
            ["Besi bergelombang", "0.025"],
            ["Tanah lurus, baru dibersihkan", "0.018"],
            ["Tanah lurus, setelah terlapukkan", "0.022"],
        ])
        for nomor in range(1, jumlah_daerah + 1):
            print(f"\nDaerah {nomor} dari {jumlah_daerah}")
            nama = input("Nama daerah: ").strip() or f"Daerah {nomor}"
            daerah = {"Kecamatan": nama, Lokasi: "Input manual", Jenis: "ASUMSI",
                      "Keterangan": "Parameter simulasi diisi manual oleh pengguna."}
            daerah[Hujan] = minta_angka(f"Intensitas hujan {BULAN[bulan - 1]} (mm/jam): ", float,
                                        lambda nilai: nilai >= 0)
            for kunci, pesan, valid in ISIAN_MANUAL:
                daerah[kunci] = minta_angka(f"{pesan}: ", float, valid)
            data.append(daerah)
    nama_grafik = "jam_rawan" if mode == 1 else "simulasi"
    print(f"\nBulan: {BULAN[bulan - 1]} {tahun}")
    grafik = tampilkan(data, seri, tahun, bulan)
    simpan_grafik(grafik, tahun, bulan, nama_grafik)


if __name__ == "__main__":
    main()
