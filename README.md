# Tools MIND FWA Surge

**Generator MIND (web)**: buka `indexmind.html` di browser. Tempel daftar MIND No + DU ID CSG, pilih subcon, gudang pick-up, format (.xlsx / .pdf), lalu unduh semua file MIND dalam satu ZIP.

Cara buka: klik `indexmind.html` di repo → tombol **Download raw file** → buka file hasil unduhan di Chrome/Safari (semua library sudah tertanam di file, jadi bisa dipakai tanpa internet dan tanpa claude.ai).

Selain itu ada juga tools Excel untuk membuat dokumen MIND (delivery note, sheet **Outbound**) dari file mentahan, plus macro untuk generate banyak file MIND sekaligus.

## Isi repo

| File | Fungsi |
|---|---|
| `indexmind.html` | Generator MIND versi web (sama dengan artifact Generator MIND FWA Surge) |
| `Tools MIND FWA Surge.xlsx` | Tools utama: sheet **Input**, **Data Mentah**, **Master**, dan **Outbound** (template MIND) |
| `src/GenerateMIND.bas` | Macro VBA `GenerateAllMIND`: membuat 1 file MIND per baris di sheet Input |

## Cara pakai

1. Buka `Tools MIND FWA Surge.xlsx`.
2. Paste file mentahan ke sheet **Data Mentah**.
3. Isi sheet **Input** per baris: MIND No (kolom B), DU ID CSG (kolom C), Subcon (kolom D, dropdown POCA / ADW / CCSI).
4. Untuk 1 dokumen: pilih MIND No di sel **S2** sheet Outbound, lalu print / save.
5. Untuk banyak dokumen sekaligus:
   - Excel → Tools/Developer → Visual Basic → File → Import File → pilih `src/GenerateMIND.bas`.
   - Simpan tools sebagai **.xlsm** (Excel Macro-Enabled Workbook).
   - Jalankan macro `GenerateAllMIND`. Hasil tersimpan di folder `Output MIND <tanggal jam>` di sebelah file tools, nama file `MIND_DUID_SUBCON.xlsx`.
   - Di Mac, klik **Grant Access** saat diminta.

## Mapping kolom (Outbound ← Data Mentah)

| Sel template | Isi | Sumber |
|---|---|---|
| B1 / N1 | MIND No | Input kolom B |
| E9 Site ID/Name | Pool Source | Data Mentah kolom H |
| I9 Pick-up Address, O9 PIC | Alamat & PIC gudang | Master, berdasarkan pool (Setu / Tambun / Cakung) |
| E13 Delivery To | DU ID CSG | Data Mentah kolom A |
| I13 Delivery Address | Site Address | Data Mentah kolom F |
| O13 PIC penerima | PIC subcon | Master, berdasarkan Subcon |
| M8 / O8 | Tanggal | `=TODAY()+1` / `=M8+1` |
| Baris 17 | Item | Surge Cabinet, 1 PCS |

Data gudang dan PIC subcon (nama & nomor HP) ada di sheet **Master**. Ubah di sana bila ada perubahan.

## Catatan

- File hasil generate tidak di-commit (lihat `.gitignore`).
- Repo ini berisi nomor HP PIC, jadi sebaiknya tetap **private**.
