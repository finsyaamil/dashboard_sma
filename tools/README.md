# Update data dashboard SMA

Dashboard: `index.html` (template SEA, single file). Script: `tools/update_data.py` (hanya butuh openpyxl + node).

## Sumber (Google Drive, konektor Google_Drive → download_file_content)

| Argumen | File | fileId | Export |
|---|---|---|---|
| `--cash` | SMA Cash Management Report | `10DVC335043YghUXteA9bt0Hn-UyUJLQD0NsXA5SXhH0` | xlsx (`application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`) |
| `--so` | 2026 - SO Related SMA | `1OsX9AtvQxNcOr-h4LYe2-58ML8YnlF5yLN2t6lqs96Q` | `text/csv` (tab pertama = transaksi SO) |
| `--piutang` | Data Piutang SMA | `17Mk-VNMDA3GZpnattpSgHIDVebExfGVJK_JPt1AjCl4` | xlsx (sheet `drcr`) |

Catatan:
- "Data Piutang SMA (Resume) 2026" dan "2018-2026_SO_Related_SMA" **tidak bisa** diekspor (terlalu besar). Tab Product isinya sama dengan agregasi "2026 - SO Related SMA" (126 rb baris, hanya ±1 rb terisi, semua 2026).
- Kalau "service unavailable": ulangi s.d. 3x dengan jeda ±1 menit. Sumber yang tetap gagal → hilangkan argumennya (blok itu tidak diubah).

## Jalankan (dari root repo)

```
python3 -I tools/update_data.py --cash <cash.xlsx> --so <so.csv> --piutang <piutang.xlsx> --html index.html
```

- `--today YYYY-MM-DD` (default: hari ini WIB) — tanggal snapshot AR.
- `--dry-run` — cek saja, tidak menulis file.
- Exit 0 = OK (atau "TIDAK ADA PERUBAHAN DATA"); exit 2 = anomali → index.html **tidak** ditulis; jangan push.

Yang diganti: omzet, budget, saldo, cash projection, cash flow, schedule, P&L (`data_lr`; bila kosong untuk SMA → `lr_2026`), LPK/neraca, SO (Analysis + Top 10 Overview), AR (snapshot dari `drcr` ditambahkan ke `tools/ar_history.csv`, aging & status dihitung per tanggal run: jatuh tempo ≤0 hari, peringatan 1–5 hari, aman >5 hari).
AP/Hutang & Inventory SMA belum punya sumber → tetap kosong.

Validasi bawaan: tanggal omzet/saldo tidak mundur, neraca seimbang (<Rp 1.000), jumlah `<script>`/`<iframe>` tetap, `node --check` semua blok script inline.

Commit `index.html` dan `tools/ar_history.csv` bersama.
