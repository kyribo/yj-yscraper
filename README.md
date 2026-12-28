# yfinance-scraper

Project Python berbasis `uv` untuk mengambil data historis dan fundamental saham Indonesia (BEI/IDX, akhiran `.JK`) menggunakan `yfinance`.

## Prasyarat

- [`uv`](https://docs.astral.sh/uv/) (Python 3.12 sudah dikonfigurasi di `.python-version`)

## Aktivasi Virtual Environment

```bash
source .venv/bin/activate
```

Atau jalankan langsung tanpa aktivasi manual menggunakan `uv run`.

## Scraper Fundamental (Excel `.xlsx`)

Membaca daftar kode saham dari `stk-cd.txt` secara paralel (`ThreadPoolExecutor` + retry backoff) lalu mengekspor `Market Cap`, `Release Date` (`Q1`/`H1`/`Q3`/`FY`), `Revenue`, `Net Income`, `PER Annualized`, dan `PBV` ke file Excel ber-timestamp di folder `data/` (sheet: `Latest`, `All Periods`, `Raw (IDR)`, dan `Errors` jika ada ticker gagal):

```bash
uv run yscrap
```

Contoh dengan opsi paralel & kontrol:

```bash
uv run yscrap --input stk-cd.txt --output-dir data --log-dir logs --workers 4 --retries 3 --delay 0.2
uv run yscrap --workers 4 --limit 100                # uji 100 saham pertama
uv run yscrap --workers 4 --skip-release-date        # lebih cepat (lewati earnings_dates)
```

Fitur keandalan bawaan:
- **`CrumbGuard`**: mencegah bug `yfinance` saat `getcrumb` kena HTTP 429 (mereset crumb yang ter-poison agar `t.info` tidak gagal diam-diam menjadi `401 Invalid Crumb`).
- **Validasi `t.info`**: jika `t.info` kosong/gagal, ticker otomatis di-retry (tidak pernah diam-diam mengasumsikan `IDR` untuk emiten `USD`).
- **Hanya rilis periodik**: hanya mengambil laporan rilis periodik (`Q1`/`H1`/`Q3`/`FY`) tanpa fallback TTM; emiten yang laporan periodiknya kosong di `yfinance` ditandai `No Data`.
- **Tahun buku non-Desember**: otomatis mengikuti `lastFiscalYearEnd` (mis. `AMOR.JK` berakhir Juni).
- **Logging per eksekusi**: detail lengkap (retry, `No Data`, warning/error `yfinance`, dan ringkasan kesehatan `429`/`401`/`crumb`) disimpan di `logs/yscrap_YYYYMMDD_HHMMSS.log`.

Nilai laporan keuangan dalam mata uang selain IDR (mis. USD untuk `ADRO`/`PTRO`) otomatis dikonversi ke IDR menggunakan kurs penutupan `<CCY>IDR=X` pada akhir periode terkait.

## Scraper Historis OHLCV (CSV)

Jalankan scraper default (`^JKSE`, `BBCA`, `BBRI`, `BMRI`, `TLKM`, `ASII`, periode `1mo`, interval `1d`):

```bash
uv run yfinance-scraper
```

Contoh kustom:

```bash
uv run yfinance-scraper --tickers BBCA BBRI GOTO ^JKSE --period 6mo --interval 1d --output-dir data
```

## Tambah Package Baru

```bash
uv add nama-package
```
