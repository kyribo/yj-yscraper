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
uv run yscrap --input stk-cd.txt --output-dir data --workers 6 --retries 3
uv run yscrap --workers 6 --limit 20                 # uji cepat 20 saham pertama
uv run yscrap --workers 6 --skip-release-date        # lebih cepat (lewati earnings_dates)
```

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
