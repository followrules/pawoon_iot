# all_sim_sn_finder

Laporan SIM IoT bid 1 → SN device → aktivitas bulanan ke `.xlsx`.
Folder ini mandiri: module Go sendiri, `.env` sendiri, satu file program
(`all_sim_sn_finder.go`).

## Alur data

Sumber utama **`tms.iot_sim`** (default `bid = 1`), lalu di-lookup ke
`msg_center`:

```
tms.iot_sim (bid 1)                      msg_center
┌──────────────────────┐  iccid/imei   ┌──────────────────────────────┐
│ id, msisdn, iccid,   │ ────────────> │ t_device_detail (iccid,imei) │
│ imei, `group`, bid,  │               │   └─ sn ── t_device          │
│ status, date_added…  │               │      (producer, model)       │
└──────────┬───────────┘               │      ├─ t_group              │
           │ iot_id                    │      └─ sys_dept             │
           ▼                           │ t_log_online / _2 / _new     │
  tms.iot_data_usage                   └──────────────────────────────┘
  (total_bytes per tanggal)
```

1. Ambil **semua** SIM `tms.iot_sim` sesuai `-bid` (default `1`).
2. Lookup tiap SIM ke `msg_center`:
   - **ICCID** dulu — ICCID di `t_device_detail` berakhiran `F`, dibuang.
   - **IMEI fallback** — `iot_sim.imei` 14 digit vs `t_device_detail.imei`
     15 digit (digit terakhir checksum).
3. Dapat SN → group (`t_group`), dept (`sys_dept`), `producer`, `model`.
4. Hitung aktivitas per `(SN, bulan)` dari 3 tabel log.
   **Session count = jumlah hari aktif** (banyak event dalam 1 hari = 1).
5. Hitung usage per `iot_sim.id`: per bulan, total rentang, lifetime.
6. Tulis workbook; opsional kirim via Mailgun.

> **Filter dept/group tidak dilakukan di program.** Semua data ditulis ke
> workbook; penyaringan manual di Excel lewat kolom `group_sim` / `group` /
> `dept`.

> Tidak ada tabel `sys_group` di DB. Group device = `msg_center.t_group`
> (`t_device.group_id` → `t_group.id`), group SIM = `tms.iot_sim.group`.

## Isi workbook

1. **Sheet `SIM`** — semua SIM bid 1 (satu baris per SIM):

   ```
   msisdn | status | bid | group_sim | imei_sim | activated_date_sim |
   sn_device | producer | model | session_count | total_usage |
   <YYYY-MM…> | usage_source
   ```

   - `session_count` = jumlah hari aktif sepanjang rentang
   - `total_usage` = total traffic sepanjang rentang
   - `<YYYY-MM>` = usage per bulan (format satuan ala cimelnfc)
   - SIM tanpa device → kolom device `-`
   - Device aktif tanpa SIM → ditulis sebagai baris tambahan di bawah data SIM

2. **Sheet `YYYY-MM`** — aktivitas device per bulan:

   ```
   SN | MSISDN | Group SIM | Group | Dept | Producer | Model | Status |
   Date Added | Date Activated | Last Usage (SIM) | Lifetime Usage (MB) |
   Start Time | End Time | Session Count | Total Usage (MB) |
   Last Usage (MB) | Last Usage Date
   ```

   Hanya device yang punya aktivitas login di bulan tersebut.
   `B2` = formula `=COUNTA(A6:A<akhir>)` (Total Aktif).

## Pakai

```bash
cd finder_sim_terminal
./build.sh                                             # -> ./all_sim_sn_finder (platform lokal)

./all_sim_sn_finder                                    # semua SIM bid 1, 12 bulan terakhir
./all_sim_sn_finder -from 2025-12 -to 2026-11
./all_sim_sn_finder -out report_all_payfazz.xlsx
./all_sim_sn_finder -dry_run                           # statistik saja
./all_sim_sn_finder -email -email_to dhimas.surya@duwit.id
```

| Flag | Default | Keterangan |
|---|---|---|
| `-bid` | `1` | filter `tms.iot_sim.bid` (1 = NFC, 0 = semua) |
| `-from` | 11 bulan lalu | bulan awal `YYYY-MM` |
| `-to` | bulan berjalan | bulan akhir `YYYY-MM` |
| `-out` | `all_sim_sn_finder.xlsx` | file hasil (relatif ke folder kerja) |
| `-title` | otomatis | judul sheet bulanan (default: `NFC (bid 1)`) |
| `-dry_run` | `false` | statistik saja, tidak menulis file |
| `-email` | `false` | kirim file via Mailgun |
| `-email_to` | `REPORT_MAILS` | penerima, pisahkan koma |

## `.env`

```bash
cp .env.example .env
```

| Key | Keterangan |
|---|---|
| `MSC_DB_HOST/PORT/USER/PASS/NAME` | database `msg_center` (default port 3309) |
| `DB_HOST/PORT/USER/PASS/NAME` | database `tms` (default port 3306) |
| `MAILGUN_FROM/DOMAIN/API_KEY` | kredensial email (opsional) |
| `REPORT_MAILS` | penerima default, pisahkan koma |

`.env` dibaca dari folder executable lalu folder kerja; environment shell
selalu menang.

## Di server Linux (tanpa install Go)

Binary jadi sudah disertakan, sama seperti `cimelnfc`:

```bash
chmod +x all_sim_sn_finder-linux-*
./all_sim_sn_finder-linux-amd64        # server Intel/AMD 64-bit
./all_sim_sn_finder-linux-arm64        # server ARM (Graviton, Oracle A1)
# atau: cp all_sim_sn_finder-linux-amd64 all_sim_sn_finder && ./all_sim_sn_finder
```

Cek arsitektur server dengan `uname -m` (`x86_64` → amd64, `aarch64` → arm64).

## Build dari source

```bash
./build.sh                             # platform mesin saat ini
# cross-compile manual:
GOOS=linux GOARCH=amd64 CGO_ENABLED=0 go build -o all_sim_sn_finder-linux-amd64 .
GOOS=linux GOARCH=arm64 CGO_ENABLED=0 go build -o all_sim_sn_finder-linux-arm64 .
```
