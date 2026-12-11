// all_sim_sn_finder.go — laporan aktivitas device IoT per bulan ke .xlsx.
//
// Program mandiri (folder + module sendiri). SUMBER UTAMA adalah tms.iot_sim
// (default bid=1). Alurnya:
//
//	tms.iot_sim (bid=1)                       msg_center
//	┌──────────────────────┐   iccid/imei   ┌──────────────────────────────┐
//	│ id, msisdn, iccid,   │ ─────────────> │ t_device_detail (iccid,imei) │
//	│ imei, `group`, bid   │                │   └─ sn ── t_device          │
//	└──────────┬───────────┘                │              ├─ t_group     │
//	           │                            │              └─ sys_dept    │
//	           │ iot_id                     │                              │
//	           ▼                            │ t_log_online / _2 / _new      │
//	  tms.iot_data_usage                    │   (aktivitas per sn)          │
//	  (total_bytes per tanggal)             └──────────────────────────────┘
//
// Langkah:
//  1. ambil SIM dari tms.iot_sim sesuai -bid (default 1), opsional -sim_group
//     dan -sim_status;
//  2. lookup tiap SIM ke msg_center: cocokkan ICCID dulu (device menyimpan
//     akhiran 'F'), lalu IMEI (device 15 digit vs iot_sim 14 digit — dicoba
//     utuh dan 14 digit prefix);
//  3. dapat SN → nama group (t_group) dan dept (sys_dept);
//  4. hitung aktivitas login per (SN, bulan) dari 3 tabel log;
//  5. hitung usage per (iot_sim.id, bulan) dari iot_data_usage;
//  6. tulis satu sheet per bulan.
//
// Output: satu sheet per bulan (nama sheet = YYYY-MM), kolom:
//
//	SN | MSISDN | Group SIM | Group | Dept | Start Time | End Time |
//	<Session Count> | Total Usage (MB) | Last Usage (MB) | Last Usage Date
//
// Group SIM = tms.iot_sim.`group` (PAWOON, ALFA, ...)
// Group     = msg_center.t_group.group_name (Pawoon, Payfazz, ...)
// Dept      = msg_center.sys_dept.dept_name
//
// Konfigurasi lewat .env di folder executable / folder kerja:
// DB_HOST/DB_PORT/DB_USER/DB_PASS/DB_NAME (tms) dan
// MSC_DB_HOST/MSC_DB_PORT/MSC_DB_USER/MSC_DB_PASS/MSC_DB_NAME (msg_center).
//
// Jalankan:
//
//	./all_sim_sn_finder                                  # semua SIM bid 1, 12 bulan terakhir
//	./all_sim_sn_finder -from 2025-12 -to 2026-11
//	./all_sim_sn_finder -out report_all_payfazz.xlsx
//	./all_sim_sn_finder -dry_run                         # statistik saja
//	./all_sim_sn_finder -email                           # kirim .xlsx via Mailgun
//
// Filter dept/group TIDAK dilakukan di program — semua device ditulis ke
// workbook dan disaring manual di Excel lewat kolom Group SIM / Group / Dept.
package main

import (
	"bufio"
	"bytes"
	"database/sql"
	"flag"
	"fmt"
	"io"
	"log"
	"mime/multipart"
	"net/http"
	"os"
	"path/filepath"
	"sort"
	"strings"
	"time"

	_ "github.com/go-sql-driver/mysql"
	"github.com/xuri/excelize/v2"
)

const (
	dateLayout  = "2006-01-02"
	monthLayout = "2006-01"

	// msg_center / tms menyimpan datetime naive dalam konvensi UTC.
	// Saat tampil, tambahkan +07:00 supaya sama dengan file referensi.
	wibOffset = 7 * 60 * 60
)

var wibLoc = time.FixedZone("WIB", wibOffset)

// deviceInfo adalah satu baris t_device_detail + t_device + nama group/dept.
type deviceInfo struct {
	sn        string
	iccid     string // apa adanya (bisa berakhiran 'F')
	imei      string // 15 digit
	deptID    int
	groupID   int
	groupName string
	deptName  string
	producer  string
	model     string
}

// sim adalah satu baris tms.iot_sim yang dipakai sebagai sumber laporan.
type sim struct {
	id        int64
	msisdn    string
	iccid     string
	imei      string
	group     string
	status    string
	bid       int
	dateAdded time.Time
	activated time.Time
	lifetime  int64     // total_bytes sepanjang riwayat
	lastUse   time.Time // tanggal traffic terakhir (sepanjang riwayat)
}

// pair adalah SIM yang berhasil dipasangkan ke device.
type pair struct {
	sim     sim
	dev     deviceInfo
	byICCID bool
}

// stat adalah agregat login satu device pada satu bulan.
type stat struct {
	start time.Time
	end   time.Time
	count int
}

// usage adalah agregat traffic satu SIM pada satu bulan.
type usage struct {
	total    int64
	last     int64
	lastDate time.Time
}

// sheetRow adalah satu baris data siap tulis.
type sheetRow struct {
	dev deviceInfo
	sim sim
	st  stat
	usg usage
	has bool // punya usage di bulan itu
}

func main() {
	bid := flag.Int("bid", 1, "filter tms.iot_sim.bid (0 = semua)")
	from := flag.String("from", "", "bulan awal YYYY-MM (default: 11 bulan sebelum bulan berjalan)")
	to := flag.String("to", "", "bulan akhir YYYY-MM (default: bulan berjalan)")
	out := flag.String("out", "all_sim_sn_finder.xlsx", "file .xlsx hasil")
	title := flag.String("title", "", "judul laporan (default: nama bid, mis. \"NFC (bid 1)\")")
	dryRun := flag.Bool("dry_run", false, "hanya statistik, tidak menulis file")
	email := flag.Bool("email", false, "kirim .xlsx via Mailgun setelah file jadi")
	emailTo := flag.String("email_to", "", "penerima (pisahkan koma; default REPORT_MAILS di .env)")
	flag.Parse()

	// .env: folder executable dulu, lalu folder kerja. Env shell tetap menang.
	loadEnvFiles(executableDir(), ".")
	if err := checkEnv(); err != nil {
		log.Fatalf("%v", err)
	}

	months, fromMonth, toMonth, err := monthRange(*from, *to)
	if err != nil {
		log.Fatalf("%v", err)
	}

	msc, err := openDB("MSC_DB", "msg_reader", "msg0!28Vay", "msg_center")
	if err != nil {
		log.Fatalf("connect msg_center: %v", err)
	}
	defer msc.Close()

	tms, err := openDB("DB", "tms", "Mlc20260422$", "tms")
	if err != nil {
		log.Fatalf("connect tms: %v", err)
	}
	defer tms.Close()

	// 1. sumber utama: semua SIM dari tms.iot_sim (bid 1)
	sims, err := loadSIMs(tms, *bid)
	if err != nil {
		log.Fatalf("load iot_sim: %v", err)
	}
	if len(sims) == 0 {
		log.Fatalf("tidak ada SIM untuk bid=%d", *bid)
	}
	bidName := loadBidName(tms, *bid)
	log.Printf("SIM iot_sim: %d (bid=%d %s)", len(sims), *bid, bidName)

	// 2. usage per bulan + lifetime + tanggal pemakaian terakhir per SIM
	usg, err := loadUsage(tms, sims)
	if err != nil {
		log.Fatalf("load usage: %v", err)
	}

	// 3. referensi device dari msg_center, lalu pasangkan tiap SIM
	devices, err := loadDeviceRefs(msc)
	if err != nil {
		log.Fatalf("load device msg_center: %v", err)
	}
	idx := indexDevices(devices)
	log.Printf("device msg_center: %d", len(devices))

	pairs, m := matchSIMs(sims, devices, idx)
	log.Printf("SIM cocok device: %d (%d via iccid, %d via imei), tanpa device: %d, duplikat dibuang: %d",
		len(pairs), m.viaICCID, m.viaIMEI, m.unmatched, m.duplicate)

	if err := loadLastMonthUsage(tms, pairs, usg, fromMonth, toMonth); err != nil {
		log.Fatalf("load last usage: %v", err)
	}

	// 4. agregat login per (sn, bulan) dari 3 tabel log
	stats, err := loadStats(msc, fromMonth, toMonth)
	if err != nil {
		log.Fatalf("load stats: %v", err)
	}

	// 5. total session per SN sepanjang rentang (untuk sheet SIM)
	sessions := make(map[string]int)
	for _, m := range months {
		for sn, st := range stats[m] {
			sessions[sn] += st.count
		}
	}

	// 5b. device yang aktif di log tapi tidak punya SIM bid 1 tetap ditampilkan
	pairs, deviceOnly := addActiveDevices(pairs, devices, stats, months)
	log.Printf("device aktif tanpa SIM bid 1: %d", len(deviceOnly))

	// 6. susun sheet aktivitas bulanan (hanya device dengan aktivitas)
	sheets := buildSheets(months, pairs, stats, usg)
	totalActive := 0
	for _, m := range months {
		totalActive += len(sheets[m])
	}

	label := reportLabel(*title, *bid, bidName)
	log.Printf("laporan: %s, %s s/d %s (%d sheet + sheet SIM), aktif %d device-bulan",
		label, fromMonth, toMonth, len(months), totalActive)
	for _, m := range months {
		log.Printf("  %s: %d device aktif", m, len(sheets[m]))
	}

	if *dryRun {
		log.Printf("-dry_run: file %s tidak ditulis", *out)
		return
	}

	pairBySim := make(map[int64]pair, len(pairs))
	for _, p := range pairs {
		if p.sim.id > 0 {
			pairBySim[p.sim.id] = p
		}
	}
	if err := writeXLSX(*out, label, months, sheets, sims, usg, pairBySim, sessions, deviceOnly); err != nil {
		log.Fatalf("tulis %s: %v", *out, err)
	}
	st, err := os.Stat(*out)
	if err != nil {
		log.Fatalf("stat output: %v", err)
	}
	log.Printf("selesai -> %s (%.1f MB)", *out, float64(st.Size())/1024/1024)

	if *email {
		to := splitList(*emailTo)
		if len(to) == 0 {
			to = emailRecipients()
		}
		subject := fmt.Sprintf("[all-sim-sn-finder] Laporan %s - %s s/d %s", label, fromMonth, toMonth)
		body := fmt.Sprintf("Laporan aktivitas device %s\nPeriode: %s s/d %s\nSIM: %d, cocok device: %d, aktif: %d device-bulan\n\nAttachment: %s\n",
			label, fromMonth, toMonth, len(sims), len(pairs), totalActive, filepath.Base(*out))
		if err := sendEmail(*out, subject, body, to); err != nil {
			log.Printf("PERINGATAN: email tidak terkirim (file tetap tersimpan): %v", err)
		} else {
			log.Printf("email terkirim ke %s", strings.Join(to, ", "))
		}
	}
}

// ---------- database ----------

func openDB(prefix, defUser, defPass, defDB string) (*sql.DB, error) {
	dsn := fmt.Sprintf("%s:%s@tcp(%s:%s)/%s?parseTime=true&charset=utf8mb4&loc=UTC&tls=false",
		envOr(prefix+"_USER", defUser), envOr(prefix+"_PASS", defPass),
		envOr(prefix+"_HOST", "127.0.0.1"), envOr(prefix+"_PORT", defaultPort(prefix)),
		envOr(prefix+"_NAME", defDB))
	db, err := sql.Open("mysql", dsn)
	if err != nil {
		return nil, err
	}
	db.SetMaxOpenConns(4)
	db.SetMaxIdleConns(4)
	if err := db.Ping(); err != nil {
		db.Close()
		return nil, err
	}
	return db, nil
}

func defaultPort(prefix string) string {
	if prefix == "MSC_DB" {
		return "3309"
	}
	return "3306"
}

func checkEnv() error {
	var missing []string
	for _, k := range []string{"DB_USER", "DB_PASS", "MSC_DB_USER", "MSC_DB_PASS"} {
		if envOr(k, "") == "" {
			missing = append(missing, k)
		}
	}
	if len(missing) > 0 {
		return fmt.Errorf("env belum lengkap: %s (isi .env)", strings.Join(missing, ", "))
	}
	return nil
}

// loadSIMs mengambil SIM dari tms.iot_sim — sumber utama laporan.
func loadSIMs(db *sql.DB, bid int) ([]sim, error) {
	q := "SELECT id, COALESCE(msisdn, ''), COALESCE(TRIM(iccid), ''), COALESCE(TRIM(imei), ''), " +
		"COALESCE(`group`, ''), COALESCE(status, ''), bid, date_added, date_activated " +
		"FROM iot_sim WHERE 1 = 1"
	var args []any
	if bid > 0 {
		q += " AND bid = ?"
		args = append(args, bid)
	}
	q += " ORDER BY id"

	rows, err := db.Query(q, args...)
	if err != nil {
		return nil, err
	}
	defer rows.Close()

	var out []sim
	for rows.Next() {
		var s sim
		var added, act sql.NullTime
		if err := rows.Scan(&s.id, &s.msisdn, &s.iccid, &s.imei, &s.group, &s.status, &s.bid, &added, &act); err != nil {
			return nil, err
		}
		if added.Valid {
			s.dateAdded = added.Time
		}
		if act.Valid {
			s.activated = act.Time
		}
		out = append(out, s)
	}
	return out, rows.Err()
}

// loadBidName membaca nama bid dari tms.bid (1 = NFC, 2 = CUS, 3 = MCT).
func loadBidName(db *sql.DB, bid int) string {
	if bid <= 0 {
		return "semua bid"
	}
	var name sql.NullString
	if err := db.QueryRow("SELECT name FROM bid WHERE id = ?", bid).Scan(&name); err != nil {
		return ""
	}
	return strings.TrimSpace(name.String)
}

// loadDeviceRefs mengambil semua device dari msg_center (t_device_detail
// di-join ke t_device + t_group + sys_dept). Tabel detail yang dijadikan
// driving table karena hanya itu yang punya iccid/imei untuk lookup.
func loadDeviceRefs(db *sql.DB) ([]deviceInfo, error) {
	q := `
		SELECT COALESCE(d.sn, dd.sn),
		       COALESCE(dd.iccid, ''),
		       COALESCE(dd.imei, ''),
		       COALESCE(d.dept_id, 0),
		       COALESCE(d.group_id, 0),
		       COALESCE(CAST(g.group_name AS CHAR), ''),
		       COALESCE(sd.dept_name, ''),
		       COALESCE(d.producer, ''),
		       COALESCE(d.model, '')
		FROM t_device_detail dd
		LEFT JOIN t_device d ON d.sn = dd.sn
		LEFT JOIN t_group g ON g.id = d.group_id
		LEFT JOIN sys_dept sd ON sd.dept_id = d.dept_id
		ORDER BY dd.sn`

	rows, err := db.Query(q)
	if err != nil {
		return nil, err
	}
	defer rows.Close()

	var out []deviceInfo
	for rows.Next() {
		var d deviceInfo
		if err := rows.Scan(&d.sn, &d.iccid, &d.imei, &d.deptID, &d.groupID, &d.groupName, &d.deptName, &d.producer, &d.model); err != nil {
			return nil, err
		}
		out = append(out, d)
	}
	return out, rows.Err()
}

// deviceIndex memetakan ICCID / IMEI ke posisi di slice device.
type deviceIndex struct {
	byICCID  map[string]int
	byIMEI   map[string]int // IMEI utuh (14/15 digit)
	byIMEI14 map[string]int // 14 digit pertama
}

func indexDevices(devs []deviceInfo) deviceIndex {
	idx := deviceIndex{
		byICCID:  make(map[string]int, len(devs)),
		byIMEI:   make(map[string]int, len(devs)),
		byIMEI14: make(map[string]int, len(devs)),
	}
	for i, d := range devs {
		if d.sn == "" {
			continue
		}
		if k := normalizeICCID(d.iccid); k != "" {
			if _, ok := idx.byICCID[k]; !ok {
				idx.byICCID[k] = i
			}
		}
		im := strings.TrimSpace(d.imei)
		if im == "" {
			continue
		}
		if _, ok := idx.byIMEI[im]; !ok {
			idx.byIMEI[im] = i
		}
		p := imeiPrefix(im)
		if _, ok := idx.byIMEI14[p]; !ok {
			idx.byIMEI14[p] = i
		}
	}
	return idx
}

type matchStats struct {
	viaICCID  int
	viaIMEI   int
	unmatched int
	duplicate int
}

// matchSIMs memasangkan SIM ke device. Satu device hanya boleh muncul sekali:
// kalau ada beberapa SIM yang cocok, utamakan yang cocok lewat ICCID, lalu
// iot_sim.id terkecil (meniru perilaku laporan lama).
func matchSIMs(sims []sim, devs []deviceInfo, idx deviceIndex) ([]pair, matchStats) {
	var st matchStats
	best := make(map[string]pair, len(sims))

	for _, s := range sims {
		var di int
		var ok, byICCID bool
		if k := normalizeICCID(s.iccid); k != "" {
			if di, ok = idx.byICCID[k]; ok {
				byICCID = true
			}
		}
		if !ok {
			im := strings.TrimSpace(s.imei)
			if im != "" {
				if di, ok = idx.byIMEI[im]; !ok {
					di, ok = idx.byIMEI14[imeiPrefix(im)]
				}
			}
		}
		if !ok || devs[di].sn == "" {
			st.unmatched++
			continue
		}

		p := pair{sim: s, dev: devs[di], byICCID: byICCID}
		cur, exists := best[p.dev.sn]
		switch {
		case !exists:
			best[p.dev.sn] = p
		case p.byICCID && !cur.byICCID:
			best[p.dev.sn] = p
			st.duplicate++
		case p.byICCID == cur.byICCID && p.sim.id < cur.sim.id:
			best[p.dev.sn] = p
			st.duplicate++
		default:
			st.duplicate++
		}
	}

	out := make([]pair, 0, len(best))
	for _, p := range best {
		out = append(out, p)
		if p.byICCID {
			st.viaICCID++
		} else {
			st.viaIMEI++
		}
	}
	sort.Slice(out, func(i, j int) bool { return out[i].dev.sn < out[j].dev.sn })
	return out, st
}

// loadStats mengagregasi aktivitas seluruh rentang dalam SATU query per tabel
// gabungan, di-group per sn + bulan. Session count = jumlah HARI aktif
// (status='1'): berapa pun event nyala dalam satu hari tetap dihitung 1.
func loadStats(db *sql.DB, fromMonth, toMonth string) (map[string]map[string]stat, error) {
	from, to := monthBounds(fromMonth, toMonth)

	q := `
		SELECT sn, DATE_FORMAT(time, '%Y-%m') AS ym, MIN(time), MAX(time),
		       COUNT(DISTINCT CASE WHEN status = '1' THEN DATE(time) END) AS days
		FROM (
		    SELECT dept_id, sn, time, status FROM t_log_online
		    UNION ALL
		    SELECT dept_id, sn, time, status FROM t_log_online2
		    UNION ALL
		    SELECT dept_id, sn, time, status FROM t_log_online_new
		) c
		WHERE time >= ? AND time < ?
		GROUP BY sn, ym`
	args := []any{from, to}

	rows, err := db.Query(q, args...)
	if err != nil {
		return nil, err
	}
	defer rows.Close()

	out := make(map[string]map[string]stat)
	for rows.Next() {
		var sn, ym string
		var start, end sql.NullTime
		var cnt int
		if err := rows.Scan(&sn, &ym, &start, &end, &cnt); err != nil {
			return nil, err
		}
		if out[ym] == nil {
			out[ym] = make(map[string]stat)
		}
		s := stat{count: cnt}
		if start.Valid {
			s.start = start.Time
		}
		if end.Valid {
			s.end = end.Time
		}
		out[ym][sn] = s
	}
	return out, rows.Err()
}

func simIDSet(sims []sim) map[int64]struct{} {
	want := make(map[int64]struct{}, len(sims))
	for _, s := range sims {
		if s.id > 0 {
			want[s.id] = struct{}{}
		}
	}
	return want
}

// loadUsage mengambil pemakaian per (iot_id, bulan) dari SELURUH riwayat
// sekaligus, lalu mengisi lifetime + tanggal pemakaian terakhir tiap SIM.
// Satu query agregat + satu query MAX(date) — jauh lebih cepat daripada
// query IN (...) per chunk untuk puluhan ribu SIM.
func loadUsage(db *sql.DB, sims []sim) (map[int64]map[string]usage, error) {
	out := make(map[int64]map[string]usage)
	want := simIDSet(sims)
	if len(want) == 0 {
		return out, nil
	}
	idxByID := make(map[int64]int, len(sims))
	for i, s := range sims {
		idxByID[s.id] = i
	}

	var minDate sql.NullTime
	if err := db.QueryRow("SELECT MIN(date) FROM iot_data_usage").Scan(&minDate); err != nil {
		return nil, err
	}
	if !minDate.Valid {
		return out, nil
	}

	q := `SELECT iot_id, DATE_FORMAT(date, '%Y-%m'), CAST(SUM(total_bytes) AS UNSIGNED)
	      FROM iot_data_usage WHERE date >= ?
	      GROUP BY iot_id, DATE_FORMAT(date, '%Y-%m')`
	rows, err := db.Query(q, minDate.Time.Format(dateLayout))
	if err != nil {
		return nil, err
	}
	for rows.Next() {
		var id int64
		var ym string
		var total int64
		if err := rows.Scan(&id, &ym, &total); err != nil {
			rows.Close()
			return nil, err
		}
		if _, ok := want[id]; !ok {
			continue
		}
		if out[id] == nil {
			out[id] = make(map[string]usage)
		}
		u := out[id][ym]
		u.total = total
		out[id][ym] = u
		sims[idxByID[id]].lifetime += total
	}
	if err := rows.Err(); err != nil {
		rows.Close()
		return nil, err
	}
	rows.Close()

	// Tanggal pemakaian terakhir (index-only, cepat).
	rows, err = db.Query("SELECT iot_id, MAX(date) FROM iot_data_usage GROUP BY iot_id")
	if err != nil {
		return nil, err
	}
	defer rows.Close()
	for rows.Next() {
		var id int64
		var last sql.NullTime
		if err := rows.Scan(&id, &last); err != nil {
			return nil, err
		}
		if !last.Valid {
			continue
		}
		if i, ok := idxByID[id]; ok {
			sims[i].lastUse = last.Time
		}
	}
	return out, rows.Err()
}

// loadLastMonthUsage melengkapi usage bulanan dengan nilai di tanggal terakhir
// bulan itu (untuk kolom Last Usage di sheet aktivitas). Hanya SIM yang
// benar-benar punya device + aktivitas yang di-query.
func loadLastMonthUsage(db *sql.DB, pairs []pair, usg map[int64]map[string]usage, fromMonth, toMonth string) error {
	ids := make([]int64, 0, len(pairs))
	seen := make(map[int64]struct{}, len(pairs))
	for _, p := range pairs {
		if p.sim.id <= 0 {
			continue
		}
		if _, dup := seen[p.sim.id]; dup {
			continue
		}
		seen[p.sim.id] = struct{}{}
		ids = append(ids, p.sim.id)
	}
	if len(ids) == 0 {
		return nil
	}
	from, to := monthBounds(fromMonth, toMonth)
	args := make([]any, 0, len(ids)+4)
	for _, id := range ids {
		args = append(args, id)
	}
	args = append(args, from, to, from, to)

	q := `SELECT u.iot_id, DATE_FORMAT(u.date, '%Y-%m'), u.date, COALESCE(u.total_bytes, 0)
	      FROM iot_data_usage u JOIN (
	        SELECT iot_id, DATE_FORMAT(date, '%Y-%m') AS ym, MAX(date) AS md
	        FROM iot_data_usage
	        WHERE iot_id IN (` + placeholders(len(ids)) + `) AND date >= ? AND date < ?
	        GROUP BY iot_id, ym
	      ) m ON m.iot_id = u.iot_id AND m.md = u.date
	      WHERE u.date >= ? AND u.date < ?`
	rows, err := db.Query(q, args...)
	if err != nil {
		return err
	}
	defer rows.Close()

	for rows.Next() {
		var id int64
		var ym string
		var d time.Time
		var last int64
		if err := rows.Scan(&id, &ym, &d, &last); err != nil {
			return err
		}
		if usg[id] == nil {
			continue
		}
		u := usg[id][ym]
		u.last = last
		u.lastDate = d
		usg[id][ym] = u
	}
	return rows.Err()
}

// ---------- susun data ----------

// addActiveDevices menambahkan device yang punya aktivitas di log tetapi
// tidak punya SIM bid 1 (tidak ada di iot_sim / tidak cocok). SIM kosong
// (id=0) sehingga kolom SIM diisi "-" di render.
func addActiveDevices(pairs []pair, devices []deviceInfo, stats map[string]map[string]stat, months []string) ([]pair, []pair) {
	matched := make(map[string]struct{}, len(pairs))
	for _, p := range pairs {
		matched[p.dev.sn] = struct{}{}
	}
	active := make(map[string]struct{})
	for _, m := range months {
		for sn := range stats[m] {
			active[sn] = struct{}{}
		}
	}
	bySN := make(map[string]deviceInfo, len(devices))
	for _, d := range devices {
		if d.sn == "" {
			continue
		}
		if _, ok := bySN[d.sn]; !ok {
			bySN[d.sn] = d
		}
	}

	var extra []pair
	for sn := range active {
		if _, ok := matched[sn]; ok {
			continue
		}
		if d, ok := bySN[sn]; ok {
			extra = append(extra, pair{dev: d})
		}
	}
	sort.Slice(extra, func(i, j int) bool { return extra[i].dev.sn < extra[j].dev.sn })

	all := make([]pair, 0, len(pairs)+len(extra))
	all = append(all, pairs...)
	all = append(all, extra...)
	sort.Slice(all, func(i, j int) bool { return all[i].dev.sn < all[j].dev.sn })
	return all, extra
}

// lifetimeValue mengembalikan lifetime usage dalam MB, atau "-" kalau baris
// tidak punya SIM (device tanpa SIM).
func lifetimeValue(s sim) any {
	if s.id <= 0 {
		return "-"
	}
	return float64(s.lifetime) / (1024 * 1024)
}

func buildSheets(months []string, pairs []pair, stats map[string]map[string]stat, usg map[int64]map[string]usage) map[string][]sheetRow {
	out := make(map[string][]sheetRow, len(months))
	for _, m := range months {
		bySN := stats[m]
		rows := make([]sheetRow, 0, len(bySN))
		for _, p := range pairs {
			st, ok := bySN[p.dev.sn]
			if !ok {
				continue
			}
			r := sheetRow{dev: p.dev, sim: p.sim, st: st}
			if u, ok := usg[p.sim.id][m]; ok {
				r.usg = u
				r.has = true
			}
			rows = append(rows, r)
		}
		out[m] = rows
	}
	return out
}

func reportLabel(title string, bid int, bidName string) string {
	if title != "" {
		return title
	}
	if bid <= 0 {
		return "Semua Bid"
	}
	if bidName != "" {
		return fmt.Sprintf("%s (bid %d)", bidName, bid)
	}
	return fmt.Sprintf("bid %d", bid)
}

// ---------- render xlsx ----------

func writeXLSX(path, title string, months []string, sheets map[string][]sheetRow,
	sims []sim, usg map[int64]map[string]usage, pairBySim map[int64]pair, sessions map[string]int,
	deviceOnly []pair) error {
	f := excelize.NewFile()
	defer f.Close()

	titleStyle, err := f.NewStyle(&excelize.Style{Font: &excelize.Font{Bold: true, Size: 14}})
	if err != nil {
		return err
	}
	totalStyle, err := f.NewStyle(&excelize.Style{Font: &excelize.Font{Bold: true}})
	if err != nil {
		return err
	}
	headerStyle, err := f.NewStyle(&excelize.Style{
		Font: &excelize.Font{Bold: true},
		Fill: excelize.Fill{Type: "pattern", Color: []string{"#E7E6E6"}, Pattern: 1},
		Border: []excelize.Border{
			{Type: "top", Color: "#000000", Style: 1},
			{Type: "bottom", Color: "#000000", Style: 1},
			{Type: "left", Color: "#000000", Style: 1},
			{Type: "right", Color: "#000000", Style: 1},
		},
	})
	if err != nil {
		return err
	}
	dataStyle, err := f.NewStyle(&excelize.Style{Border: []excelize.Border{
		{Type: "top", Color: "#BFBFBF", Style: 1},
		{Type: "bottom", Color: "#BFBFBF", Style: 1},
		{Type: "left", Color: "#BFBFBF", Style: 1},
		{Type: "right", Color: "#BFBFBF", Style: 1},
	}})
	if err != nil {
		return err
	}

	// ---------- sheet SIM: SEMUA SIM bid 1 ----------
	const simSheet = "SIM"
	if err := f.SetSheetName(f.GetSheetName(0), simSheet); err != nil {
		return err
	}
	simHeaders := []string{"msisdn", "status", "bid", "group_sim", "imei_sim",
		"activated_date_sim", "sn_device", "producer", "model", "session_count", "total_usage"}
	simHeaders = append(simHeaders, months...)
	simHeaders = append(simHeaders, "usage_source")

	for i, h := range simHeaders {
		cell, _ := excelize.CoordinatesToCellName(i+1, 1)
		if err := f.SetCellValue(simSheet, cell, h); err != nil {
			return err
		}
		if err := f.SetCellStyle(simSheet, cell, cell, headerStyle); err != nil {
			return err
		}
	}

	sorted := append([]sim(nil), sims...)
	sort.Slice(sorted, func(i, j int) bool {
		if sorted[i].msisdn == sorted[j].msisdn {
			return sorted[i].id < sorted[j].id
		}
		return sorted[i].msisdn < sorted[j].msisdn
	})
	for i, s := range sorted {
		sn := "-"
		if p, ok := pairBySim[s.id]; ok {
			sn = dash(p.dev.sn)
		}
		var totalBytes int64
		for _, m := range months {
			totalBytes += usg[s.id][m].total
		}
		producer, model := "-", "-"
		if p, ok := pairBySim[s.id]; ok {
			producer = dash(p.dev.producer)
			model = dash(p.dev.model)
		}
		row := []any{
			s.msisdn, dash(s.status), s.bid, dash(s.group), dash(s.imei),
			dashDate(s.activated), sn, producer, model, sessions[sn], formatBytes(totalBytes),
		}
		for _, m := range months {
			row = append(row, formatBytes(usg[s.id][m].total))
		}
		row = append(row, "db")

		axis, _ := excelize.CoordinatesToCellName(1, i+2)
		if err := f.SetSheetRow(simSheet, axis, &row); err != nil {
			return err
		}
	}

	// Device aktif yang tidak punya SIM bid 1 — tetap ditulis di bawah data SIM.
	for i, p := range deviceOnly {
		row := []any{"-", "-", "-", "-", "-", "-", dash(p.dev.sn), dash(p.dev.producer), dash(p.dev.model), sessions[p.dev.sn], "-"}
		for range months {
			row = append(row, "-")
		}
		row = append(row, "-")
		axis, _ := excelize.CoordinatesToCellName(1, len(sorted)+2+i)
		if err := f.SetSheetRow(simSheet, axis, &row); err != nil {
			return err
		}
	}

	_ = f.SetColWidth(simSheet, "A", "A", 16)
	_ = f.SetColWidth(simSheet, "B", "B", 14)
	_ = f.SetColWidth(simSheet, "C", "C", 7)
	_ = f.SetColWidth(simSheet, "D", "D", 12)
	_ = f.SetColWidth(simSheet, "E", "E", 16)
	_ = f.SetColWidth(simSheet, "F", "F", 18)
	_ = f.SetColWidth(simSheet, "G", "G", 22)
	_ = f.SetColWidth(simSheet, "H", "H", 14)
	_ = f.SetColWidth(simSheet, "I", "I", 16)
	_ = f.SetColWidth(simSheet, "J", "K", 14)
	lastSimCol, _ := excelize.ColumnNumberToName(len(simHeaders))
	_ = f.SetColWidth(simSheet, "L", lastSimCol, 14)

	// ---------- sheet bulanan: aktivitas device ----------
	headers := []string{"SN", "MSISDN", "Group SIM", "Group", "Dept", "Producer", "Model",
		"Status", "Date Added", "Date Activated", "Last Usage (SIM)", "Lifetime Usage (MB)",
		"Start Time", "End Time", "Session Count", "Total Usage (MB)", "Last Usage (MB)", "Last Usage Date"}

	for _, m := range months {
		if _, err := f.NewSheet(m); err != nil {
			return err
		}

		_ = f.MergeCell(m, "A1", "R1")
		if err := f.SetCellValue(m, "A1", title); err != nil {
			return err
		}
		if err := f.SetCellStyle(m, "A1", "A1", titleStyle); err != nil {
			return err
		}
		if err := f.SetCellValue(m, "A2", "Total Aktif"); err != nil {
			return err
		}
		if err := f.SetCellStyle(m, "A2", "A2", totalStyle); err != nil {
			return err
		}

		rows := sheets[m]
		switch len(rows) {
		case 0:
			if err := f.SetCellInt(m, "B2", 0); err != nil {
				return err
			}
		case 1:
			if err := f.SetCellFormula(m, "B2", "COUNTA(A6:A6)"); err != nil {
				return err
			}
		default:
			if err := f.SetCellFormula(m, "B2", fmt.Sprintf("COUNTA(A6:A%d)", 5+len(rows))); err != nil {
				return err
			}
		}

		for i, h := range headers {
			cell, _ := excelize.CoordinatesToCellName(i+1, 5)
			if err := f.SetCellValue(m, cell, h); err != nil {
				return err
			}
			if err := f.SetCellStyle(m, cell, cell, headerStyle); err != nil {
				return err
			}
		}

		for i, r := range rows {
			row := 6 + i
			vals := []any{
				r.dev.sn, dash(r.sim.msisdn), dash(r.sim.group), dash(r.dev.groupName), dash(r.dev.deptName),
				dash(r.dev.producer), dash(r.dev.model),
				dash(r.sim.status), dashDate(r.sim.dateAdded), dashDate(r.sim.activated), dashDate(r.sim.lastUse),
				lifetimeValue(r.sim),
				formatWIB(r.st.start), formatWIB(r.st.end), r.st.count,
			}
			for c, v := range vals {
				cell, _ := excelize.CoordinatesToCellName(c+1, row)
				if fl, ok := v.(float64); ok {
					if err := f.SetCellFloat(m, cell, fl, 2, 64); err != nil {
						return err
					}
				} else if err := f.SetCellValue(m, cell, v); err != nil {
					return err
				}
				if err := f.SetCellStyle(m, cell, cell, dataStyle); err != nil {
					return err
				}
			}

			// kolom usage N..P
			if !r.has {
				for _, c := range []int{16, 17, 18} {
					cell, _ := excelize.CoordinatesToCellName(c, row)
					if err := f.SetCellValue(m, cell, "-"); err != nil {
						return err
					}
					if err := f.SetCellStyle(m, cell, cell, dataStyle); err != nil {
						return err
					}
				}
				continue
			}
			usageVals := map[int]any{
				16: float64(r.usg.total) / (1024 * 1024),
				17: float64(r.usg.last) / (1024 * 1024),
				18: r.usg.lastDate.Format(dateLayout),
			}
			for c, v := range usageVals {
				cell, _ := excelize.CoordinatesToCellName(c, row)
				if fl, ok := v.(float64); ok {
					if err := f.SetCellFloat(m, cell, fl, 2, 64); err != nil {
						return err
					}
				} else if err := f.SetCellValue(m, cell, v); err != nil {
					return err
				}
				if err := f.SetCellStyle(m, cell, cell, dataStyle); err != nil {
					return err
				}
			}
		}

		widths := map[string]float64{"A": 22, "B": 30, "C": 14, "D": 14, "E": 18,
			"F": 14, "G": 16, "H": 14, "I": 12, "J": 14, "K": 14, "L": 18,
			"M": 20, "N": 20, "O": 14, "P": 18, "Q": 18, "R": 18}
		for col, w := range widths {
			_ = f.SetColWidth(m, col, col, w)
		}
	}

	f.SetActiveSheet(0)
	if dir := filepath.Dir(path); dir != "" && dir != "." {
		if err := os.MkdirAll(dir, 0o755); err != nil {
			return err
		}
	}
	return f.SaveAs(path)
}

func dash(s string) string {
	if strings.TrimSpace(s) == "" {
		return "-"
	}
	return s
}

func dashDate(t time.Time) string {
	if t.IsZero() {
		return "-"
	}
	return t.Format(dateLayout)
}

// formatBytes menampilkan byte dengan satuan, sama seperti cimelnfc.
func formatBytes(b int64) string {
	const kb, mb, gb = 1024, 1024 * 1024, 1024 * 1024 * 1024
	switch {
	case b >= gb:
		return fmt.Sprintf("%.2f GB", float64(b)/float64(gb))
	case b >= mb:
		return fmt.Sprintf("%.2f MB", float64(b)/float64(mb))
	case b >= kb:
		return fmt.Sprintf("%.2f KB", float64(b)/float64(kb))
	default:
		return fmt.Sprintf("%d B", b)
	}
}

// ---------- helpers ----------

// monthRange mengembalikan daftar bulan YYYY-MM (inklusif) dan bulan awal/akhir.
func monthRange(from, to string) (months []string, fromMonth, toMonth string, err error) {
	now := time.Now()
	if to == "" {
		to = now.Format(monthLayout)
	}
	if from == "" {
		from = now.AddDate(0, -11, 0).Format(monthLayout)
	}
	f, err := time.Parse(monthLayout, from)
	if err != nil {
		return nil, "", "", fmt.Errorf("bulan -from %q: %w", from, err)
	}
	t, err := time.Parse(monthLayout, to)
	if err != nil {
		return nil, "", "", fmt.Errorf("bulan -to %q: %w", to, err)
	}
	if f.After(t) {
		return nil, "", "", fmt.Errorf("-from %s lebih besar dari -to %s", from, to)
	}
	for m := f; !m.After(t); m = m.AddDate(0, 1, 0) {
		months = append(months, m.Format(monthLayout))
	}
	return months, from, to, nil
}

// monthBounds menghasilkan [awal bulan pertama, awal bulan setelah bulan akhir).
func monthBounds(fromMonth, toMonth string) (string, string) {
	f, err := time.Parse(monthLayout, fromMonth)
	if err != nil {
		return fromMonth + "-01", toMonth + "-01"
	}
	t, err := time.Parse(monthLayout, toMonth)
	if err != nil {
		return f.Format(dateLayout), toMonth + "-01"
	}
	return f.Format(dateLayout), t.AddDate(0, 1, 0).Format(dateLayout)
}

func formatWIB(t time.Time) string {
	if t.IsZero() {
		return ""
	}
	return t.In(wibLoc).Format("2006-01-02 15:04:05")
}

// normalizeICCID membuang spasi dan akhiran 'F' yang ditambahkan platform
// device (t_device_detail) di belakang ICCID 19 digit.
func normalizeICCID(s string) string {
	s = strings.TrimSpace(s)
	s = strings.TrimSuffix(s, "F")
	s = strings.TrimSuffix(s, "f")
	return s
}

func imeiPrefix(imei string) string {
	if len(imei) > 14 {
		return imei[:14]
	}
	return imei
}

func placeholders(n int) string {
	return strings.TrimSuffix(strings.Repeat("?,", n), ",")
}

func splitList(s string) []string {
	var out []string
	for _, v := range strings.Split(s, ",") {
		if v = strings.TrimSpace(v); v != "" {
			out = append(out, v)
		}
	}
	return out
}

func envOr(key, def string) string {
	if v := os.Getenv(key); v != "" {
		return v
	}
	return def
}

func emailRecipients() []string {
	if r := splitList(envOr("REPORT_MAILS", "")); len(r) > 0 {
		return r
	}
	return nil
}

// ---------- email ----------

func sendEmail(xlsxPath, subject, textBody string, recipients []string) error {
	domain := envOr("MAILGUN_DOMAIN", "")
	apiKey := envOr("MAILGUN_API_KEY", "")
	from := envOr("MAILGUN_FROM", "")
	if domain == "" || apiKey == "" || from == "" {
		return fmt.Errorf("env belum lengkap: butuh MAILGUN_DOMAIN / MAILGUN_API_KEY / MAILGUN_FROM")
	}
	if len(recipients) == 0 {
		return fmt.Errorf("tidak ada penerima (isi REPORT_MAILS atau -email_to)")
	}

	var body bytes.Buffer
	w := multipart.NewWriter(&body)
	fields := map[string]string{
		"from": from, "to": strings.Join(recipients, ", "), "subject": subject, "text": textBody,
	}
	keys := make([]string, 0, len(fields))
	for k := range fields {
		keys = append(keys, k)
	}
	sort.Strings(keys)
	for _, k := range keys {
		if err := w.WriteField(k, fields[k]); err != nil {
			return err
		}
	}

	fw, err := w.CreateFormFile("attachment", filepath.Base(xlsxPath))
	if err != nil {
		return err
	}
	fh, err := os.Open(xlsxPath)
	if err != nil {
		return err
	}
	if _, err := io.Copy(fw, fh); err != nil {
		fh.Close()
		return err
	}
	fh.Close()
	if err := w.Close(); err != nil {
		return err
	}

	url := fmt.Sprintf("https://api.mailgun.net/v3/%s/messages", domain)
	req, err := http.NewRequest("POST", url, &body)
	if err != nil {
		return err
	}
	req.Header.Set("Content-Type", w.FormDataContentType())
	req.SetBasicAuth("api", apiKey)

	client := &http.Client{Timeout: 120 * time.Second}
	resp, err := client.Do(req)
	if err != nil {
		return fmt.Errorf("mailgun request: %w", err)
	}
	defer resp.Body.Close()
	if resp.StatusCode < 200 || resp.StatusCode >= 300 {
		respBody, _ := io.ReadAll(resp.Body)
		return fmt.Errorf("mailgun status %d: %s", resp.StatusCode, strings.TrimSpace(string(respBody)))
	}
	return nil
}

// ---------- .env ----------

func executableDir() string {
	exe, err := os.Executable()
	if err != nil {
		if wd, err := os.Getwd(); err == nil {
			return wd
		}
		return "."
	}
	if resolved, err := filepath.EvalSymlinks(exe); err == nil {
		exe = resolved
	}
	return filepath.Dir(exe)
}

func loadEnvFiles(dirs ...string) {
	seen := map[string]bool{}
	for _, dir := range dirs {
		if dir == "" {
			continue
		}
		path := filepath.Join(dir, ".env")
		if seen[path] {
			continue
		}
		seen[path] = true
		if _, err := os.Stat(path); err == nil {
			loadEnvFile(path)
			log.Printf("env: %s", path)
		}
	}
}

func loadEnvFile(path string) {
	f, err := os.Open(path)
	if err != nil {
		return
	}
	defer f.Close()

	scanner := bufio.NewScanner(f)
	for scanner.Scan() {
		line := strings.TrimSpace(scanner.Text())
		if line == "" || strings.HasPrefix(line, "#") {
			continue
		}
		eq := strings.IndexByte(line, '=')
		if eq < 0 {
			continue
		}
		key := strings.TrimSpace(line[:eq])
		val := strings.TrimSpace(line[eq+1:])
		if len(val) >= 2 {
			first, last := val[0], val[len(val)-1]
			if (first == '"' && last == '"') || (first == '\'' && last == '\'') {
				val = val[1 : len(val)-1]
			}
		}
		if key != "" && os.Getenv(key) == "" {
			_ = os.Setenv(key, val)
		}
	}
}
