"use strict";
const $ = id => document.getElementById(id);
let records = [],
	sessionList = [],
	current = null,
	loaded = false,
	requestId = 0;
const required = ["jenis_ujian", "ruang", "tgl_ujian", "kode_sesi", "nama_skema_ujian"];
const norm = v => String(v ?? "").trim();
const numberKey = v => {
	const s = norm(v);
	return /^\d+$/.test(s) ? String(Number(s)) : s;
};
const header = v =>
	norm(v)
		.toLowerCase()
		.replace(/^\ufeff/, "");
const compare = (a, b) => a.localeCompare(b, "id", { numeric: true });
function dateKey(v, date1904 = false) {
	if (typeof v === "number") {
		const d = XLSX.SSF.parse_date_code(v, { date1904 });
		return d ? `${d.y}-${String(d.m).padStart(2, "0")}-${String(d.d).padStart(2, "0")}` : "";
	}
	if (v instanceof Date && !isNaN(v))
		return `${v.getFullYear()}-${String(v.getMonth() + 1).padStart(2, "0")}-${String(v.getDate()).padStart(2, "0")}`;
	const s = norm(v);
	let m = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:$|[ T])/);
	if (m) return validDate(+m[1], +m[2], +m[3]);
	m = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})(?:$|[ T])/);
	return m ? validDate(+m[3], +m[2], +m[1]) : "";
}
function validDate(y, m, d) {
	const v = new Date(Date.UTC(y, m - 1, d));
	return v.getUTCFullYear() === y && v.getUTCMonth() === m - 1 && v.getUTCDate() === d
		? `${y}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`
		: "";
}
const labelDate = d =>
	d
		? new Intl.DateTimeFormat("id-ID", { dateStyle: "long", timeZone: "UTC" }).format(new Date(d + "T00:00:00Z"))
		: "Semua tanggal";
function parseBook(wb) {
	let found;
	for (const name of wb.SheetNames) {
		const rows = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: null, blankrows: false, raw: true });
		const i = rows.slice(0, 30).findIndex(r => required.every(k => r.map(header).includes(k)));
		if (i >= 0) {
			found = { name, rows, i };
			break;
		}
	}
	if (!found) throw Error("Header wajib tidak ditemukan: " + required.join(", "));
	const { name, rows, i } = found,
		heads = rows[i].map(header),
		idx = Object.fromEntries(required.map(k => [k, heads.indexOf(k)]));
	let skipped = 0;
	const data = [];
	for (const r of rows.slice(i + 1)) {
		if (required.every(k => !norm(r[idx[k]]))) continue;
		const type = numberKey(r[idx.jenis_ujian]),
			room = numberKey(r[idx.ruang]),
			session = numberKey(r[idx.kode_sesi]),
			scheme = norm(r[idx.nama_skema_ujian]).toUpperCase(),
			date = dateKey(r[idx.tgl_ujian], !!wb.Workbook?.WBProps?.date1904);
		if (!type || !room || !session || !date || !scheme) {
			skipped++;
			continue;
		}
		data.push({ type, room, session, date, scheme });
	}
	if (!data.length) throw Error("Tidak ditemukan baris data yang valid.");
	return { data, skipped, name };
}
function summarize(data, date, scheme, sessions) {
	const selected = data.filter(r => (!date || r.date === date) && (!scheme || r.scheme === scheme)),
		rooms = [...new Set(selected.map(r => r.room))].sort(compare),
		counts = new Map();
	let total = 0;
	for (const r of selected) {
		if (r.type !== "2") continue;
		const k = JSON.stringify([r.room, r.session]);
		counts.set(k, (counts.get(k) || 0) + 1);
		total++;
	}
	const rows = rooms.map(room => {
		const values = sessions.map(s => counts.get(JSON.stringify([room, s])) || 0);
		return { room, values, total: values.reduce((a, b) => a + b, 0) };
	});
	return {
		rows,
		total,
		source: selected.length,
		active: rows.filter(r => r.total > 0).length,
		columns: sessions.map((_, i) => rows.reduce((a, r) => a + r.values[i], 0))
	};
}
function cell(row, tag, value, cls) {
	const el = document.createElement(tag);
	el.textContent = value;
	if (cls) el.className = cls;
	row.append(el);
	return el;
}
function render() {
	if (!loaded) return;
	const date = $("date").value;
	const scheme = $("scheme").value;
	current = summarize(records, date, scheme, sessionList);
	$("source").textContent = current.source.toLocaleString("id-ID");
	$("total").textContent = current.total.toLocaleString("id-ID");
	$("rooms").textContent = current.active.toLocaleString("id-ID");
	$("subtitle").textContent = labelDate(date) + " · " + (scheme || "Semua skema") + " · Jenis ujian 2";
	const table = $("table");
	table.replaceChildren();
	const head = table.createTHead().insertRow();
	["Ruang", ...sessionList.map(s => "Sesi " + s), "Total"].forEach(v => cell(head, "th", v));
	const body = table.createTBody();
	if (!current.rows.length) {
		const tr = body.insertRow();
		cell(tr, "td", "Tidak ada ruang untuk filter yang dipilih.", "empty").colSpan = sessionList.length + 2;
	}
	for (const r of current.rows) {
		const tr = body.insertRow();
		cell(tr, "th", r.room);
		r.values.forEach(v => cell(tr, "td", v, v ? "hit" : "zero"));
		cell(tr, "td", r.total, "sum");
	}
	const foot = table.createTFoot().insertRow();
	cell(foot, "th", "Total");
	current.columns.forEach(v => cell(foot, "td", v));
	cell(foot, "td", current.total);
	$("export").disabled = false;
}
function status(msg, error = false) {
	$("message").textContent = msg;
	$("message").className = error ? "error" : "ok";
}
async function load(file) {
	if (!file) return;
	const id = ++requestId;
	try {
		if (typeof XLSX === "undefined")
			throw Error("Library Excel gagal dimuat. Periksa koneksi internet dan muat ulang halaman.");
		if (!/\.(xlsx|xls)$/i.test(file.name)) throw Error("Gunakan file .xlsx atau .xls.");
		status("Membaca file…");
		const bytes = await file.arrayBuffer();
		if (id !== requestId) return;
		const parsed = parseBook(XLSX.read(bytes, { type: "array" }));
		records = parsed.data;
		sessionList = [...new Set(["1", "2", "3", "4", "5", ...records.map(r => r.session)])].sort(compare);
		const dates = [...new Set(records.map(r => r.date))].sort();
		const schemes = [...new Set(records.map(r => r.scheme))].sort(compare);
		$("date").replaceChildren(new Option("Semua tanggal", ""), ...dates.map(d => new Option(labelDate(d), d)));
		$("scheme").replaceChildren(new Option("Semua skema", ""), ...schemes.map(s => new Option(s, s)));
		$("date").disabled = false;
		$("scheme").disabled = false;
		loaded = true;
		$("filename").textContent = file.name;
		render();
		status(
			`Berhasil membaca ${records.length.toLocaleString("id-ID")} baris dari ${parsed.name}.` +
				(parsed.skipped ? ` ${parsed.skipped} baris tidak lengkap dilewati.` : "")
		);
	} catch (e) {
		if (id === requestId) status(e.message + (loaded ? " Data dari file sebelumnya tetap ditampilkan." : ""), true);
	} finally {
		if (id === requestId) $("file").value = "";
	}
}
function exportBook() {
	if (!current || !loaded) return;
	try {
		const date = $("date").value;
		const scheme = $("scheme").value;
		const make = d => {
			const s = summarize(records, d, scheme, sessionList);
			const rows = [
				["Rekap jenis ujian 2"],
				["Tanggal", labelDate(d)],
				["Skema ujian", scheme || "Semua skema"],
				["Ruang", ...sessionList.map(NumberOrString), "Total"],
				...s.rows.map(r => [NumberOrString(r.room), ...r.values, r.total]),
				["Total", ...s.columns, s.total]
			];
			const ws = XLSX.utils.aoa_to_sheet(rows);
			ws["!cols"] = [{ wch: 16 }, ...sessionList.map(() => ({ wch: 12 })), { wch: 12 }];
			return ws;
		};
		const wb = XLSX.utils.book_new();
		XLSX.utils.book_append_sheet(wb, make(date), "Rekap");
		if (!date) {
			for (const d of [...new Set(records.filter(r => !scheme || r.scheme === scheme).map(r => r.date))].sort())
				XLSX.utils.book_append_sheet(wb, make(d), d);
		}
		XLSX.writeFile(wb, "Rekap_Jenis_Ujian_2_" + (scheme || "Semua_Skema") + "_" + (date || "Semua_Tanggal") + ".xlsx");
	} catch (e) {
		status("Gagal mengunduh Excel: " + e.message, true);
	}
}
function NumberOrString(s) {
	return /^\d+$/.test(s) ? Number(s) : s;
}
if (typeof document !== "undefined") {
	$("file").addEventListener("change", e => load(e.target.files[0]));
	$("date").addEventListener("change", render);
	$("scheme").addEventListener("change", render);
	$("export").addEventListener("click", exportBook);
	const drop = $("drop");
	for (const event of ["dragenter", "dragover"])
		drop.addEventListener(event, e => {
			e.preventDefault();
			drop.classList.add("drag");
		});
	drop.addEventListener("dragleave", () => drop.classList.remove("drag"));
	drop.addEventListener("drop", e => {
		e.preventDefault();
		drop.classList.remove("drag");
		load(e.dataTransfer.files[0]);
	});
}
if (typeof module !== "undefined") module.exports = { summarize, parseBook, dateKey };
