// Import Danh sách HS từ Excel (.xlsx) & Xuất bảng điểm Excel chuẩn (2 tab: KetQua + DanhSach)

export async function parseStudentsExcel(file) {
  const XLSX = window.XLSX;
  if (!XLSX) throw new Error("Thư viện SheetJS chưa tải.");
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array" });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
  const out = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r || r.length < 3) continue;
    // Hỗ trợ 2 mẫu: (STT, HoTen, Lop, MaHS) hoặc (HoTen, Lop, MaHS)
    let stt, hoTen, lop, maHS;
    if (r.length >= 4 && (String(r[0]).trim() === "" || /^\d+$/.test(String(r[0]).trim()))) {
      stt = Number(r[0]) || out.length + 1;
      hoTen = String(r[1] || "").trim();
      lop = String(r[2] || "").trim();
      maHS = String(r[3] || "").trim();
    } else {
      stt = out.length + 1;
      hoTen = String(r[0] || "").trim();
      lop = String(r[1] || "").trim();
      maHS = String(r[2] || "").trim();
    }
    if (hoTen && lop && maHS) {
      out.push({ stt, ho_ten: hoTen, lop, ma_hs: maHS });
    }
  }
  return out;
}

export function exportSubmissionsToExcel(exam, submissions, students = [], filterClass = "") {
  const XLSX = window.XLSX;
  if (!XLSX) throw new Error("Thư viện SheetJS chưa tải.");
  const wb = XLSX.utils.book_new();
  const norm = (s) => String(s || "").trim().toLowerCase().replace(/\s+/g, " ");
  const clsNorm = norm(filterClass);

  const filteredSubs = clsNorm ? submissions.filter((s) => norm(s.lop) === clsNorm) : submissions;
  const filteredStudents = clsNorm ? students.filter((s) => norm(s.lop) === clsNorm) : students;

  // Tab 1: KetQua (giống hệt cấu trúc Google Sheet cũ + thêm Giờ bắt đầu)
  const kqRows = [
    ["ThoiGianBatDau", "ThoiGianNop", "HoTen", "Lop", "MaHS", "Diem_P1", "Diem_P2", "Diem_P3", "TongDiem", "TrangThai", "ThoiGianLam", "ChiTiet"],
    ...filteredSubs.map((s) => [
      s.started_at ? new Date(s.started_at).toLocaleString("vi-VN") : "",
      s.submitted_at ? new Date(s.submitted_at).toLocaleString("vi-VN") : "",
      s.ho_ten,
      s.lop,
      s.ma_hs,
      Number(s.diem_p1 || 0),
      Number(s.diem_p2 || 0),
      Number(s.diem_p3 || 0),
      Number(s.tong_diem || 0),
      s.trang_thai,
      s.thoi_gian_lam || "",
      s.chi_tiet || "",
    ]),
  ];
  const wsKQ = XLSX.utils.aoa_to_sheet(kqRows);
  XLSX.utils.book_append_sheet(wb, wsKQ, "KetQua");

  // Tab 2: DanhSach (tổng hợp điểm từng lần làm của mỗi học sinh)
  const grouped = new Map();
  for (const st of filteredStudents) {
    const key = `${norm(st.ho_ten)}|${norm(st.lop)}|${norm(st.ma_hs)}`;
    grouped.set(key, { stt: st.stt, ho_ten: st.ho_ten, lop: st.lop, ma_hs: st.ma_hs, attempts: [] });
  }
  const orderedSubs = [...filteredSubs].reverse().filter((s) => s.trang_thai === "Bình thường");
  for (const s of orderedSubs) {
    const key = `${norm(s.ho_ten)}|${norm(s.lop)}|${norm(s.ma_hs)}`;
    if (!grouped.has(key)) {
      grouped.set(key, { stt: grouped.size + 1, ho_ten: s.ho_ten, lop: s.lop, ma_hs: s.ma_hs, attempts: [] });
    }
    grouped.get(key).attempts.push(s);
  }
  const maxAttempts = Math.max(1, ...[...grouped.values()].map((g) => g.attempts.length));
  const dsHeader = ["STT", "Họ tên", "Lớp", "Mã HS"];
  for (let a = 1; a <= maxAttempts; a++) {
    dsHeader.push(`Điểm lần ${a}`, `Thời gian lần ${a}`, `P1 lần ${a}`, `P2 lần ${a}`, `P3 lần ${a}`);
  }
  const dsRows = [dsHeader];
  let idx = 1;
  for (const g of grouped.values()) {
    const r = [idx++, g.ho_ten, g.lop, g.ma_hs];
    for (let a = 0; a < maxAttempts; a++) {
      const att = g.attempts[a];
      if (att) r.push(Number(att.tong_diem || 0), att.thoi_gian_lam || "", Number(att.diem_p1 || 0), Number(att.diem_p2 || 0), Number(att.diem_p3 || 0));
      else r.push("", "", "", "", "");
    }
    dsRows.push(r);
  }
  const wsDS = XLSX.utils.aoa_to_sheet(dsRows);
  XLSX.utils.book_append_sheet(wb, wsDS, "DanhSach");

  const safeTitle = (exam.title || "KetQua").replace(/[\\/:*?"<>|]/g, "_");
  const clsSuffix = filterClass ? `_Lop_${filterClass.replace(/[\\/:*?"<>|]/g, "_")}` : "";
  XLSX.writeFile(wb, `BangDiem_${safeTitle}${clsSuffix}.xlsx`);
}

export function buildZaloSummaryReport(exam, submissions, students = [], filterClass = "") {
  const norm = (s) => String(s || "").trim().toLowerCase().replace(/\s+/g, " ");
  const clsNorm = norm(filterClass);
  const subs = clsNorm ? submissions.filter((s) => norm(s.lop) === clsNorm) : submissions;
  const roster = clsNorm ? students.filter((s) => norm(s.lop) === clsNorm) : students;

  const done = subs.filter((s) => s.trang_thai === "Bình thường");
  const doing = subs.filter((s) => s.trang_thai === "ĐANG LÀM");
  const viol = subs.filter((s) => s.trang_thai === "Vi phạm");

  const scores = done.map((s) => Number(s.tong_diem || 0));
  const avg = scores.length ? (scores.reduce((a, b) => a + b, 0) / scores.length).toFixed(2) : "0.00";
  const max = scores.length ? Math.max(...scores).toFixed(2) : "0.00";
  const min = scores.length ? Math.min(...scores).toFixed(2) : "0.00";
  const gioi = scores.filter((v) => v >= 8).length;
  const kha = scores.filter((v) => v >= 6.5 && v < 8).length;
  const tb = scores.filter((v) => v >= 5 && v < 6.5).length;
  const yeu = scores.filter((v) => v < 5).length;

  const participatedKeys = new Set(subs.map((s) => `${norm(s.ho_ten)}|${norm(s.lop)}|${norm(s.ma_hs)}`));
  const notStarted = roster.filter((r) => !participatedKeys.has(`${norm(r.ho_ten)}|${norm(r.lop)}|${norm(r.ma_hs)}`));

  const lines = [
    `📊 BÁO CÁO KẾT QUẢ THI: ${exam.title}${filterClass ? ` (Lớp ${filterClass})` : ""}`,
    `🕒 Thời điểm báo cáo: ${new Date().toLocaleString("vi-VN")}`,
    `────────────────────────`,
    `✅ Đã nộp bài: ${done.length} lượt`,
    `⏳ Đang làm bài: ${doing.length} lượt`,
    `🚫 Vi phạm quy chế: ${viol.length} lượt`,
  ];
  if (roster.length) lines.push(`⚪ Chưa vào thi: ${notStarted.length}/${roster.length} học sinh`);
  if (done.length) {
    lines.push(
      `────────────────────────`,
      `📈 Điểm TB: ${avg} | Cao nhất: ${max} | Thấp nhất: ${min}`,
      `🏅 Giỏi (≥8): ${gioi} | Khá (6.5–<8): ${kha} | TB (5–<6.5): ${tb} | Chưa đạt (<5): ${yeu}`
    );
  }
  if (viol.length) {
    lines.push(`────────────────────────`, `⚠ Danh sách vi phạm:`);
    viol.forEach((v) => lines.push(`  • ${v.ho_ten} (${v.lop} - ${v.ma_hs})`));
  }
  if (notStarted.length && notStarted.length <= 30) {
    lines.push(`────────────────────────`, `📋 Học sinh chưa vào thi (${notStarted.length}):`);
    notStarted.forEach((r) => lines.push(`  • ${r.ho_ten} (${r.lop} - ${r.ma_hs})`));
  }
  return lines.join("\n");
}
