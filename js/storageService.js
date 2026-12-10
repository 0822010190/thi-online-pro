// Lớp dữ liệu thống nhất:
// - Tự động dùng Supabase (Google Sign-In + Postgres + Storage) khi đã điền config.js
// - Tự động dùng Local Demo (localStorage) khi config.js để trống để test ngay trên máy!

const LOCAL_EXAMS_KEY = "thionline_local_exams_v1";
const LOCAL_STUDENTS_KEY = "thionline_local_students_v1";
const LOCAL_SUBMISSIONS_KEY = "thionline_local_submissions_v1";
const LOCAL_USER_KEY = "thionline_local_user_v1";
const LOCAL_TEACHERS_KEY = "thionline_local_teachers_v1";

export function isSuperAdminEmail(email) {
  const list = (window.APP_CONFIG?.ADMIN_EMAILS || []).map((e) => String(e).trim().toLowerCase());
  return list.includes(String(email || "").trim().toLowerCase());
}

export async function checkTeacherApproval(user) {
  if (!user || !user.email) return { allowed: false, status: "none", account: null, isSuperAdmin: false };
  const isAdmin = isSuperAdminEmail(user.email);
  if (isAdmin) {
    return { allowed: true, status: "approved", account: { email: user.email, status: "approved" }, isSuperAdmin: true };
  }
  if (window.APP_CONFIG?.REQUIRE_TEACHER_APPROVAL === false) {
    return { allowed: true, status: "approved", account: null, isSuperAdmin: false };
  }

  const emailLower = user.email.trim().toLowerCase();
  const sb = getClient();
  let acc = null;
  if (sb) {
    const { data } = await sb.from("teacher_accounts").select("*").ilike("email", emailLower).maybeSingle();
    acc = data || null;
  } else {
    const all = readJson(LOCAL_TEACHERS_KEY, []);
    acc = all.find((t) => String(t.email || "").toLowerCase() === emailLower) || null;
  }

  if (!acc) return { allowed: false, status: "unregistered", account: null, isSuperAdmin: false };
  if (acc.status === "blocked") return { allowed: false, status: "blocked", account: acc, isSuperAdmin: false };
  if (acc.status !== "approved") return { allowed: false, status: "pending", account: acc, isSuperAdmin: false };
  if (acc.expires_at && new Date(acc.expires_at) < new Date()) {
    return { allowed: false, status: "expired", account: acc, isSuperAdmin: false };
  }
  return { allowed: true, status: "approved", account: acc, isSuperAdmin: false };
}

export async function submitTeacherRegistration(user, { fullName, phone, school }) {
  const emailLower = user.email.trim().toLowerCase();
  const rec = {
    email: emailLower,
    full_name: String(fullName || user.name || "").trim(),
    phone: String(phone || "").trim(),
    school: String(school || "").trim(),
    status: "pending",
    updated_at: new Date().toISOString(),
  };
  const sb = getClient();
  if (sb) {
    const { data, error } = await sb.from("teacher_accounts").insert(rec).select().single();
    if (error) throw error;
    return data;
  }
  const all = readJson(LOCAL_TEACHERS_KEY, []);
  if (!all.some((t) => t.email.toLowerCase() === emailLower)) {
    all.unshift({ ...rec, created_at: new Date().toISOString(), expires_at: null, note: "" });
    writeJson(LOCAL_TEACHERS_KEY, all);
  }
  return rec;
}

export async function listAllTeacherAccounts() {
  const sb = getClient();
  if (sb) {
    const { data, error } = await sb.from("teacher_accounts").select("*").order("created_at", { ascending: false });
    if (error) throw error;
    return data || [];
  }
  return readJson(LOCAL_TEACHERS_KEY, []);
}

export async function upsertTeacherAccount(acc) {
  const emailLower = String(acc.email || "").trim().toLowerCase();
  if (!emailLower) throw new Error("Email không được để trống.");
  const rec = {
    email: emailLower,
    full_name: String(acc.full_name || "").trim(),
    phone: String(acc.phone || "").trim(),
    school: String(acc.school || "").trim(),
    status: acc.status || "approved",
    expires_at: acc.expires_at || null,
    note: String(acc.note || "").trim(),
    updated_at: new Date().toISOString(),
  };
  const sb = getClient();
  if (sb) {
    const { data, error } = await sb.from("teacher_accounts").upsert(rec, { onConflict: "email" }).select().single();
    if (error) throw error;
    return data;
  }
  const all = readJson(LOCAL_TEACHERS_KEY, []);
  const idx = all.findIndex((t) => t.email.toLowerCase() === emailLower);
  if (idx >= 0) all[idx] = { ...all[idx], ...rec };
  else all.unshift({ ...rec, created_at: new Date().toISOString() });
  writeJson(LOCAL_TEACHERS_KEY, all);
  return rec;
}

export async function deleteTeacherAccount(email) {
  const emailLower = String(email || "").trim().toLowerCase();
  const sb = getClient();
  if (sb) {
    const { error } = await sb.from("teacher_accounts").delete().ilike("email", emailLower);
    if (error) throw error;
    return;
  }
  const all = readJson(LOCAL_TEACHERS_KEY, []).filter((t) => t.email.toLowerCase() !== emailLower);
  writeJson(LOCAL_TEACHERS_KEY, all);
}

let _supabase = null;

export function isCloudConfigured() {
  const cfg = window.APP_CONFIG || {};
  return Boolean(cfg.SUPABASE_URL && cfg.SUPABASE_ANON_KEY && window.supabase);
}

function getClient() {
  if (!isCloudConfigured()) return null;
  if (!_supabase) {
    const cfg = window.APP_CONFIG;
    _supabase = window.supabase.createClient(cfg.SUPABASE_URL, cfg.SUPABASE_ANON_KEY);
  }
  return _supabase;
}

function makeSlug(title) {
  const base = (title || "de-thi")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/đ/gi, "d")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "")
    .slice(0, 28) || "de-thi";
  const rand = Math.random().toString(36).slice(2, 7);
  return `${base}-${rand}`;
}

function readJson(key, fallback) {
  try {
    const raw = localStorage.getItem(key);
    return raw ? JSON.parse(raw) : fallback;
  } catch {
    return fallback;
  }
}

function writeJson(key, val) {
  localStorage.setItem(key, JSON.stringify(val));
}

// ============================================================================
// AUTH (ĐĂNG NHẬP GMAIL)
// ============================================================================
export async function getCurrentUser() {
  const sb = getClient();
  if (sb) {
    const { data } = await sb.auth.getUser();
    if (!data?.user) return null;
    return {
      id: data.user.id,
      email: data.user.email || "",
      name: data.user.user_metadata?.full_name || data.user.email || "Giáo viên",
      avatar: data.user.user_metadata?.avatar_url || "",
      isDemo: false,
    };
  }
  return readJson(LOCAL_USER_KEY, null);
}

export async function signInWithGoogle() {
  const sb = getClient();
  if (sb) {
    const redirectTo = window.location.origin + window.location.pathname;
    const { error } = await sb.auth.signInWithOAuth({
      provider: "google",
      options: { redirectTo },
    });
    if (error) throw error;
    return null;
  }
  // Demo local mode (Super Admin mặc định)
  const demoUser = {
    id: "local-teacher-demo",
    email: "giaovien.demo@gmail.com",
    name: "Quản trị viên (Chế độ dùng thử trên máy)",
    avatar: "",
    isDemo: true,
  };
  writeJson(LOCAL_USER_KEY, demoUser);
  return demoUser;
}

export function signInLocalDemoAs(email, name) {
  if (isCloudConfigured()) return null;
  const cleanEmail = String(email || "").trim().toLowerCase();
  if (!cleanEmail) return null;
  const demoUser = {
    id: "local-gv-" + cleanEmail.replace(/[^a-z0-9]/g, "_"),
    email: cleanEmail,
    name: String(name || cleanEmail.split("@")[0]).trim(),
    avatar: "",
    isDemo: true,
  };
  writeJson(LOCAL_USER_KEY, demoUser);
  return demoUser;
}

export async function signOut() {
  const sb = getClient();
  if (sb) {
    await sb.auth.signOut();
  } else {
    localStorage.removeItem(LOCAL_USER_KEY);
  }
}

// ============================================================================
// EXAMS (XUẤT BẢN, QUẢN LÝ, LẤY ĐỀ THI)
// ============================================================================
export async function publishExam({ user, parsedExam, settings, existingExamId = null, existingSlug = null }) {
  const sb = getClient();
  const slug = existingSlug || makeSlug(settings.title || parsedExam.title);

  // Upload ảnh lên Supabase Storage (hoặc lưu DataURL trong Local mode)
  const imageUrls = { ...(parsedExam.imageUrls || {}) };
  if (parsedExam.images && parsedExam.images.length) {
    for (const img of parsedExam.images) {
      if (sb && img.blob) {
        const path = `${user.id}/${slug}/${img.filename}`;
        const { error: upErr } = await sb.storage
          .from("exam-images")
          .upload(path, img.blob, { contentType: img.mime || "image/png", upsert: true });
        if (upErr) throw new Error(`Lỗi tải ảnh ${img.filename}: ${upErr.message}`);
        const { data: pub } = sb.storage.from("exam-images").getPublicUrl(path);
        imageUrls[img.idCode] = pub.publicUrl;
      } else if (img.dataUrl) {
        imageUrls[img.idCode] = img.dataUrl;
      }
    }
  }

  const questionsPayload = {
    part1: parsedExam.part1,
    part2: parsedExam.part2,
    part3: parsedExam.part3,
  };

  if (sb) {
    const record = {
      slug,
      owner_id: user.id,
      owner_email: user.email,
      title: settings.title || parsedExam.title || "Đề thi mới",
      teacher_name: settings.teacherName || user.name || "",
      is_open: settings.isOpen !== false,
      settings,
      questions: questionsPayload,
      image_urls: imageUrls,
      updated_at: new Date().toISOString(),
    };
    if (existingExamId) {
      const { data, error } = await sb
        .from("exams")
        .update(record)
        .eq("id", existingExamId)
        .select()
        .single();
      if (error) throw error;
      return data;
    } else {
      const { data, error } = await sb.from("exams").insert(record).select().single();
      if (error) throw error;
      return data;
    }
  }

  // Local mode
  const exams = readJson(LOCAL_EXAMS_KEY, []);
  const now = new Date().toISOString();
  const rec = {
    id: existingExamId || `local-${Date.now()}`,
    slug,
    owner_id: user.id,
    owner_email: user.email,
    title: settings.title || parsedExam.title || "Đề thi mới",
    teacher_name: settings.teacherName || user.name || "",
    is_open: settings.isOpen !== false,
    settings,
    questions: questionsPayload,
    image_urls: imageUrls,
    created_at: now,
    updated_at: now,
  };
  const idx = exams.findIndex((e) => e.id === rec.id);
  if (idx >= 0) exams[idx] = { ...exams[idx], ...rec };
  else exams.unshift(rec);
  writeJson(LOCAL_EXAMS_KEY, exams);
  return rec;
}

export async function listMyExams(user) {
  const sb = getClient();
  if (sb) {
    const { data, error } = await sb
      .from("exams")
      .select("id, slug, owner_id, owner_email, title, teacher_name, is_open, settings, questions, image_urls, created_at, updated_at")
      .eq("owner_id", user.id)
      .order("created_at", { ascending: false });
    if (error) throw error;
    return data || [];
  }
  return readJson(LOCAL_EXAMS_KEY, []).filter((e) => !e.owner_id || e.owner_id === user.id);
}

export async function listAllExamsAdmin() {
  const sb = getClient();
  if (sb) {
    const { data, error } = await sb
      .from("exams")
      .select("id, slug, owner_id, owner_email, title, teacher_name, is_open, settings, questions, image_urls, created_at, updated_at")
      .order("created_at", { ascending: false });
    if (error) throw error;
    return data || [];
  }
  return readJson(LOCAL_EXAMS_KEY, []);
}

export async function getExamBySlug(slug) {
  const sb = getClient();
  if (sb) {
    const { data, error } = await sb.from("exams").select("*").eq("slug", slug).single();
    if (error) return null;
    return data;
  }
  const exams = readJson(LOCAL_EXAMS_KEY, []);
  return exams.find((e) => e.slug === slug) || null;
}

export async function toggleExamOpen(examId, isOpen) {
  const sb = getClient();
  if (sb) {
    const { error } = await sb.from("exams").update({ is_open: isOpen }).eq("id", examId);
    if (error) throw error;
    return;
  }
  const exams = readJson(LOCAL_EXAMS_KEY, []);
  const found = exams.find((e) => e.id === examId);
  if (found) { found.is_open = isOpen; writeJson(LOCAL_EXAMS_KEY, exams); }
}

export async function updateExamSettings(examId, patch) {
  const sb = getClient();
  if (sb) {
    const { data, error } = await sb
      .from("exams")
      .update({
        title: patch.title,
        teacher_name: patch.teacherName,
        settings: patch.settings,
        updated_at: new Date().toISOString(),
      })
      .eq("id", examId)
      .select()
      .single();
    if (error) throw error;
    return data;
  }
  const exams = readJson(LOCAL_EXAMS_KEY, []);
  const found = exams.find((e) => e.id === examId);
  if (found) {
    found.title = patch.title;
    found.teacher_name = patch.teacherName;
    found.settings = patch.settings;
    found.updated_at = new Date().toISOString();
    writeJson(LOCAL_EXAMS_KEY, exams);
  }
  return found;
}

export async function deleteExam(examId) {
  const sb = getClient();
  if (sb) {
    const { error } = await sb.from("exams").delete().eq("id", examId);
    if (error) throw error;
    return;
  }
  const exams = readJson(LOCAL_EXAMS_KEY, []).filter((e) => e.id !== examId);
  writeJson(LOCAL_EXAMS_KEY, exams);
  const subs = readJson(LOCAL_SUBMISSIONS_KEY, []).filter((s) => s.exam_id !== examId);
  writeJson(LOCAL_SUBMISSIONS_KEY, subs);
}

// ============================================================================
// STUDENTS ROSTER (DANH SÁCH HỌC SINH)
// ============================================================================
export async function listMyStudents(ownerId) {
  const sb = getClient();
  if (sb) {
    const { data, error } = await sb
      .from("students")
      .select("*")
      .eq("owner_id", ownerId)
      .order("stt", { ascending: true });
    if (error) throw error;
    return data || [];
  }
  return readJson(LOCAL_STUDENTS_KEY, []);
}

export async function replaceMyStudents(user, rows) {
  const sb = getClient();
  const cleanRows = rows
    .filter((r) => r.ho_ten && r.lop && r.ma_hs)
    .map((r, idx) => ({
      owner_id: user.id,
      stt: Number(r.stt) || idx + 1,
      ho_ten: String(r.ho_ten).trim(),
      lop: String(r.lop).trim(),
      ma_hs: String(r.ma_hs).trim(),
    }));

  if (sb) {
    const { error: delErr } = await sb.from("students").delete().eq("owner_id", user.id);
    if (delErr) throw delErr;
    if (cleanRows.length) {
      const { error: insErr } = await sb.from("students").insert(cleanRows);
      if (insErr) throw insErr;
    }
    return cleanRows;
  }
  writeJson(LOCAL_STUDENTS_KEY, cleanRows);
  return cleanRows;
}

// ============================================================================
// SUBMISSIONS (LÀM BÀI, CHẤM ĐIỂM, VI PHẠM, XEM BẢNG ĐIỂM, QUẢN LÝ LƯỢT THI)
// ============================================================================
export function makeStudentKey(hoTen, lop, maHS) {
  const norm = (s) => String(s || "").trim().toLowerCase().replace(/\s+/g, " ");
  return `${norm(hoTen)}|${norm(lop)}|${norm(maHS)}`;
}

export function getEffectiveAttempts(exam, actualCount, hoTen, lop, maHS) {
  const offsets = exam?.settings?.attemptOffsets || {};
  const key = makeStudentKey(hoTen, lop, maHS);
  const offset = Number(offsets[key]) || 0;
  return Math.max(0, Number(actualCount || 0) - offset);
}

export async function updateStudentAttemptUsed(exam, student, actualCount, desiredUsed) {
  const cleanUsed = Math.max(0, Math.floor(Number(desiredUsed) || 0));
  const newOffset = Number(actualCount || 0) - cleanUsed;
  const nextSettings = { ...(exam.settings || {}) };
  const nextOffsets = { ...(nextSettings.attemptOffsets || {}) };
  const key = makeStudentKey(student.ho_ten, student.lop, student.ma_hs);
  if (newOffset === 0) delete nextOffsets[key];
  else nextOffsets[key] = newOffset;
  nextSettings.attemptOffsets = nextOffsets;

  return await updateExamSettings(exam.id, {
    title: exam.title,
    teacherName: exam.teacher_name || "",
    settings: nextSettings,
  });
}

export async function countStudentAttempts(examId, hoTen, lop, maHS) {
  const norm = (s) => String(s || "").trim().toLowerCase().replace(/\s+/g, " ");
  const sb = getClient();
  let rows = [];
  if (sb) {
    const { data } = await sb
      .from("submissions")
      .select("ho_ten, lop, ma_hs")
      .eq("exam_id", examId);
    rows = data || [];
  } else {
    rows = readJson(LOCAL_SUBMISSIONS_KEY, []).filter((s) => s.exam_id === examId);
  }
  return rows.filter(
    (r) => norm(r.ho_ten) === norm(hoTen) && norm(r.lop) === norm(lop) && norm(r.ma_hs) === norm(maHS)
  ).length;
}

export async function startSubmission(exam, info, totalQuestions = 0) {
  const sb = getClient();
  const now = new Date().toISOString();
  const rec = {
    exam_id: exam.id,
    exam_slug: exam.slug,
    owner_id: exam.owner_id,
    ho_ten: info.hoTen,
    lop: info.lop,
    ma_hs: info.maHS,
    trang_thai: "ĐANG LÀM",
    answered_count: 0,
    total_questions: totalQuestions,
    last_ping_at: now,
    started_at: now,
  };
  if (sb) {
    const { data, error } = await sb.from("submissions").insert(rec).select("id").single();
    if (error) throw error;
    return data.id;
  }
  const all = readJson(LOCAL_SUBMISSIONS_KEY, []);
  const id = `sub-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
  all.unshift({ id, diem_p1: 0, diem_p2: 0, diem_p3: 0, tong_diem: 0, max_diem: 10, ...rec });
  writeJson(LOCAL_SUBMISSIONS_KEY, all);
  return id;
}

export async function heartbeatSubmission(submissionId, answeredCount, totalQuestions) {
  if (!submissionId) return;
  const sb = getClient();
  const patch = {
    answered_count: answeredCount,
    total_questions: totalQuestions,
    last_ping_at: new Date().toISOString(),
  };
  if (sb) {
    await sb.from("submissions").update(patch).eq("id", submissionId).eq("trang_thai", "ĐANG LÀM");
    return;
  }
  const all = readJson(LOCAL_SUBMISSIONS_KEY, []);
  const found = all.find((s) => s.id === submissionId && s.trang_thai === "ĐANG LÀM");
  if (found) {
    Object.assign(found, patch);
    writeJson(LOCAL_SUBMISSIONS_KEY, all);
  }
}

export async function finalizeSubmission(submissionId, exam, info, resultData) {
  const sb = getClient();
  const patch = {
    diem_p1: resultData.p1,
    diem_p2: resultData.p2,
    diem_p3: resultData.p3,
    tong_diem: resultData.total,
    max_diem: resultData.maxTotal,
    trang_thai: resultData.status || "Bình thường",
    thoi_gian_lam: resultData.timeDisplay || "",
    chi_tiet: resultData.detailText || "",
    submitted_at: new Date().toISOString(),
  };
  if (sb) {
    if (submissionId) {
      const { error } = await sb.from("submissions").update(patch).eq("id", submissionId);
      if (error) throw error;
    } else {
      const { error } = await sb.from("submissions").insert({
        exam_id: exam.id,
        exam_slug: exam.slug,
        owner_id: exam.owner_id,
        ho_ten: info.hoTen,
        lop: info.lop,
        ma_hs: info.maHS,
        ...patch,
      });
      if (error) throw error;
    }
    return;
  }
  const all = readJson(LOCAL_SUBMISSIONS_KEY, []);
  const idx = all.findIndex((s) => s.id === submissionId);
  if (idx >= 0) all[idx] = { ...all[idx], ...patch };
  else {
    all.unshift({
      id: `sub-${Date.now()}`,
      exam_id: exam.id,
      exam_slug: exam.slug,
      owner_id: exam.owner_id,
      ho_ten: info.hoTen,
      lop: info.lop,
      ma_hs: info.maHS,
      started_at: new Date().toISOString(),
      ...patch,
    });
  }
  writeJson(LOCAL_SUBMISSIONS_KEY, all);
}

export async function listSubmissionsByExam(examId) {
  const sb = getClient();
  if (sb) {
    const { data, error } = await sb
      .from("submissions")
      .select("*")
      .eq("exam_id", examId)
      .order("started_at", { ascending: false });
    if (error) throw error;
    return data || [];
  }
  return readJson(LOCAL_SUBMISSIONS_KEY, []).filter((s) => s.exam_id === examId);
}

export async function listRecentViolationsForTeacher(ownerId) {
  const sb = getClient();
  if (sb) {
    const { data, error } = await sb
      .from("submissions")
      .select("id, exam_id, exam_slug, ho_ten, lop, ma_hs, chi_tiet, submitted_at, started_at")
      .eq("owner_id", ownerId)
      .eq("trang_thai", "Vi phạm")
      .order("submitted_at", { ascending: false })
      .limit(30);
    if (error) return [];
    return data || [];
  }
  return readJson(LOCAL_SUBMISSIONS_KEY, [])
    .filter((s) => s.trang_thai === "Vi phạm")
    .slice(0, 30);
}

export async function sendViolationEmailViaEdge({ toEmail, examTitle, student, reason, timeDisplay }) {
  if (!toEmail) return;
  const sb = getClient();
  if (!sb) return;
  try {
    await sb.functions.invoke("send-violation-email", {
      body: {
        to: toEmail,
        examTitle,
        hoTen: student.hoTen,
        lop: student.lop,
        maHS: student.maHS,
        reason,
        timeDisplay,
      },
    });
  } catch {
    // Edge Function chưa triển khai -> bỏ qua êm, không ảnh hưởng học sinh
  }
}

export function buildExamPublicUrl(slug) {
  const base = window.location.origin + window.location.pathname.replace(/\/[^/]*$/, "/");
  return `${base}exam.html?id=${encodeURIComponent(slug)}`;
}
