import { exportExamToDocx } from "./docxExporter.js";
import { buildZaloSummaryReport, exportSubmissionsToExcel, parseStudentsExcel } from "./excelHelper.js";
import { parseDocxFile } from "./parser/docxParser.js";
import {
  buildExamPublicUrl,
  checkTeacherApproval,
  deleteExam,
  deleteTeacherAccount,
  getCurrentUser,
  getEffectiveAttempts,
  getExamBySlug,
  isCloudConfigured,
  listAllExamsAdmin,
  listAllTeacherAccounts,
  listMyExams,
  listMyStudents,
  listRecentViolationsForTeacher,
  listSubmissionsByExam,
  makeStudentKey,
  publishExam,
  replaceMyStudents,
  signInLocalDemoAs,
  signInWithGoogle,
  signOut,
  submitTeacherRegistration,
  toggleExamOpen,
  updateExamSettings,
  updateStudentAttemptUsed,
  upsertTeacherAccount,
} from "./storageService.js";

let currentUser = null;
let isSuperAdmin = false;
let allTeachers = [];
let allAdminExams = [];
let currentAdminSubTab = "teachers";
let inspectingExam = null;
let inspectFilter = "all";
let parsedExam = null;
let editingExamMeta = null;
let currentFilter = "all";
let myStudents = [];
let currentScoresCtx = { exam: null, submissions: [] };
let activeEditAttemptsCtx = null;
let monitorIntervalId = null;
let activeEditCtx = null;
let activeEditSettingsExam = null;
let classSchedulesDraft = [];
let knownViolationIds = new Set();
let latestViolations = [];
let violationPollerId = null;

const $ = (id) => document.getElementById(id);

function escapeHtml(s) {
  return String(s || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function renderMathJax() {
  if (window.MathJax && window.MathJax.typesetPromise) {
    window.MathJax.typesetPromise().catch(() => {});
  }
}

async function boot() {
  const cloud = isCloudConfigured();
  if (!cloud) {
    $("modeBadge").classList.remove("hidden");
    $("modeBadge").innerHTML =
      "<b>Chế độ dùng thử trên máy (Local Demo):</b> Bạn chưa điền khóa Supabase trong <code>config.js</code>, nên hệ thống đang lưu tạm trên trình duyệt này để bạn trải nghiệm ngay lập tức (kể cả tab <b>👑 Quản lý GV</b>). Khi đưa lên mạng cho nhiều giáo viên đăng nhập Gmail, chỉ cần dán khóa Supabase miễn phí vào <code>config.js</code>.";
    $("loginBtnText").textContent = "Vào dùng thử với quyền Quản trị viên (Admin)";
    $("demoNewTeacherBtn").classList.remove("hidden");
  }

  wireEvents();

  currentUser = await getCurrentUser();
  if (currentUser) {
    await handleAuthenticatedUser(currentUser);
  } else {
    $("loginView").classList.remove("hidden");
  }
}

async function handleAuthenticatedUser(user) {
  currentUser = user;
  const approval = await checkTeacherApproval(user);
  isSuperAdmin = Boolean(approval.isSuperAdmin);
  if (!approval.allowed) {
    showPendingApprovalView(approval);
    return;
  }
  await showDashboard();
}

function showPendingApprovalView(approval) {
  $("loginView").classList.add("hidden");
  $("appView").classList.add("hidden");
  $("pendingApprovalView").classList.remove("hidden");

  $("pendingEmail").textContent = currentUser?.email || "";
  $("pendingContactInfo").textContent =
    window.APP_CONFIG?.CONTACT_INFO ||
    "Liên hệ Quản trị viên để được kích hoạt tài khoản.";

  const iconEl = $("pendingIcon");
  const titleEl = $("pendingTitle");
  const msgEl = $("pendingMessage");
  const formBox = $("registrationFormBox");

  if (approval.status === "unregistered") {
    iconEl.textContent = "📝";
    iconEl.className = "w-16 h-16 mx-auto rounded-2xl bg-indigo-100 text-indigo-600 flex items-center justify-center text-3xl shadow-sm";
    titleEl.textContent = "Đăng ký sử dụng ThiOnline Pro";
    msgEl.textContent = "Gmail của bạn chưa nằm trong danh sách giáo viên được cấp quyền. Hãy điền thông tin bên dưới để gửi yêu cầu kích hoạt tới Quản trị viên:";
    formBox.classList.remove("hidden");
    if (!$("regFullName").value && currentUser?.name) {
      $("regFullName").value = currentUser.name;
    }
  } else if (approval.status === "pending") {
    iconEl.textContent = "⏳";
    iconEl.className = "w-16 h-16 mx-auto rounded-2xl bg-amber-100 text-amber-600 flex items-center justify-center text-3xl shadow-sm";
    titleEl.textContent = "Đang chờ Quản trị viên duyệt";
    msgEl.textContent = "Yêu cầu đăng ký của bạn đã được ghi nhận! Sau khi Quản trị viên phê duyệt, hãy bấm nút \"Kiểm tra lại trạng thái\" bên dưới để vào sử dụng ngay.";
    formBox.classList.add("hidden");
  } else if (approval.status === "expired") {
    const expStr = approval.account?.expires_at
      ? new Date(approval.account.expires_at).toLocaleDateString("vi-VN")
      : "";
    iconEl.textContent = "📅";
    iconEl.className = "w-16 h-16 mx-auto rounded-2xl bg-orange-100 text-orange-600 flex items-center justify-center text-3xl shadow-sm";
    titleEl.textContent = "Tài khoản đã hết thời hạn sử dụng";
    msgEl.textContent = `Tài khoản của bạn đã hết hạn${expStr ? " vào ngày " + expStr : ""}. Vui lòng liên hệ Quản trị viên để gia hạn tiếp tục tạo đề thi.`;
    formBox.classList.add("hidden");
  } else {
    iconEl.textContent = "🔒";
    iconEl.className = "w-16 h-16 mx-auto rounded-2xl bg-rose-100 text-rose-600 flex items-center justify-center text-3xl shadow-sm";
    titleEl.textContent = "Tài khoản đã bị tạm khóa";
    msgEl.textContent = "Tài khoản giáo viên này hiện đang bị tạm khóa bởi Quản trị viên. Vui lòng liên hệ Quản trị viên để biết thêm chi tiết.";
    formBox.classList.add("hidden");
  }
}

async function showDashboard() {
  $("loginView").classList.add("hidden");
  $("pendingApprovalView").classList.add("hidden");
  $("appView").classList.remove("hidden");
  $("userName").textContent = currentUser.name + (isSuperAdmin ? " 👑" : "");
  $("userEmail").textContent = currentUser.email;
  $("cloudStatusText").textContent = currentUser.isDemo
    ? "● Chế độ Local Demo (trên máy)"
    : "● Cloud Supabase (Đăng nhập Gmail)";

  $("navAdminTeachersBtn").classList.toggle("hidden", !isSuperAdmin);

  if (!$("cfgTeacher").value) $("cfgTeacher").value = `GV: ${currentUser.name.toUpperCase()}`;
  if (!$("cfgViolationEmail").value && currentUser.email) $("cfgViolationEmail").value = currentUser.email;
  renderClassSchedulesDraft();

  const tasks = [refreshExamsList(), refreshStudentsList()];
  if (isSuperAdmin) {
    tasks.push(refreshTeachersList(), refreshAdminExamsList());
  }
  await Promise.all(tasks);
  startViolationWatcher();
}

function switchTab(tabName) {
  if (tabName === "teachers" && !isSuperAdmin) return;
  ["create", "exams", "students", "teachers"].forEach((t) => {
    $(`tab-${t}`).classList.toggle("hidden", t !== tabName);
  });
  document.querySelectorAll(".nav-tab").forEach((btn) => {
    const active = btn.dataset.tab === tabName;
    const hideAdmin = btn.id === "navAdminTeachersBtn" && !isSuperAdmin;
    const isAdminBtn = btn.id === "navAdminTeachersBtn";
    let base = active
      ? "nav-tab px-4 py-1.5 rounded-lg text-sm font-bold bg-white text-indigo-700 shadow-sm"
      : isAdminBtn
        ? "nav-tab px-4 py-1.5 rounded-lg text-sm font-bold text-amber-700 hover:text-amber-900"
        : "nav-tab px-4 py-1.5 rounded-lg text-sm font-bold text-slate-600 hover:text-slate-900";
    if (isAdminBtn) base += " flex items-center gap-1.5";
    if (hideAdmin) base += " hidden";
    btn.className = base;
  });
  if (tabName === "exams") refreshExamsList();
  if (tabName === "teachers" && isSuperAdmin) {
    refreshTeachersList();
    refreshAdminExamsList();
  }
}

function switchAdminSubTab(sub) {
  currentAdminSubTab = sub;
  ["teachers", "exams"].forEach((k) => {
    $(`adminSubPanel-${k}`).classList.toggle("hidden", k !== sub);
  });
  document.querySelectorAll(".admin-sub-btn").forEach((btn) => {
    const active = btn.dataset.adminsub === sub;
    const isExamsBtn = btn.dataset.adminsub === "exams";
    btn.className = active
      ? "admin-sub-btn px-4 py-2 rounded-xl text-sm font-extrabold bg-indigo-600 text-white shadow-sm" + (isExamsBtn ? " flex items-center gap-1.5" : "")
      : "admin-sub-btn px-4 py-2 rounded-xl text-sm font-extrabold bg-slate-100 text-slate-700 hover:bg-slate-200" + (isExamsBtn ? " flex items-center gap-1.5" : "");
  });
  if (sub === "teachers") refreshTeachersList();
  if (sub === "exams") refreshAdminExamsList();
}

function wireEvents() {
  $("googleLoginBtn").addEventListener("click", async () => {
    try {
      const u = await signInWithGoogle();
      if (u) {
        await handleAuthenticatedUser(u);
      }
    } catch (err) {
      alert("Lỗi đăng nhập Google: " + (err.message || err));
    }
  });

  $("demoNewTeacherBtn").addEventListener("click", async () => {
    const email = prompt("Nhập 1 địa chỉ Gmail giả lập để thử giao diện Giáo viên mới chưa được duyệt:", "gv.moi@gmail.com");
    if (!email || !email.trim()) return;
    const u = signInLocalDemoAs(email.trim(), "Giáo viên mới (Test)");
    if (u) await handleAuthenticatedUser(u);
  });

  $("submitRegBtn").addEventListener("click", async () => {
    const fullName = $("regFullName").value.trim();
    const phone = $("regPhone").value.trim();
    const school = $("regSchool").value.trim();
    if (!fullName) { alert("Vui lòng nhập Họ và tên giáo viên."); return; }
    if (!phone) { alert("Vui lòng nhập Số điện thoại / Zalo để Quản trị viên liên hệ duyệt."); return; }
    const btn = $("submitRegBtn");
    btn.disabled = true;
    btn.textContent = "⏳ Đang gửi yêu cầu...";
    try {
      await submitTeacherRegistration(currentUser, { fullName, phone, school });
      const approval = await checkTeacherApproval(currentUser);
      showPendingApprovalView(approval);
    } catch (err) {
      alert("Lỗi gửi đăng ký: " + (err.message || err));
    } finally {
      btn.disabled = false;
      btn.textContent = "📩 Gửi yêu cầu đăng ký cho Quản trị viên";
    }
  });

  $("recheckApprovalBtn").addEventListener("click", async () => {
    if (!currentUser) return;
    const btn = $("recheckApprovalBtn");
    btn.disabled = true;
    btn.textContent = "⏳ Đang kiểm tra...";
    try {
      const approval = await checkTeacherApproval(currentUser);
      if (approval.allowed) {
        isSuperAdmin = Boolean(approval.isSuperAdmin);
        await showDashboard();
      } else {
        showPendingApprovalView(approval);
        alert("Tài khoản vẫn chưa được kích hoạt. Vui lòng chờ Quản trị viên duyệt hoặc liên hệ trực tiếp.");
      }
    } finally {
      btn.disabled = false;
      btn.textContent = "🔄 Kiểm tra lại trạng thái";
    }
  });

  $("pendingLogoutBtn").addEventListener("click", async () => {
    await signOut();
    window.location.reload();
  });

  $("logoutBtn").addEventListener("click", async () => {
    await signOut();
    window.location.reload();
  });

  // Tab 4: Quản lý giáo viên & Kiểm tra đề các GV (Super Admin)
  document.querySelectorAll(".admin-sub-btn").forEach((btn) => {
    btn.addEventListener("click", () => switchAdminSubTab(btn.dataset.adminsub));
  });
  $("addTeacherExpiry").addEventListener("change", () => {
    $("addTeacherCustomDateWrap").classList.toggle("hidden", $("addTeacherExpiry").value !== "custom");
  });
  $("addTeacherBtn").addEventListener("click", handleAddTeacher);
  $("refreshTeachersBtn").addEventListener("click", refreshTeachersList);
  $("teacherStatusFilter").addEventListener("change", renderTeachersTable);
  $("teacherSearchInput").addEventListener("input", renderTeachersTable);

  $("refreshAdminExamsBtn").addEventListener("click", refreshAdminExamsList);
  $("adminExamOwnerFilter").addEventListener("change", renderAdminExamsTable);
  $("adminExamStatusFilter").addEventListener("change", renderAdminExamsTable);
  $("adminExamSearchInput").addEventListener("input", renderAdminExamsTable);

  $("closeInspectExamBtn").addEventListener("click", () => $("inspectExamModal").classList.add("hidden"));
  $("inspectExportDocxBtn").addEventListener("click", async () => {
    if (!inspectingExam) return;
    const btn = $("inspectExportDocxBtn");
    const orig = btn.textContent;
    btn.disabled = true;
    btn.textContent = "⏳ Đang tạo file Word...";
    try {
      const includeAnswers = $("inspectExportAnswersChk").checked;
      const mathMode = $("inspectExportMathMode").value;
      await exportExamToDocx(inspectingExam, {
        includeAnswers,
        includeSolutions: includeAnswers,
        mathMode,
      });
    } catch (err) {
      alert("Lỗi xuất file Word: " + (err.message || err));
    } finally {
      btn.disabled = false;
      btn.textContent = orig;
    }
  });
  $("inspectExamCopyLinkBtn").addEventListener("click", () => {
    if (!inspectingExam) return;
    navigator.clipboard.writeText(buildExamPublicUrl(inspectingExam.slug));
    $("inspectExamCopyLinkBtn").textContent = "✅ Đã copy!";
    setTimeout(() => ($("inspectExamCopyLinkBtn").textContent = "📋 Copy Link"), 1800);
  });
  document.querySelectorAll(".inspect-filter").forEach((btn) => {
    btn.addEventListener("click", () => {
      inspectFilter = btn.dataset.ifilter;
      document.querySelectorAll(".inspect-filter").forEach((b) => {
        const active = b.dataset.ifilter === inspectFilter;
        b.className = active
          ? "inspect-filter px-3 py-1 rounded-lg bg-indigo-600 text-white font-bold"
          : b.dataset.ifilter === "missing"
            ? "inspect-filter px-3 py-1 rounded-lg bg-amber-50 text-amber-800 border border-amber-200 font-bold"
            : "inspect-filter px-3 py-1 rounded-lg bg-slate-100 text-slate-700 font-bold";
      });
      renderInspectExamBody();
    });
  });

  document.querySelectorAll(".nav-tab").forEach((btn) => {
    btn.addEventListener("click", () => switchTab(btn.dataset.tab));
  });

  // Upload .docx (click & drag-drop)
  $("docxInput").addEventListener("change", (e) => {
    const file = e.target.files?.[0];
    if (file) handleDocxUpload(file);
    e.target.value = "";
  });

  const dz = $("dropZone");
  dz.addEventListener("dragover", (e) => { e.preventDefault(); dz.classList.add("border-indigo-500", "bg-indigo-50/60"); });
  dz.addEventListener("dragleave", () => dz.classList.remove("border-indigo-500", "bg-indigo-50/60"));
  dz.addEventListener("drop", (e) => {
    e.preventDefault();
    dz.classList.remove("border-indigo-500", "bg-indigo-50/60");
    const file = e.dataTransfer?.files?.[0];
    if (file && file.name.toLowerCase().endsWith(".docx")) handleDocxUpload(file);
    else alert("Vui lòng chọn file Word (.docx)");
  });

  // Preview filters
  document.querySelectorAll(".pfilter").forEach((btn) => {
    btn.addEventListener("click", () => {
      currentFilter = btn.dataset.pfilter;
      document.querySelectorAll(".pfilter").forEach((b) => {
        b.className = b.dataset.pfilter === currentFilter
          ? "pfilter px-3 py-1 rounded-lg bg-indigo-600 text-white font-bold"
          : "pfilter px-3 py-1 rounded-lg bg-white border border-slate-200 font-bold text-slate-600";
      });
      renderQuestionsPreview();
    });
  });

  $("publishExamBtn").addEventListener("click", handlePublishExam);
  $("refreshExamsBtn").addEventListener("click", refreshExamsList);

  $("addClassScheduleBtn").addEventListener("click", () => {
    classSchedulesDraft.push({ lop: "", startTime: "", endTime: "" });
    renderClassSchedulesDraft();
  });

  ["cfgScoreP1", "cfgScoreP2", "cfgScoreP3", "cfgScaleTo10"].forEach((id) => {
    $(id).addEventListener("input", updateScoreConfigPreview);
    $(id).addEventListener("change", updateScoreConfigPreview);
  });
  $("resetScoreDefaultBtn").addEventListener("click", () => {
    $("cfgScoreP1").value = "0.25";
    $("cfgScoreP2").value = "1";
    $("cfgScoreP3").value = "0.5";
    $("cfgScaleTo10").checked = false;
    updateScoreConfigPreview();
  });

  // Modals
  $("copyPublishedUrlBtn").addEventListener("click", () => {
    navigator.clipboard.writeText($("publishedUrlInput").value);
    $("copyPublishedUrlBtn").textContent = "✅ Đã copy!";
    setTimeout(() => ($("copyPublishedUrlBtn").textContent = "📋 Copy"), 2000);
  });
  $("closePublishedModalBtn").addEventListener("click", () => $("publishedModal").classList.add("hidden"));
  $("closeScoresModalBtn").addEventListener("click", closeScoresModal);
  $("refreshMonitorNowBtn").addEventListener("click", refreshMonitorData);
  $("autoRefreshMonitorChk").addEventListener("change", syncMonitorAutoRefresh);
  $("monitorClassFilter").addEventListener("change", renderMonitorTable);
  $("monitorStatusFilter").addEventListener("change", renderMonitorTable);
  $("copyZaloReportBtn").addEventListener("click", () => {
    if (!currentScoresCtx.exam) return;
    const cls = $("monitorClassFilter").value;
    const txt = buildZaloSummaryReport(currentScoresCtx.exam, currentScoresCtx.submissions, myStudents, cls);
    navigator.clipboard.writeText(txt);
    $("copyZaloReportBtn").textContent = "✅ Đã copy báo cáo!";
    setTimeout(() => ($("copyZaloReportBtn").textContent = "📋 Copy báo cáo Zalo"), 2000);
  });
  $("exportScoresExcelBtn").addEventListener("click", () => {
    if (currentScoresCtx.exam) {
      const cls = $("monitorClassFilter").value;
      exportSubmissionsToExcel(currentScoresCtx.exam, currentScoresCtx.submissions, myStudents, cls);
    }
  });
  $("closeDetailSubBtn").addEventListener("click", () => $("detailSubModal").classList.add("hidden"));

  $("closeEditAttemptsBtn").addEventListener("click", () => $("editAttemptsModal").classList.add("hidden"));
  $("cancelEditAttemptsBtn").addEventListener("click", () => $("editAttemptsModal").classList.add("hidden"));
  $("eaResetZeroBtn").addEventListener("click", () => {
    $("eaUsedInput").value = "0";
    updateEditAttemptsPreview();
  });
  $("eaMinusOneBtn").addEventListener("click", () => {
    const cur = Math.max(0, Number($("eaUsedInput").value) || 0);
    $("eaUsedInput").value = String(Math.max(0, cur - 1));
    updateEditAttemptsPreview();
  });
  $("eaUsedInput").addEventListener("input", updateEditAttemptsPreview);
  $("saveEditAttemptsBtn").addEventListener("click", saveEditedStudentAttempts);

  $("closeEditSettingsBtn").addEventListener("click", () => $("editSettingsModal").classList.add("hidden"));
  $("cancelEditSettingsBtn").addEventListener("click", () => $("editSettingsModal").classList.add("hidden"));
  $("saveEditSettingsBtn").addEventListener("click", saveEditedExamSettings);

  $("closeEditQBtn").addEventListener("click", () => $("editQModal").classList.add("hidden"));
  $("cancelEditQBtn").addEventListener("click", () => $("editQModal").classList.add("hidden"));
  $("saveEditQBtn").addEventListener("click", saveEditedQuestion);

  $("violationBellBtn").addEventListener("click", openViolationsModal);
  $("closeViolationsModalBtn").addEventListener("click", () => $("violationsModal").classList.add("hidden"));

  // Import students Excel
  $("studentsExcelInput").addEventListener("change", async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const rows = await parseStudentsExcel(file);
      if (!rows.length) {
        alert("Không đọc được dòng học sinh nào (cần 4 cột: STT, Họ tên, Lớp, Mã HS).");
        return;
      }
      await replaceMyStudents(currentUser, rows);
      await refreshStudentsList();
      alert(`Đã nhập thành công ${rows.length} học sinh!`);
    } catch (err) {
      alert("Lỗi đọc file Excel: " + (err.message || err));
    }
    e.target.value = "";
  });
}

async function handleDocxUpload(file) {
  try {
    $("parseSummaryBar").classList.remove("hidden");
    $("parseSummaryBar").textContent = "⏳ Đang đọc file Word, giải mã MathType / Equation & tách ảnh...";
    const res = await parseDocxFile(file, file.name);
    parsedExam = res;
    editingExamMeta = null;
    $("editingBanner").classList.add("hidden");
    $("cfgTitle").value = res.title.toUpperCase();
    $("publishExamBtn").disabled = false;
    renderParseSummary();
    updateScoreConfigPreview();
    $("previewContainer").classList.remove("hidden");
    renderQuestionsPreview();
  } catch (err) {
    alert("Lỗi phân tích file .docx: " + (err.message || err));
  }
}

function countMissingAnswers(ex) {
  let miss = 0;
  ex.part1.forEach((q) => { if (!q.answer) miss++; });
  ex.part2.forEach((q) => { if (!q.answers.a || !q.answers.b || !q.answers.c || !q.answers.d) miss++; });
  ex.part3.forEach((q) => { if (!q.answer) miss++; });
  return miss;
}

function renderParseSummary() {
  const ex = parsedExam;
  const total = ex.part1.length + ex.part2.length + ex.part3.length;
  const miss = countMissingAnswers(ex);
  $("parseSummaryBar").innerHTML = `
    <div>
      ✅ Đã đọc <b>${total} câu</b> (4PA: ${ex.part1.length} • Đúng/Sai: ${ex.part2.length} • TLN: ${ex.part3.length})
      | Công thức: ${ex.stats?.mathtypeCount || 0} MathType, ${ex.stats?.ommlCount || 0} Equation
      | Ảnh: ${ex.images?.length || 0}
    </div>
    <div class="${miss ? "text-red-600" : "text-emerald-700"} font-extrabold">
      ${miss ? `⚠ Thiếu đáp án: ${miss} câu` : "✔ Đủ đáp án 100%"}
    </div>
  `;
}

function getImgSrc(code) {
  if (!code || !parsedExam) return "";
  if (parsedExam.imageUrls && parsedExam.imageUrls[code]) return parsedExam.imageUrls[code];
  const found = (parsedExam.images || []).find((i) => i.idCode === code);
  return found ? found.dataUrl : "";
}

function renderQuestionsPreview() {
  if (!parsedExam) return;
  const list = $("questionsPreviewList");
  const cards = [];

  if (currentFilter === "all" || currentFilter === "1") {
    parsedExam.part1.forEach((q, idx) => {
      const imgSrc = getImgSrc(q.image);
      cards.push(`
        <div class="bg-white rounded-2xl border ${q.answer ? "border-slate-200" : "border-amber-300 bg-amber-50/30"} p-4 shadow-sm">
          <div class="flex items-center justify-between gap-2 mb-2">
            <div class="flex items-center gap-2">
              <span class="px-2.5 py-0.5 rounded-full bg-indigo-100 text-indigo-700 text-xs font-extrabold">${q.maCau}</span>
              <span class="px-2.5 py-0.5 rounded-full ${q.answer ? "bg-emerald-100 text-emerald-700" : "bg-amber-100 text-amber-800"} text-xs font-bold">
                Đáp án: ${q.answer || "Chưa có"}
              </span>
            </div>
            <button data-edit="1:${idx}" class="edit-q-btn px-3 py-1 rounded-lg border border-slate-200 text-xs font-bold hover:bg-indigo-50 hover:text-indigo-600">✏ Sửa</button>
          </div>
          <div class="text-sm leading-relaxed mb-2">${escapeHtml(q.noiDung).replace(/\n/g, "<br/>")}</div>
          ${imgSrc ? `<img src="${imgSrc}" class="max-h-48 mx-auto my-2 rounded-lg border border-slate-200" />` : ""}
          <div class="grid grid-cols-1 sm:grid-cols-2 gap-1.5 text-sm">
            ${["A", "B", "C", "D"].map((k) => `
              <div class="px-2.5 py-1.5 rounded-lg ${q.answer === k ? "bg-emerald-50 border border-emerald-300 font-semibold" : "bg-slate-50"}">
                <b>${k}.</b> ${escapeHtml(q.choices[k] || "")}
              </div>`).join("")}
          </div>
          ${q.solution ? `<div class="mt-2 p-2.5 rounded-lg bg-slate-50 border-l-4 border-indigo-400 text-xs"><b>Lời giải:</b> ${escapeHtml(q.solution).replace(/\n/g, "<br/>")}</div>` : ""}
        </div>
      `);
    });
  }

  if (currentFilter === "all" || currentFilter === "2") {
    parsedExam.part2.forEach((q, idx) => {
      const imgSrc = getImgSrc(q.image);
      const seq = `${q.answers.a || "?"}${q.answers.b || "?"}${q.answers.c || "?"}${q.answers.d || "?"}`;
      cards.push(`
        <div class="bg-white rounded-2xl border ${seq.includes("?") ? "border-amber-300 bg-amber-50/30" : "border-slate-200"} p-4 shadow-sm">
          <div class="flex items-center justify-between gap-2 mb-2">
            <div class="flex items-center gap-2">
              <span class="px-2.5 py-0.5 rounded-full bg-purple-100 text-purple-700 text-xs font-extrabold">${q.maCau}</span>
              <span class="px-2.5 py-0.5 rounded-full bg-slate-100 text-slate-700 text-xs font-bold">Đáp án: ${seq}</span>
            </div>
            <button data-edit="2:${idx}" class="edit-q-btn px-3 py-1 rounded-lg border border-slate-200 text-xs font-bold hover:bg-indigo-50 hover:text-indigo-600">✏ Sửa</button>
          </div>
          <div class="text-sm leading-relaxed mb-2">${escapeHtml(q.noiDungChung).replace(/\n/g, "<br/>")}</div>
          ${imgSrc ? `<img src="${imgSrc}" class="max-h-48 mx-auto my-2 rounded-lg border border-slate-200" />` : ""}
          <div class="space-y-1 text-sm">
            ${["a", "b", "c", "d"].map((k) => `
              <div class="flex justify-between items-start gap-2 px-2.5 py-1.5 rounded-lg bg-slate-50">
                <div><b>${k})</b> ${escapeHtml(q.y[k] || "")}</div>
                <span class="px-2 py-0.5 rounded text-xs font-bold ${q.answers[k] === "Đ" ? "bg-emerald-100 text-emerald-700" : q.answers[k] === "S" ? "bg-rose-100 text-rose-700" : "bg-amber-100 text-amber-800"}">${q.answers[k] || "?"}</span>
              </div>`).join("")}
          </div>
        </div>
      `);
    });
  }

  if (currentFilter === "all" || currentFilter === "3") {
    parsedExam.part3.forEach((q, idx) => {
      const imgSrc = getImgSrc(q.image);
      cards.push(`
        <div class="bg-white rounded-2xl border ${q.answer ? "border-slate-200" : "border-amber-300 bg-amber-50/30"} p-4 shadow-sm">
          <div class="flex items-center justify-between gap-2 mb-2">
            <div class="flex items-center gap-2">
              <span class="px-2.5 py-0.5 rounded-full bg-rose-100 text-rose-700 text-xs font-extrabold">${q.maCau}</span>
              <span class="px-2.5 py-0.5 rounded-full ${q.answer ? "bg-emerald-100 text-emerald-700" : "bg-amber-100 text-amber-800"} text-xs font-bold">
                Đáp số: ${escapeHtml(q.answer || "Chưa có")}
              </span>
            </div>
            <button data-edit="3:${idx}" class="edit-q-btn px-3 py-1 rounded-lg border border-slate-200 text-xs font-bold hover:bg-indigo-50 hover:text-indigo-600">✏ Sửa</button>
          </div>
          <div class="text-sm leading-relaxed">${escapeHtml(q.noiDung).replace(/\n/g, "<br/>")}</div>
          ${imgSrc ? `<img src="${imgSrc}" class="max-h-48 mx-auto my-2 rounded-lg border border-slate-200" />` : ""}
        </div>
      `);
    });
  }

  list.innerHTML = cards.join("");
  list.querySelectorAll(".edit-q-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      const [part, idx] = btn.dataset.edit.split(":").map(Number);
      openEditQuestionModal(part, idx);
    });
  });
  renderMathJax();
}

function openEditQuestionModal(part, idx) {
  activeEditCtx = { part, idx };
  const body = $("editQBody");
  if (part === 1) {
    const q = parsedExam.part1[idx];
    $("editQTitle").textContent = `Sửa câu ${q.maCau} (Trắc nghiệm 4PA)`;
    body.innerHTML = `
      <label class="block font-bold text-xs text-slate-500">Nội dung</label>
      <textarea id="eq_stem" rows="3" class="w-full p-2.5 border rounded-xl font-mono text-xs">${escapeHtml(q.noiDung)}</textarea>
      <div class="grid grid-cols-2 gap-2">
        ${["A", "B", "C", "D"].map((k) => `<div><label class="text-xs font-bold">Đáp án ${k}</label><input id="eq_${k}" value="${escapeHtml(q.choices[k] || "")}" class="w-full p-2 border rounded-lg font-mono text-xs"/></div>`).join("")}
      </div>
      <div>
        <label class="text-xs font-bold">Đáp án đúng</label>
        <select id="eq_ans" class="w-full p-2 border rounded-lg font-bold">
          ${["", "A", "B", "C", "D"].map((k) => `<option value="${k}" ${q.answer === k ? "selected" : ""}>${k || "-- Chọn --"}</option>`).join("")}
        </select>
      </div>
      <label class="block font-bold text-xs text-slate-500">Lời giải</label>
      <textarea id="eq_sol" rows="3" class="w-full p-2.5 border rounded-xl font-mono text-xs">${escapeHtml(q.solution || "")}</textarea>
    `;
  } else if (part === 2) {
    const q = parsedExam.part2[idx];
    $("editQTitle").textContent = `Sửa câu ${q.maCau} (Đúng / Sai)`;
    body.innerHTML = `
      <label class="block font-bold text-xs text-slate-500">Nội dung chung</label>
      <textarea id="eq_stem" rows="3" class="w-full p-2.5 border rounded-xl font-mono text-xs">${escapeHtml(q.noiDungChung)}</textarea>
      ${["a", "b", "c", "d"].map((k) => `
        <div class="flex gap-2 items-center">
          <span class="font-bold">${k})</span>
          <input id="eq_y_${k}" value="${escapeHtml(q.y[k] || "")}" class="flex-1 p-2 border rounded-lg font-mono text-xs"/>
          <select id="eq_a_${k}" class="p-2 border rounded-lg font-bold text-xs">
            <option value="" ${!q.answers[k] ? "selected" : ""}>?</option>
            <option value="Đ" ${q.answers[k] === "Đ" ? "selected" : ""}>Đ</option>
            <option value="S" ${q.answers[k] === "S" ? "selected" : ""}>S</option>
          </select>
        </div>`).join("")}
      <label class="block font-bold text-xs text-slate-500">Lời giải</label>
      <textarea id="eq_sol" rows="3" class="w-full p-2.5 border rounded-xl font-mono text-xs">${escapeHtml(q.solution || "")}</textarea>
    `;
  } else {
    const q = parsedExam.part3[idx];
    $("editQTitle").textContent = `Sửa câu ${q.maCau} (Trả lời ngắn)`;
    body.innerHTML = `
      <label class="block font-bold text-xs text-slate-500">Nội dung</label>
      <textarea id="eq_stem" rows="4" class="w-full p-2.5 border rounded-xl font-mono text-xs">${escapeHtml(q.noiDung)}</textarea>
      <div>
        <label class="text-xs font-bold">Đáp số đúng</label>
        <input id="eq_ans" value="${escapeHtml(q.answer || "")}" class="w-full p-2 border rounded-lg font-mono font-bold"/>
      </div>
      <label class="block font-bold text-xs text-slate-500">Lời giải</label>
      <textarea id="eq_sol" rows="3" class="w-full p-2.5 border rounded-xl font-mono text-xs">${escapeHtml(q.solution || "")}</textarea>
    `;
  }
  $("editQModal").classList.remove("hidden");
}

function saveEditedQuestion() {
  if (!activeEditCtx) return;
  const { part, idx } = activeEditCtx;
  if (part === 1) {
    const q = parsedExam.part1[idx];
    q.noiDung = $("eq_stem").value.trim();
    ["A", "B", "C", "D"].forEach((k) => (q.choices[k] = $(`eq_${k}`).value.trim()));
    q.answer = $("eq_ans").value;
    q.solution = $("eq_sol").value.trim();
  } else if (part === 2) {
    const q = parsedExam.part2[idx];
    q.noiDungChung = $("eq_stem").value.trim();
    ["a", "b", "c", "d"].forEach((k) => {
      q.y[k] = $(`eq_y_${k}`).value.trim();
      q.answers[k] = $(`eq_a_${k}`).value;
    });
    q.solution = $("eq_sol").value.trim();
  } else {
    const q = parsedExam.part3[idx];
    q.noiDung = $("eq_stem").value.trim();
    q.answer = $("eq_ans").value.trim();
    q.solution = $("eq_sol").value.trim();
  }
  $("editQModal").classList.add("hidden");
  renderParseSummary();
  renderQuestionsPreview();
}

function renderClassSchedulesDraft() {
  const box = $("classSchedulesList");
  if (!classSchedulesDraft.length) {
    box.innerHTML = `<div class="text-[11px] text-slate-400 italic">Chưa đặt lịch riêng (tất cả lớp dùng theo giờ chung ở trên).</div>`;
    return;
  }
  box.innerHTML = classSchedulesDraft.map((sc, i) => `
    <div class="grid grid-cols-12 gap-1.5 items-center bg-white p-2 rounded-lg border border-slate-200">
      <input data-csi="${i}" data-csf="lop" value="${escapeHtml(sc.lop)}" placeholder="Lớp (9A5)" class="cs-inp col-span-3 px-2 py-1 border rounded text-xs font-bold" />
      <input data-csi="${i}" data-csf="startTime" type="datetime-local" value="${escapeHtml(sc.startTime)}" class="cs-inp col-span-4 px-1.5 py-1 border rounded text-[11px]" />
      <input data-csi="${i}" data-csf="endTime" type="datetime-local" value="${escapeHtml(sc.endTime)}" class="cs-inp col-span-4 px-1.5 py-1 border rounded text-[11px]" />
      <button data-csdel="${i}" type="button" class="cs-del col-span-1 text-rose-500 font-bold hover:bg-rose-50 rounded py-1">✕</button>
    </div>
  `).join("");
  box.querySelectorAll(".cs-inp").forEach((el) => {
    el.addEventListener("input", () => {
      classSchedulesDraft[Number(el.dataset.csi)][el.dataset.csf] = el.value.trim();
    });
  });
  box.querySelectorAll(".cs-del").forEach((btn) => {
    btn.addEventListener("click", () => {
      classSchedulesDraft.splice(Number(btn.dataset.csdel), 1);
      renderClassSchedulesDraft();
    });
  });
}

function readScoringFromCreateForm() {
  const p1 = Number($("cfgScoreP1").value);
  const p2 = Number($("cfgScoreP2").value);
  const p3 = Number($("cfgScoreP3").value);
  return {
    p1PerQ: Number.isFinite(p1) && p1 >= 0 ? p1 : 0.25,
    p2PerQ: Number.isFinite(p2) && p2 >= 0 ? p2 : 1.0,
    p3PerQ: Number.isFinite(p3) && p3 >= 0 ? p3 : 0.5,
    scaleTo10: Boolean($("cfgScaleTo10").checked),
  };
}

function updateScoreConfigPreview() {
  const box = $("cfgScorePreview");
  if (!box) return;
  const sc = readScoringFromCreateForm();
  if (!parsedExam) {
    box.innerHTML = sc.scaleTo10
      ? `Chế độ <b>quy đổi thang 10</b> (tỷ trọng P1=${sc.p1PerQ} • P2=${sc.p2PerQ} • P3=${sc.p3PerQ}).`
      : `Đơn giá: P1 = <b>${sc.p1PerQ}đ</b> • P2 = <b>${sc.p2PerQ}đ</b> • P3 = <b>${sc.p3PerQ}đ</b>`;
    return;
  }
  const n1 = parsedExam.part1?.length || 0;
  const n2 = parsedExam.part2?.length || 0;
  const n3 = parsedExam.part3?.length || 0;
  const rawMax = Math.round((n1 * sc.p1PerQ + n2 * sc.p2PerQ + n3 * sc.p3PerQ) * 100) / 100;
  const breakdown = [
    n1 ? `${n1}×${sc.p1PerQ}` : "",
    n2 ? `${n2}×${sc.p2PerQ}` : "",
    n3 ? `${n3}×${sc.p3PerQ}` : "",
  ].filter(Boolean).join(" + ");

  if (sc.scaleTo10) {
    box.innerHTML = `<span class="text-emerald-700">✔ Điểm gốc <b>${rawMax.toFixed(2)}</b> (${breakdown}) → <b>Quy đổi tròn thang 10,00 điểm!</b></span>`;
  } else if (Math.abs(rawMax - 10) > 0.001) {
    box.innerHTML = `<span class="text-amber-700">Tổng điểm hiện tại: <b>${rawMax.toFixed(2)} điểm</b> (${breakdown}). Tick <b>"Quy đổi về thang 10"</b> hoặc đổi điểm/câu nếu muốn chấm thang 10.</span>`;
  } else {
    box.innerHTML = `<span class="text-emerald-700">✔ Tổng điểm chuẩn: <b>10,00 điểm</b> (${breakdown}).</span>`;
  }
}

async function handlePublishExam() {
  if (!parsedExam) return;
  const btn = $("publishExamBtn");
  btn.disabled = true;
  btn.textContent = "⏳ Đang tải ảnh & xuất bản đề...";

  try {
    const adminParts = ($("cfgAdmin").value || "100|200|GV").split("|").map((s) => s.trim());
    const validClassSchedules = classSchedulesDraft.filter((sc) => sc.lop && (sc.startTime || sc.endTime));
    const settings = {
      title: $("cfgTitle").value.trim() || parsedExam.title,
      teacherName: $("cfgTeacher").value.trim(),
      timeLimitMin: Math.max(1, Number($("cfgTimeLimit").value) || 90),
      maxAttempts: Math.max(0, Number($("cfgMaxAttempts").value) || 0),
      scoring: readScoringFromCreateForm(),
      startTime: $("cfgStartTime").value || "",
      endTime: $("cfgEndTime").value || "",
      classSchedules: validClassSchedules,
      violationEmail: $("cfgViolationEmail").value.trim(),
      notifyWebhookUrl: $("cfgWebhook").value.trim(),
      showSolutionThreshold: Math.max(0, Math.min(100, Number($("cfgSolThreshold").value) || 85)),
      shuffle: $("cfgShuffle").checked,
      antiCheat: $("cfgAntiCheat").checked,
      requireStudentList: $("cfgRequireRoster").checked,
      adminHoTen: adminParts[0] || "100",
      adminLop: adminParts[1] || "200",
      adminMaHS: adminParts[2] || "GV",
      isOpen: true,
    };

    const saved = await publishExam({
      user: currentUser,
      parsedExam,
      settings,
      existingExamId: editingExamMeta?.id || null,
      existingSlug: editingExamMeta?.slug || null,
    });

    const examUrl = buildExamPublicUrl(saved.slug);
    $("publishedUrlInput").value = examUrl;
    $("openPublishedUrlBtn").href = examUrl;
    $("publishedQrImg").src = `https://api.qrserver.com/v1/create-qr-code/?size=200x200&data=${encodeURIComponent(examUrl)}`;
    $("publishedModal").classList.remove("hidden");
    navigator.clipboard?.writeText(examUrl).catch(() => {});
    await refreshExamsList();
    if (isSuperAdmin) await refreshAdminExamsList();
  } catch (err) {
    alert("Lỗi xuất bản đề: " + (err.message || err));
  } finally {
    btn.disabled = false;
    btn.textContent = "🚀 XUẤT BẢN & LẤY LINK THI";
  }
}

async function refreshExamsList() {
  const listEl = $("examsList");
  try {
    const exams = await listMyExams(currentUser);
    if (!exams.length) {
      listEl.innerHTML = `<div class="col-span-2 bg-white rounded-2xl border border-dashed border-slate-300 p-12 text-center text-slate-400">Chưa có đề thi nào. Hãy qua tab "✨ Tạo đề mới" tải 1 file Word (.docx)!</div>`;
      return;
    }
    listEl.innerHTML = exams.map((ex) => {
      const q = ex.questions || { part1: [], part2: [], part3: [] };
      const total = (q.part1?.length || 0) + (q.part2?.length || 0) + (q.part3?.length || 0);
      const url = buildExamPublicUrl(ex.slug);
      const st = ex.settings || {};
      const timeRange = (st.startTime || st.endTime)
        ? `🕒 ${st.startTime ? new Date(st.startTime).toLocaleString("vi-VN") : "Mở ngay"} → ${st.endTime ? new Date(st.endTime).toLocaleString("vi-VN") : "Không giới hạn"}`
        : "🕒 Mở tự do (chưa đặt khung giờ)";
      return `
        <div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm flex flex-col justify-between gap-4">
          <div>
            <div class="flex items-start justify-between gap-2">
              <h3 class="font-extrabold text-slate-900 text-base">${escapeHtml(ex.title)}</h3>
              <span class="px-2.5 py-0.5 rounded-full text-xs font-bold ${ex.is_open ? "bg-emerald-100 text-emerald-700" : "bg-rose-100 text-rose-700"}">
                ${ex.is_open ? "Đang mở" : "Đã khóa"}
              </span>
            </div>
            <div class="text-xs text-slate-500 mt-1">
              ${total} câu (4PA: ${q.part1?.length || 0}, Đ/S: ${q.part2?.length || 0}, TLN: ${q.part3?.length || 0}) • ${st.timeLimitMin || 90} phút • Tối đa ${st.maxAttempts || "∞"} lần
            </div>
            <div class="text-[11px] text-indigo-700 font-semibold mt-1">${timeRange}</div>
            <div class="mt-2 px-3 py-1.5 rounded-lg bg-slate-50 border border-slate-100 font-mono text-[11px] text-slate-600 truncate">${escapeHtml(url)}</div>
          </div>
          <div class="flex flex-wrap gap-2">
            <button data-act="copy" data-url="${escapeHtml(url)}" class="ex-act px-3 py-1.5 rounded-lg bg-emerald-600 text-white text-xs font-bold hover:bg-emerald-700">📋 Copy Link</button>
            <a href="${escapeHtml(url)}" target="_blank" class="px-3 py-1.5 rounded-lg bg-indigo-600 text-white text-xs font-bold hover:bg-indigo-700">🌐 Mở thi</a>
            <button data-act="scores" data-id="${ex.id}" class="ex-act px-3 py-1.5 rounded-lg bg-sky-600 text-white text-xs font-bold hover:bg-sky-700">📡 Giám sát &amp; Điểm</button>
            <button data-act="docx" data-id="${ex.id}" class="ex-act px-3 py-1.5 rounded-lg bg-blue-600 text-white text-xs font-bold hover:bg-blue-700">📄 Tải Word</button>
            <button data-act="editCfg" data-id="${ex.id}" class="ex-act px-3 py-1.5 rounded-lg border border-indigo-200 text-indigo-700 text-xs font-bold hover:bg-indigo-50">⚙ Sửa giờ/lịch</button>
            <button data-act="toggle" data-id="${ex.id}" data-open="${ex.is_open}" class="ex-act px-3 py-1.5 rounded-lg border border-slate-200 text-xs font-bold hover:bg-slate-50">${ex.is_open ? "🔒 Khóa" : "🔓 Mở"}</button>
            <button data-act="delete" data-id="${ex.id}" class="ex-act px-3 py-1.5 rounded-lg border border-rose-200 text-rose-600 text-xs font-bold hover:bg-rose-50">🗑 Xóa</button>
          </div>
        </div>
      `;
    }).join("");

    listEl.querySelectorAll(".ex-act").forEach((btn) => {
      btn.addEventListener("click", async () => {
        const act = btn.dataset.act;
        if (act === "copy") {
          navigator.clipboard.writeText(btn.dataset.url);
          btn.textContent = "✅ Đã copy";
          setTimeout(() => (btn.textContent = "📋 Copy Link"), 1500);
        } else if (act === "scores") {
          const exam = exams.find((e) => e.id === btn.dataset.id);
          await openScoresModal(exam);
        } else if (act === "docx") {
          const exam = exams.find((e) => e.id === btn.dataset.id);
          if (exam) {
            const orig = btn.textContent;
            btn.disabled = true;
            btn.textContent = "⏳ Đang xuất...";
            try {
              await exportExamToDocx(exam, { includeAnswers: true, includeSolutions: true, mathMode: "omml" });
            } catch (err) {
              alert("Lỗi xuất Word: " + (err.message || err));
            } finally {
              btn.disabled = false;
              btn.textContent = orig;
            }
          }
        } else if (act === "editCfg") {
          const exam = exams.find((e) => e.id === btn.dataset.id);
          openEditExamSettingsModal(exam);
        } else if (act === "toggle") {
          await toggleExamOpen(btn.dataset.id, btn.dataset.open !== "true");
          await refreshExamsList();
        } else if (act === "delete") {
          if (confirm("Xóa vĩnh viễn đề thi này và toàn bộ bài nộp của đề?")) {
            await deleteExam(btn.dataset.id);
            await refreshExamsList();
          }
        }
      });
    });
  } catch (err) {
    listEl.innerHTML = `<div class="col-span-2 text-red-600 text-sm">Lỗi tải danh sách đề: ${escapeHtml(err.message || err)}</div>`;
  }
}

function openEditExamSettingsModal(exam) {
  activeEditSettingsExam = exam;
  const st = exam.settings || {};
  const sc = st.scoring || {};
  const p1 = Number.isFinite(Number(sc.p1PerQ)) ? Number(sc.p1PerQ) : 0.25;
  const p2 = Number.isFinite(Number(sc.p2PerQ)) ? Number(sc.p2PerQ) : 1.0;
  const p3 = Number.isFinite(Number(sc.p3PerQ)) ? Number(sc.p3PerQ) : 0.5;
  const schedules = Array.isArray(st.classSchedules) ? st.classSchedules : [];
  const schedText = schedules.map((s) => `${s.lop} | ${s.startTime || ""} | ${s.endTime || ""}`).join("\n");

  $("editSettingsBody").innerHTML = `
    <div><label class="text-xs font-bold text-slate-500">Tiêu đề đề</label><input id="es_title" value="${escapeHtml(exam.title || "")}" class="w-full p-2 border rounded-lg font-bold"/></div>
    <div><label class="text-xs font-bold text-slate-500">Tên giáo viên</label><input id="es_teacher" value="${escapeHtml(exam.teacher_name || "")}" class="w-full p-2 border rounded-lg"/></div>
    <div class="grid grid-cols-2 gap-2">
      <div><label class="text-xs font-bold text-slate-500">Thời gian làm (phút)</label><input id="es_min" type="number" value="${st.timeLimitMin || 90}" class="w-full p-2 border rounded-lg font-bold"/></div>
      <div><label class="text-xs font-bold text-slate-500">Số lần làm (0 = ∞)</label><input id="es_att" type="number" value="${st.maxAttempts ?? 2}" class="w-full p-2 border rounded-lg font-bold"/></div>
    </div>
    <div class="bg-indigo-50/60 border border-indigo-200 rounded-xl p-3 space-y-2">
      <div class="text-xs font-extrabold text-indigo-900">🎯 Thang điểm chấm bài</div>
      <div class="grid grid-cols-3 gap-2">
        <div><label class="text-[11px] font-bold text-slate-500">P1 (4PA)/câu</label><input id="es_p1" type="number" step="0.05" min="0" value="${p1}" class="w-full p-1.5 border rounded-lg bg-white text-xs font-bold text-center"/></div>
        <div><label class="text-[11px] font-bold text-slate-500">P2 (Đ/S)/câu</label><input id="es_p2" type="number" step="0.1" min="0" value="${p2}" class="w-full p-1.5 border rounded-lg bg-white text-xs font-bold text-center"/></div>
        <div><label class="text-[11px] font-bold text-slate-500">P3 (TLN)/câu</label><input id="es_p3" type="number" step="0.05" min="0" value="${p3}" class="w-full p-1.5 border rounded-lg bg-white text-xs font-bold text-center"/></div>
      </div>
      <label class="flex items-center gap-1.5 text-xs font-bold text-indigo-900"><input id="es_scale10" type="checkbox" ${sc.scaleTo10 ? "checked" : ""}/> Tự động quy đổi tổng điểm về thang 10</label>
    </div>
    <div class="grid grid-cols-2 gap-2">
      <div><label class="text-xs font-bold text-slate-500">Giờ bắt đầu (chung)</label><input id="es_start" type="datetime-local" value="${escapeHtml(st.startTime || "")}" class="w-full p-2 border rounded-lg text-xs"/></div>
      <div><label class="text-xs font-bold text-slate-500">Giờ kết thúc (chung)</label><input id="es_end" type="datetime-local" value="${escapeHtml(st.endTime || "")}" class="w-full p-2 border rounded-lg text-xs"/></div>
    </div>
    <div>
      <label class="text-xs font-bold text-slate-500">Lịch riêng theo lớp (mỗi dòng: <code>Lớp | YYYY-MM-DDTHH:MM | YYYY-MM-DDTHH:MM</code>)</label>
      <textarea id="es_cls" rows="3" placeholder="9A5 | 2026-12-10T20:00 | 2026-12-10T23:00" class="w-full p-2 border rounded-lg font-mono text-xs">${escapeHtml(schedText)}</textarea>
    </div>
    <div><label class="text-xs font-bold text-slate-500">Webhook báo kết quả / vi phạm</label><input id="es_hook" value="${escapeHtml(st.notifyWebhookUrl || "")}" class="w-full p-2 border rounded-lg font-mono text-xs"/></div>
    <div class="flex flex-wrap gap-4 pt-1 text-xs font-semibold">
      <label class="flex items-center gap-1.5"><input id="es_cheat" type="checkbox" ${st.antiCheat !== false ? "checked" : ""}/> Chống rời tab</label>
      <label class="flex items-center gap-1.5"><input id="es_roster" type="checkbox" ${st.requireStudentList ? "checked" : ""}/> Bắt buộc trong Danh sách HS</label>
    </div>
  `;
  $("editSettingsModal").classList.remove("hidden");
}

async function saveEditedExamSettings() {
  if (!activeEditSettingsExam) return;
  const st = { ...(activeEditSettingsExam.settings || {}) };
  const title = $("es_title").value.trim() || activeEditSettingsExam.title;
  const teacherName = $("es_teacher").value.trim();
  const classSchedules = $("es_cls").value
    .split("\n")
    .map((ln) => ln.split("|").map((p) => p.trim()))
    .filter((parts) => parts[0] && (parts[1] || parts[2]))
    .map((parts) => ({ lop: parts[0], startTime: parts[1] || "", endTime: parts[2] || "" }));

  const p1 = Number($("es_p1").value);
  const p2 = Number($("es_p2").value);
  const p3 = Number($("es_p3").value);

  st.title = title;
  st.teacherName = teacherName;
  st.timeLimitMin = Math.max(1, Number($("es_min").value) || 90);
  st.maxAttempts = Math.max(0, Number($("es_att").value) || 0);
  st.scoring = {
    p1PerQ: Number.isFinite(p1) && p1 >= 0 ? p1 : 0.25,
    p2PerQ: Number.isFinite(p2) && p2 >= 0 ? p2 : 1.0,
    p3PerQ: Number.isFinite(p3) && p3 >= 0 ? p3 : 0.5,
    scaleTo10: Boolean($("es_scale10").checked),
  };
  st.startTime = $("es_start").value || "";
  st.endTime = $("es_end").value || "";
  st.classSchedules = classSchedules;
  st.notifyWebhookUrl = $("es_hook").value.trim();
  st.antiCheat = $("es_cheat").checked;
  st.requireStudentList = $("es_roster").checked;

  await updateExamSettings(activeEditSettingsExam.id, { title, teacherName, settings: st });
  $("editSettingsModal").classList.add("hidden");
  await refreshExamsList();
  alert("Đã lưu thay đổi giờ thi & cấu hình đề!");
}

function closeScoresModal() {
  if (monitorIntervalId) { clearInterval(monitorIntervalId); monitorIntervalId = null; }
  $("scoresModal").classList.add("hidden");
}

function syncMonitorAutoRefresh() {
  if (monitorIntervalId) { clearInterval(monitorIntervalId); monitorIntervalId = null; }
  if ($("autoRefreshMonitorChk").checked && !$("scoresModal").classList.contains("hidden")) {
    monitorIntervalId = setInterval(refreshMonitorData, 5000);
  }
}

async function openScoresModal(exam) {
  currentScoresCtx = { exam, submissions: [] };
  $("scoresModalTitle").textContent = `📡 Giám sát & Bảng điểm: ${exam.title}`;
  $("monitorStatusFilter").value = "all";
  $("scoresModal").classList.remove("hidden");
  await refreshMonitorData(true);
  syncMonitorAutoRefresh();
}

async function refreshMonitorData(resetClassDropdown = false) {
  if (!currentScoresCtx.exam) return;
  const [subs, freshExam] = await Promise.all([
    listSubmissionsByExam(currentScoresCtx.exam.id),
    getExamBySlug(currentScoresCtx.exam.slug),
  ]);
  if (freshExam) currentScoresCtx.exam = freshExam;
  currentScoresCtx.submissions = subs;

  const classSet = new Set();
  subs.forEach((s) => s.lop && classSet.add(s.lop.trim()));
  myStudents.forEach((st) => st.lop && classSet.add(st.lop.trim()));
  const classes = [...classSet].sort();

  const sel = $("monitorClassFilter");
  const prevVal = resetClassDropdown ? "" : sel.value;
  sel.innerHTML = `<option value="">Tất cả các lớp (${classes.length})</option>` +
    classes.map((c) => `<option value="${escapeHtml(c)}" ${c === prevVal ? "selected" : ""}>Lớp ${escapeHtml(c)}</option>`).join("");

  renderMonitorTable();
}

function renderMonitorTable() {
  const { exam, submissions } = currentScoresCtx;
  if (!exam) return;
  const norm = (s) => String(s || "").trim().toLowerCase().replace(/\s+/g, " ");
  const clsFilter = $("monitorClassFilter").value;
  const stFilter = $("monitorStatusFilter").value;

  const subsByClass = clsFilter ? submissions.filter((s) => norm(s.lop) === norm(clsFilter)) : submissions;
  const rosterByClass = clsFilter ? myStudents.filter((r) => norm(r.lop) === norm(clsFilter)) : myStudents;

  const doing = subsByClass.filter((s) => s.trang_thai === "ĐANG LÀM");
  const done = subsByClass.filter((s) => s.trang_thai === "Bình thường");
  const viol = subsByClass.filter((s) => s.trang_thai === "Vi phạm");

  const participated = new Set(subsByClass.map((s) => `${norm(s.ho_ten)}|${norm(s.lop)}|${norm(s.ma_hs)}`));
  const notStarted = rosterByClass.filter((r) => !participated.has(`${norm(r.ho_ten)}|${norm(r.lop)}|${norm(r.ma_hs)}`));

  const maxAttemptsLimit = Number(exam.settings?.maxAttempts) || 0;
  const avg = done.length ? (done.reduce((a, b) => a + Number(b.tong_diem || 0), 0) / done.length).toFixed(2) : "—";
  $("scoresModalStats").textContent = `Cập nhật lúc ${new Date().toLocaleTimeString("vi-VN")} • Giới hạn: ${maxAttemptsLimit || "∞"} lần • Điểm TB: ${avg} • Tổng lượt: ${subsByClass.length}`;

  // Tính thứ tự Lần 1, Lần 2, Lần 3... theo thời gian tăng dần & tổng số lần thực tế của từng HS
  const chronoSubs = [...submissions].sort((a, b) => new Date(a.started_at || 0) - new Date(b.started_at || 0));
  const totalCountByKey = new Map();
  const attemptNoBySubId = new Map();
  for (const s of chronoSubs) {
    const key = makeStudentKey(s.ho_ten, s.lop, s.ma_hs);
    const n = (totalCountByKey.get(key) || 0) + 1;
    totalCountByKey.set(key, n);
    attemptNoBySubId.set(s.id, n);
  }

  $("monitorSummaryCards").innerHTML = `
    <div class="p-3 rounded-xl bg-amber-50 border border-amber-200"><div class="text-[11px] font-bold text-amber-700">🟡 ĐANG LÀM BÀI</div><div class="text-2xl font-extrabold text-amber-800">${doing.length}</div></div>
    <div class="p-3 rounded-xl bg-emerald-50 border border-emerald-200"><div class="text-[11px] font-bold text-emerald-700">🟢 ĐÃ NỘP BÀI</div><div class="text-2xl font-extrabold text-emerald-800">${done.length} <span class="text-xs font-semibold">(TB: ${avg})</span></div></div>
    <div class="p-3 rounded-xl bg-rose-50 border border-rose-200"><div class="text-[11px] font-bold text-rose-700">🔴 VI PHẠM</div><div class="text-2xl font-extrabold text-rose-800">${viol.length}</div></div>
    <div class="p-3 rounded-xl bg-slate-100 border border-slate-200"><div class="text-[11px] font-bold text-slate-600">⚪ CHƯA VÀO THI</div><div class="text-2xl font-extrabold text-slate-800">${notStarted.length} <span class="text-xs font-semibold">/ ${rosterByClass.length} HS</span></div></div>
  `;

  if (stFilter === "CHUA_THI") {
    $("scoresTableBody").innerHTML = notStarted.length
      ? notStarted.map((r, idx) => `
          <tr class="hover:bg-slate-50">
            <td class="px-3 py-2.5 text-slate-400">${idx + 1}</td>
            <td class="px-3 py-2.5 font-bold">${escapeHtml(r.ho_ten)}</td>
            <td class="px-3 py-2.5">${escapeHtml(r.lop)}</td>
            <td class="px-3 py-2.5 font-mono text-xs">${escapeHtml(r.ma_hs)}</td>
            <td class="px-3 py-2.5 text-xs text-slate-400">0 / ${maxAttemptsLimit || "∞"}</td>
            <td class="px-3 py-2.5"><span class="px-2 py-0.5 rounded-full text-xs font-bold bg-slate-100 text-slate-600">⚪ Chưa vào thi</span></td>
            <td colspan="8" class="px-3 py-2.5 text-slate-400 italic text-xs">Chưa bắt đầu làm bài</td>
          </tr>`).join("")
      : `<tr><td colspan="14" class="px-4 py-10 text-center text-slate-400">${rosterByClass.length ? "Tất cả học sinh trong danh sách đều đã vào thi!" : "Chưa nhập Danh sách HS ở tab '👥 Danh sách HS' nên chưa đối chiếu được ai chưa thi."}</td></tr>`;
    return;
  }

  const rowsToShow = stFilter === "all" ? subsByClass : subsByClass.filter((s) => s.trang_thai === stFilter);
  const fmtDt = (iso) => (iso ? new Date(iso).toLocaleTimeString("vi-VN") + " " + new Date(iso).toLocaleDateString("vi-VN") : "—");

  $("scoresTableBody").innerHTML = rowsToShow.length
    ? rowsToShow.map((s, idx) => {
        const sKey = makeStudentKey(s.ho_ten, s.lop, s.ma_hs);
        const actualCount = totalCountByKey.get(sKey) || 1;
        const attemptNo = attemptNoBySubId.get(s.id) || 1;
        const effectiveUsed = getEffectiveAttempts(exam, actualCount, s.ho_ten, s.lop, s.ma_hs);
        const isAtLimit = maxAttemptsLimit > 0 && effectiveUsed >= maxAttemptsLimit;
        const wasReset = effectiveUsed !== actualCount;

        const limitPillCls = isAtLimit
          ? "bg-rose-100 text-rose-700"
          : wasReset
            ? "bg-emerald-100 text-emerald-700"
            : "bg-slate-100 text-slate-700";

        let statusHtml = "";
        if (s.trang_thai === "ĐANG LÀM") {
          const pingSec = s.last_ping_at ? Math.max(0, Math.round((Date.now() - new Date(s.last_ping_at).getTime()) / 1000)) : 0;
          const prog = s.total_questions ? `${s.answered_count || 0}/${s.total_questions} câu` : "đang làm";
          statusHtml = `<span class="px-2 py-0.5 rounded-full text-xs font-bold bg-amber-100 text-amber-800">🟡 ĐANG LÀM (${prog})</span><div class="text-[10px] text-slate-400 mt-0.5">Online ${pingSec}s trước</div>`;
        } else if (s.trang_thai === "Vi phạm") {
          statusHtml = `<span class="px-2 py-0.5 rounded-full text-xs font-bold bg-rose-100 text-rose-700">🔴 VI PHẠM</span>`;
        } else {
          statusHtml = `<span class="px-2 py-0.5 rounded-full text-xs font-bold bg-emerald-100 text-emerald-700">🟢 ĐÃ NỘP</span>`;
        }
        return `
          <tr class="hover:bg-slate-50">
            <td class="px-3 py-2.5 text-slate-400">${idx + 1}</td>
            <td class="px-3 py-2.5 font-bold">${escapeHtml(s.ho_ten)}</td>
            <td class="px-3 py-2.5">${escapeHtml(s.lop)}</td>
            <td class="px-3 py-2.5 font-mono text-xs">${escapeHtml(s.ma_hs)}</td>
            <td class="px-3 py-2.5 whitespace-nowrap">
              <div class="flex items-center gap-1.5">
                <span class="px-2 py-0.5 rounded-md bg-indigo-50 text-indigo-700 text-[11px] font-extrabold">Lần ${attemptNo}</span>
                <span class="px-2 py-0.5 rounded-full text-[11px] font-bold ${limitPillCls}" title="Số lượt đang tính giới hạn / Tổng lượt cho phép">${effectiveUsed}/${maxAttemptsLimit || "∞"}</span>
                <button data-eaidx="${idx}" type="button" title="Sửa số lần làm của HS này (giữ nguyên điểm cũ)" class="edit-attempt-btn px-1.5 py-0.5 rounded border border-indigo-200 bg-white hover:bg-indigo-50 text-indigo-700 text-[11px] font-bold">✏ Sửa</button>
              </div>
              ${wasReset ? `<div class="text-[10px] text-emerald-700 font-semibold mt-0.5">Lịch sử: ${actualCount} lần (đã chỉnh lượt)</div>` : ""}
            </td>
            <td class="px-3 py-2.5">${statusHtml}</td>
            <td class="px-3 py-2.5 text-xs text-slate-600 whitespace-nowrap">${fmtDt(s.started_at)}</td>
            <td class="px-3 py-2.5 text-xs text-slate-600 whitespace-nowrap">${fmtDt(s.submitted_at)}</td>
            <td class="px-3 py-2.5 text-xs text-slate-500 whitespace-nowrap">${escapeHtml(s.thoi_gian_lam || "—")}</td>
            <td class="px-2 py-2.5 text-center">${s.trang_thai === "ĐANG LÀM" ? "—" : Number(s.diem_p1 || 0).toFixed(2)}</td>
            <td class="px-2 py-2.5 text-center">${s.trang_thai === "ĐANG LÀM" ? "—" : Number(s.diem_p2 || 0).toFixed(2)}</td>
            <td class="px-2 py-2.5 text-center">${s.trang_thai === "ĐANG LÀM" ? "—" : Number(s.diem_p3 || 0).toFixed(2)}</td>
            <td class="px-2 py-2.5 text-center font-extrabold text-indigo-700">${s.trang_thai === "ĐANG LÀM" ? "—" : Number(s.tong_diem || 0).toFixed(2)}</td>
            <td class="px-3 py-2.5 text-center">
              ${s.chi_tiet ? `<button data-subidx="${idx}" class="view-sub-detail px-2.5 py-1 rounded-lg bg-slate-100 hover:bg-indigo-100 text-indigo-700 text-xs font-bold">🔍 Xem</button>` : "—"}
            </td>
          </tr>`;
      }).join("")
    : `<tr><td colspan="14" class="px-4 py-10 text-center text-slate-400">Không có dữ liệu phù hợp bộ lọc.</td></tr>`;

  $("scoresTableBody").querySelectorAll(".edit-attempt-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      const sub = rowsToShow[Number(btn.dataset.eaidx)];
      if (!sub) return;
      const sKey = makeStudentKey(sub.ho_ten, sub.lop, sub.ma_hs);
      const actualCount = totalCountByKey.get(sKey) || 1;
      const effectiveUsed = getEffectiveAttempts(exam, actualCount, sub.ho_ten, sub.lop, sub.ma_hs);
      openEditAttemptsModal(sub, actualCount, effectiveUsed);
    });
  });

  $("scoresTableBody").querySelectorAll(".view-sub-detail").forEach((btn) => {
    btn.addEventListener("click", () => {
      const sub = rowsToShow[Number(btn.dataset.subidx)];
      if (!sub) return;
      $("detailSubTitle").textContent = `Chi tiết bài làm: ${sub.ho_ten} (${sub.lop} - ${sub.ma_hs}) — ${Number(sub.tong_diem || 0).toFixed(2)} điểm`;
      $("detailSubBody").textContent = sub.chi_tiet || "(Không có chi tiết)";
      $("detailSubModal").classList.remove("hidden");
    });
  });
}

function openEditAttemptsModal(student, actualCount, effectiveUsed) {
  const exam = currentScoresCtx.exam;
  if (!exam) return;
  const maxAtt = Number(exam.settings?.maxAttempts) || 0;
  activeEditAttemptsCtx = { exam, student, actualCount, maxAtt };

  $("eaStudentInfo").innerHTML = `
    <div class="font-extrabold text-slate-900 text-sm">${escapeHtml(student.ho_ten)}</div>
    <div class="text-slate-600">Lớp: <b>${escapeHtml(student.lop)}</b> • Mã HS: <b class="font-mono">${escapeHtml(student.ma_hs)}</b></div>
  `;
  $("eaHistoryInfo").innerHTML =
    `Học sinh này hiện có <b>${actualCount} lần làm bài</b> đã lưu điểm trong hệ thống. Toàn bộ điểm các lần cũ (Lần 1${actualCount >= 2 ? ", Lần 2" : ""}${actualCount >= 3 ? "..." : ""}) sẽ <b>được giữ nguyên 100%</b>.`;
  $("eaUsedInput").value = String(effectiveUsed);
  $("eaMaxLimitLabel").textContent = maxAtt > 0 ? `/ tối đa ${maxAtt} lần của đề` : "(đề đang không giới hạn số lần)";
  updateEditAttemptsPreview();
  $("editAttemptsModal").classList.remove("hidden");
}

function updateEditAttemptsPreview() {
  if (!activeEditAttemptsCtx) return;
  const { actualCount, maxAtt } = activeEditAttemptsCtx;
  const desired = Math.max(0, Math.floor(Number($("eaUsedInput").value) || 0));
  const nextNo = actualCount + 1;
  if (maxAtt > 0) {
    const remain = Math.max(0, maxAtt - desired);
    $("eaPreviewNote").innerHTML = remain > 0
      ? `✅ Sau khi lưu: học sinh được làm thêm <b>${remain} lượt nữa</b> (bài tiếp theo sẽ lưu thành <b>Lần ${nextNo}</b>; điểm từ Lần 1 đến Lần ${actualCount} giữ nguyên).`
      : `🔒 Sau khi lưu: học sinh đang ở mức <b>${desired}/${maxAtt}</b> nên sẽ tạm bị chặn không làm thêm được (nhập nhỏ hơn ${maxAtt}, VD: <b>0</b> để mở lại).`;
  } else {
    $("eaPreviewNote").innerHTML = `✅ Sau khi lưu: số lượt tính giới hạn sẽ là <b>${desired}</b> (bài tiếp theo lưu thành <b>Lần ${nextNo}</b>).`;
  }
}

async function saveEditedStudentAttempts() {
  if (!activeEditAttemptsCtx) return;
  const { exam, student, actualCount } = activeEditAttemptsCtx;
  const desired = Math.max(0, Math.floor(Number($("eaUsedInput").value) || 0));
  const btn = $("saveEditAttemptsBtn");
  btn.disabled = true;
  btn.textContent = "⏳ Đang lưu...";
  try {
    const updated = await updateStudentAttemptUsed(exam, student, actualCount, desired);
    if (updated) {
      currentScoresCtx.exam = { ...exam, settings: updated.settings || exam.settings };
    } else {
      const nextSettings = { ...(exam.settings || {}) };
      const nextOffsets = { ...(nextSettings.attemptOffsets || {}) };
      const key = makeStudentKey(student.ho_ten, student.lop, student.ma_hs);
      const off = actualCount - desired;
      if (off === 0) delete nextOffsets[key];
      else nextOffsets[key] = off;
      nextSettings.attemptOffsets = nextOffsets;
      currentScoresCtx.exam = { ...exam, settings: nextSettings };
    }
    $("editAttemptsModal").classList.add("hidden");
    renderMonitorTable();
    await refreshExamsList();
    if (isSuperAdmin) await refreshAdminExamsList();
  } catch (err) {
    alert("Lỗi cập nhật số lần làm bài: " + (err.message || err));
  } finally {
    btn.disabled = false;
    btn.textContent = "💾 Lưu thay đổi";
  }
}

async function refreshStudentsList() {
  myStudents = await listMyStudents(currentUser.id);
  $("studentsCountBar").textContent = `Tổng số học sinh đã lưu: ${myStudents.length}`;
  $("studentsTableBody").innerHTML = myStudents.length
    ? myStudents.slice(0, 500).map((s) => `
        <tr>
          <td class="px-4 py-2 text-slate-400">${s.stt}</td>
          <td class="px-4 py-2 font-semibold">${escapeHtml(s.ho_ten)}</td>
          <td class="px-4 py-2">${escapeHtml(s.lop)}</td>
          <td class="px-4 py-2 font-mono text-xs">${escapeHtml(s.ma_hs)}</td>
        </tr>`).join("")
    : `<tr><td colspan="4" class="px-4 py-8 text-center text-slate-400">Chưa có danh sách học sinh (nếu không nhập danh sách, học sinh vẫn tự do nhập tên vào thi khi tắt tùy chọn bắt buộc khớp danh sách).</td></tr>`;
}

// ============================================================================
// THEO DÕI & CẢNH BÁO VI PHẠM TRỰC TIẾP TRÊN DASHBOARD GIÁO VIÊN
// ============================================================================
async function pollViolationsOnce() {
  if (!currentUser) return;
  const rows = await listRecentViolationsForTeacher(currentUser.id);
  latestViolations = rows;
  updateViolationBadge();

  const fresh = rows.filter((v) => !knownViolationIds.has(v.id));
  if (fresh.length) {
    fresh.forEach((v) => {
      knownViolationIds.add(v.id);
      showViolationToast(v);
    });
    try {
      const audio = $("alertChimeSound");
      if (audio) { audio.currentTime = 0; audio.play().catch(() => {}); }
    } catch {}
  }
}

async function startViolationWatcher() {
  const initial = await listRecentViolationsForTeacher(currentUser.id);
  latestViolations = initial;
  knownViolationIds = new Set(initial.map((v) => v.id));
  updateViolationBadge();

  // Nhận báo vi phạm, đăng ký GV mới & đề thi mới TỨC THÌ (< 0.1s) khi chạy chế độ Local Demo giữa 2 tab trên cùng trình duyệt
  window.addEventListener("storage", (e) => {
    if (e.key === "thionline_local_submissions_v1") {
      pollViolationsOnce();
      if (!$("scoresModal").classList.contains("hidden")) refreshMonitorData();
    }
    if (e.key === "thionline_local_teachers_v1" && isSuperAdmin) {
      refreshTeachersList();
    }
    if (e.key === "thionline_local_exams_v1" && isSuperAdmin) {
      refreshAdminExamsList();
    }
  });

  if (violationPollerId) clearInterval(violationPollerId);
  violationPollerId = setInterval(pollViolationsOnce, 6000);
}

function updateViolationBadge() {
  const badge = $("violationCountBadge");
  const count = latestViolations.length;
  badge.textContent = String(count);
  badge.className = count > 0
    ? "px-1.5 py-0.5 rounded-full bg-rose-600 text-white text-[10px] font-extrabold animate-pulse"
    : "px-1.5 py-0.5 rounded-full bg-slate-200 text-slate-700 text-[10px] font-extrabold";
}

function showViolationToast(v) {
  const box = $("violationToastBox");
  const el = document.createElement("div");
  el.className = "pointer-events-auto bg-rose-600 text-white p-4 rounded-2xl shadow-2xl border-2 border-rose-300 text-xs space-y-1";
  const timeStr = new Date(v.submitted_at || v.started_at).toLocaleTimeString("vi-VN");
  el.innerHTML = `
    <div class="flex items-center justify-between font-extrabold text-sm">
      <span>🚨 CẢNH BÁO VI PHẠM!</span>
      <button class="text-rose-200 hover:text-white font-bold">✕</button>
    </div>
    <div><b>${escapeHtml(v.ho_ten)}</b> — Lớp <b>${escapeHtml(v.lop)}</b> (${escapeHtml(v.ma_hs)})</div>
    <div class="text-rose-100">${escapeHtml(v.chi_tiet || "Rời tab quá 3 lần")} • ${timeStr}</div>
  `;
  el.querySelector("button").addEventListener("click", () => el.remove());
  box.prepend(el);
  setTimeout(() => el.remove(), 15000);
}

function openViolationsModal() {
  const body = $("violationsModalBody");
  body.innerHTML = latestViolations.length
    ? latestViolations.map((v) => `
        <div class="p-3.5 rounded-xl bg-rose-50/70 border border-rose-200 flex items-center justify-between gap-3 text-xs">
          <div>
            <div class="font-extrabold text-rose-900 text-sm">🚨 ${escapeHtml(v.ho_ten)} <span class="font-normal text-slate-600">• Lớp ${escapeHtml(v.lop)} • Mã HS: ${escapeHtml(v.ma_hs)}</span></div>
            <div class="text-rose-700 mt-0.5">${escapeHtml(v.chi_tiet || "Vi phạm quy chế thi")}</div>
            <div class="text-slate-400 mt-0.5">Mã đề: ${escapeHtml(v.exam_slug || "")} • Thời điểm: ${new Date(v.submitted_at || v.started_at).toLocaleString("vi-VN")}</div>
          </div>
        </div>`).join("")
    : `<div class="text-center py-10 text-slate-400 text-sm">Chưa ghi nhận học sinh nào vi phạm quy chế.</div>`;
  $("violationsModal").classList.remove("hidden");
}

// ============================================================================
// QUẢN LÝ TÀI KHOẢN GIÁO VIÊN (SUPER ADMIN — DUYỆT / GIA HẠN / KHÓA)
// ============================================================================
function getEffectiveTeacherState(acc) {
  if (acc.status === "blocked") return "blocked";
  if (acc.status !== "approved") return "pending";
  if (acc.expires_at && new Date(acc.expires_at) < new Date()) return "expired";
  return "approved";
}

function computeExpiryIsoFromSelect(val, customDateStr) {
  if (!val || val === "forever") return null;
  if (val === "custom") {
    if (!customDateStr) return null;
    const d = new Date(customDateStr + "T23:59:59");
    return isNaN(d.getTime()) ? null : d.toISOString();
  }
  const days = Number(val);
  if (!days || days <= 0) return null;
  const d = new Date();
  d.setDate(d.getDate() + days);
  return d.toISOString();
}

async function refreshTeachersList() {
  if (!isSuperAdmin) return;
  try {
    allTeachers = await listAllTeacherAccounts();
    renderTeachersTable();
  } catch (err) {
    $("teachersTableBody").innerHTML = `<tr><td colspan="6" class="px-4 py-8 text-center text-rose-600">Lỗi tải danh sách giáo viên: ${escapeHtml(err.message || err)}</td></tr>`;
  }
}

function renderTeachersTable() {
  const counts = { total: allTeachers.length, pending: 0, approved: 0, expired: 0, blocked: 0 };
  allTeachers.forEach((t) => { counts[getEffectiveTeacherState(t)]++; });

  const badge = $("pendingTeachersBadge");
  if (counts.pending > 0) {
    badge.textContent = String(counts.pending);
    badge.classList.remove("hidden");
  } else {
    badge.classList.add("hidden");
  }

  $("adminTeachersStats").innerHTML = `
    <div class="p-3.5 rounded-xl bg-amber-50 border border-amber-200"><div class="text-[11px] font-bold text-amber-700">🟡 CHỜ DUYỆT</div><div class="text-2xl font-extrabold text-amber-800">${counts.pending}</div></div>
    <div class="p-3.5 rounded-xl bg-emerald-50 border border-emerald-200"><div class="text-[11px] font-bold text-emerald-700">🟢 ĐANG HOẠT ĐỘNG</div><div class="text-2xl font-extrabold text-emerald-800">${counts.approved}</div></div>
    <div class="p-3.5 rounded-xl bg-orange-50 border border-orange-200"><div class="text-[11px] font-bold text-orange-700">🟠 HẾT HẠN</div><div class="text-2xl font-extrabold text-orange-800">${counts.expired}</div></div>
    <div class="p-3.5 rounded-xl bg-rose-50 border border-rose-200"><div class="text-[11px] font-bold text-rose-700">🔴 ĐÃ KHÓA</div><div class="text-2xl font-extrabold text-rose-800">${counts.blocked}</div></div>
  `;

  const stFilter = $("teacherStatusFilter").value;
  const kw = ($("teacherSearchInput").value || "").trim().toLowerCase();

  const filtered = allTeachers.filter((t) => {
    const eff = getEffectiveTeacherState(t);
    if (stFilter !== "all" && eff !== stFilter) return false;
    if (kw) {
      const hay = `${t.email} ${t.full_name} ${t.phone} ${t.school} ${t.note}`.toLowerCase();
      if (!hay.includes(kw)) return false;
    }
    return true;
  });

  const tbody = $("teachersTableBody");
  if (!filtered.length) {
    tbody.innerHTML = `<tr><td colspan="6" class="px-4 py-10 text-center text-slate-400">Chưa có tài khoản giáo viên nào phù hợp bộ lọc.</td></tr>`;
    return;
  }

  tbody.innerHTML = filtered.map((t) => {
    const eff = getEffectiveTeacherState(t);
    const badgeMap = {
      pending: `<span class="px-2.5 py-0.5 rounded-full text-xs font-bold bg-amber-100 text-amber-800">🟡 Chờ duyệt</span>`,
      approved: `<span class="px-2.5 py-0.5 rounded-full text-xs font-bold bg-emerald-100 text-emerald-700">🟢 Đã duyệt</span>`,
      expired: `<span class="px-2.5 py-0.5 rounded-full text-xs font-bold bg-orange-100 text-orange-800">🟠 Hết hạn</span>`,
      blocked: `<span class="px-2.5 py-0.5 rounded-full text-xs font-bold bg-rose-100 text-rose-700">🔴 Đã khóa</span>`,
    };
    const expText = t.expires_at
      ? new Date(t.expires_at).toLocaleDateString("vi-VN")
      : `<span class="text-emerald-700 font-bold">♾ Vĩnh viễn</span>`;

    return `
      <tr class="hover:bg-slate-50">
        <td class="px-4 py-3 font-mono text-xs font-bold text-indigo-700">${escapeHtml(t.email)}</td>
        <td class="px-4 py-3">
          <div class="font-bold text-slate-800">${escapeHtml(t.full_name || "(Chưa nhập tên)")}</div>
          <div class="text-[11px] text-slate-500">${escapeHtml(t.school || "")}</div>
        </td>
        <td class="px-4 py-3">
          <div class="font-semibold text-slate-700">${escapeHtml(t.phone || "—")}</div>
          ${t.note ? `<div class="text-[11px] text-slate-400 italic">${escapeHtml(t.note)}</div>` : ""}
        </td>
        <td class="px-4 py-3">${badgeMap[eff]}</td>
        <td class="px-4 py-3 text-xs whitespace-nowrap">${expText}</td>
        <td class="px-4 py-3 text-right whitespace-nowrap space-x-1">
          ${eff !== "approved"
            ? `<button data-tact="approve" data-email="${escapeHtml(t.email)}" class="t-act px-2.5 py-1 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-bold">✅ Duyệt</button>`
            : `<button data-tact="block" data-email="${escapeHtml(t.email)}" class="t-act px-2.5 py-1 rounded-lg border border-rose-200 text-rose-600 hover:bg-rose-50 text-xs font-bold">🔒 Khóa</button>`}
          <button data-tact="extend30" data-email="${escapeHtml(t.email)}" title="Cộng thêm 30 ngày & kích hoạt" class="t-act px-2 py-1 rounded-lg bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-xs font-bold">+30 ngày</button>
          <button data-tact="extend365" data-email="${escapeHtml(t.email)}" title="Cộng thêm 1 năm & kích hoạt" class="t-act px-2 py-1 rounded-lg bg-sky-50 hover:bg-sky-100 text-sky-700 text-xs font-bold">+1 năm</button>
          <button data-tact="delete" data-email="${escapeHtml(t.email)}" class="t-act px-2 py-1 rounded-lg border border-slate-200 text-slate-500 hover:bg-rose-50 hover:text-rose-600 text-xs font-bold">🗑</button>
        </td>
      </tr>
    `;
  }).join("");

  tbody.querySelectorAll(".t-act").forEach((btn) => {
    btn.addEventListener("click", async () => {
      const act = btn.dataset.tact;
      const email = btn.dataset.email;
      const acc = allTeachers.find((x) => x.email.toLowerCase() === email.toLowerCase());
      if (!acc) return;
      try {
        if (act === "approve") {
          const isAlreadyExpired = acc.expires_at && new Date(acc.expires_at) < new Date();
          await upsertTeacherAccount({
            ...acc,
            status: "approved",
            expires_at: isAlreadyExpired ? null : acc.expires_at,
          });
        } else if (act === "block") {
          await upsertTeacherAccount({ ...acc, status: "blocked" });
        } else if (act === "extend30" || act === "extend365") {
          const addDays = act === "extend365" ? 365 : 30;
          const baseDate = acc.expires_at && new Date(acc.expires_at) > new Date()
            ? new Date(acc.expires_at)
            : new Date();
          baseDate.setDate(baseDate.getDate() + addDays);
          await upsertTeacherAccount({
            ...acc,
            status: "approved",
            expires_at: baseDate.toISOString(),
          });
        } else if (act === "delete") {
          if (!confirm(`Xóa tài khoản giáo viên "${acc.email}" khỏi danh sách cấp quyền?`)) return;
          await deleteTeacherAccount(acc.email);
        }
        await refreshTeachersList();
      } catch (err) {
        alert("Lỗi cập nhật tài khoản GV: " + (err.message || err));
      }
    });
  });
}

async function handleAddTeacher() {
  const email = $("addTeacherEmail").value.trim().toLowerCase();
  if (!email || !email.includes("@")) {
    alert("Vui lòng nhập địa chỉ Gmail hợp lệ của giáo viên.");
    return;
  }
  const expVal = $("addTeacherExpiry").value;
  const customDate = $("addTeacherExpiryDate").value;
  if (expVal === "custom" && !customDate) {
    alert("Vui lòng chọn ngày hết hạn cụ thể.");
    return;
  }
  const expires_at = computeExpiryIsoFromSelect(expVal, customDate);
  const btn = $("addTeacherBtn");
  btn.disabled = true;
  btn.textContent = "⏳ Đang lưu...";
  try {
    await upsertTeacherAccount({
      email,
      full_name: $("addTeacherName").value.trim(),
      phone: $("addTeacherPhone").value.trim(),
      school: $("addTeacherSchool").value.trim(),
      status: "approved",
      expires_at,
      note: $("addTeacherNote").value.trim(),
    });
    $("addTeacherEmail").value = "";
    $("addTeacherName").value = "";
    $("addTeacherPhone").value = "";
    $("addTeacherSchool").value = "";
    $("addTeacherNote").value = "";
    await refreshTeachersList();
    alert(`Đã cấp quyền thành công cho ${email}!`);
  } catch (err) {
    alert("Lỗi cấp quyền GV: " + (err.message || err));
  } finally {
    btn.disabled = false;
    btn.textContent = "✅ Duyệt & Cấp quyền ngay";
  }
}

// ============================================================================
// ADMIN KIỂM TRA TOÀN BỘ ĐỀ THI CỦA CÁC GIÁO VIÊN
// ============================================================================
function countExamMissingAnswers(ex) {
  const q = ex?.questions || { part1: [], part2: [], part3: [] };
  let miss = 0;
  (q.part1 || []).forEach((item) => { if (!item.answer) miss++; });
  (q.part2 || []).forEach((item) => {
    const a = item.answers || {};
    if (!a.a || !a.b || !a.c || !a.d) miss++;
  });
  (q.part3 || []).forEach((item) => { if (!item.answer) miss++; });
  return miss;
}

async function refreshAdminExamsList() {
  if (!isSuperAdmin) return;
  try {
    allAdminExams = await listAllExamsAdmin();
    $("adminAllExamsCountBadge").textContent = String(allAdminExams.length);

    // Cập nhật dropdown lọc theo Gmail GV
    const ownerSel = $("adminExamOwnerFilter");
    const prevOwner = ownerSel.value;
    const owners = [...new Set(allAdminExams.map((e) => (e.owner_email || "(Chưa rõ email)").toLowerCase()))].sort();
    ownerSel.innerHTML = `<option value="all">Tất cả giáo viên (${owners.length})</option>` +
      owners.map((em) => `<option value="${escapeHtml(em)}" ${em === prevOwner ? "selected" : ""}>${escapeHtml(em)}</option>`).join("");

    renderAdminExamsTable();
  } catch (err) {
    $("adminExamsTableBody").innerHTML = `<tr><td colspan="6" class="px-4 py-8 text-center text-rose-600">Lỗi tải danh sách đề toàn hệ thống: ${escapeHtml(err.message || err)}</td></tr>`;
  }
}

function renderAdminExamsTable() {
  const uniqueOwners = new Set(allAdminExams.map((e) => (e.owner_email || "").toLowerCase()).filter(Boolean));
  const openCount = allAdminExams.filter((e) => e.is_open).length;
  const missingCount = allAdminExams.filter((e) => countExamMissingAnswers(e) > 0).length;

  $("adminExamsStats").innerHTML = `
    <div class="p-3.5 rounded-xl bg-indigo-50 border border-indigo-200"><div class="text-[11px] font-bold text-indigo-700">📚 TỔNG SỐ ĐỀ</div><div class="text-2xl font-extrabold text-indigo-800">${allAdminExams.length}</div></div>
    <div class="p-3.5 rounded-xl bg-sky-50 border border-sky-200"><div class="text-[11px] font-bold text-sky-700">👩‍🏫 GIÁO VIÊN ĐÃ TẠO ĐỀ</div><div class="text-2xl font-extrabold text-sky-800">${uniqueOwners.size}</div></div>
    <div class="p-3.5 rounded-xl bg-emerald-50 border border-emerald-200"><div class="text-[11px] font-bold text-emerald-700">🟢 ĐỀ ĐANG MỞ</div><div class="text-2xl font-extrabold text-emerald-800">${openCount}</div></div>
    <div class="p-3.5 rounded-xl bg-amber-50 border border-amber-200"><div class="text-[11px] font-bold text-amber-700">⚠ ĐỀ THIẾU ĐÁP ÁN</div><div class="text-2xl font-extrabold text-amber-800">${missingCount}</div></div>
  `;

  const ownerFilter = $("adminExamOwnerFilter").value;
  const stFilter = $("adminExamStatusFilter").value;
  const kw = ($("adminExamSearchInput").value || "").trim().toLowerCase();

  const filtered = allAdminExams.filter((ex) => {
    const ownerEmail = (ex.owner_email || "(chưa rõ email)").toLowerCase();
    if (ownerFilter !== "all" && ownerEmail !== ownerFilter) return false;
    if (stFilter === "open" && !ex.is_open) return false;
    if (stFilter === "closed" && ex.is_open) return false;
    if (stFilter === "missing" && countExamMissingAnswers(ex) === 0) return false;
    if (kw) {
      const hay = `${ex.title} ${ex.slug} ${ex.owner_email} ${ex.teacher_name}`.toLowerCase();
      if (!hay.includes(kw)) return false;
    }
    return true;
  });

  const tbody = $("adminExamsTableBody");
  if (!filtered.length) {
    tbody.innerHTML = `<tr><td colspan="6" class="px-4 py-10 text-center text-slate-400">Chưa có đề thi nào phù hợp bộ lọc.</td></tr>`;
    return;
  }

  tbody.innerHTML = filtered.map((ex) => {
    const q = ex.questions || { part1: [], part2: [], part3: [] };
    const n1 = q.part1?.length || 0;
    const n2 = q.part2?.length || 0;
    const n3 = q.part3?.length || 0;
    const total = n1 + n2 + n3;
    const imgCount = Object.keys(ex.image_urls || {}).length;
    const miss = countExamMissingAnswers(ex);
    const createdStr = ex.created_at ? new Date(ex.created_at).toLocaleString("vi-VN") : "—";
    const url = buildExamPublicUrl(ex.slug);

    return `
      <tr class="hover:bg-slate-50">
        <td class="px-4 py-3">
          <div class="font-extrabold text-slate-900">${escapeHtml(ex.title)}</div>
          <div class="text-[11px] font-mono text-slate-400">${escapeHtml(ex.slug)}</div>
        </td>
        <td class="px-4 py-3">
          <div class="font-mono text-xs font-bold text-indigo-700">${escapeHtml(ex.owner_email || "—")}</div>
          <div class="text-[11px] text-slate-500">${escapeHtml(ex.teacher_name || "")}</div>
        </td>
        <td class="px-4 py-3 text-xs">
          <div class="font-semibold text-slate-700">${total} câu (4PA: ${n1} • Đ/S: ${n2} • TLN: ${n3}) • ${imgCount} ảnh</div>
          <div class="mt-0.5 ${miss ? "text-amber-700 font-bold" : "text-emerald-700 font-semibold"}">
            ${miss ? `⚠ Thiếu đáp án: ${miss} câu` : "✔ Đủ đáp án 100%"}
          </div>
        </td>
        <td class="px-4 py-3 text-xs text-slate-500 whitespace-nowrap">${createdStr}</td>
        <td class="px-4 py-3">
          <span class="px-2.5 py-0.5 rounded-full text-xs font-bold ${ex.is_open ? "bg-emerald-100 text-emerald-700" : "bg-rose-100 text-rose-700"}">
            ${ex.is_open ? "🟢 Đang mở" : "🔴 Đã khóa"}
          </span>
        </td>
        <td class="px-4 py-3 text-right whitespace-nowrap space-x-1">
          <button data-aex="inspect" data-id="${ex.id}" class="aex-act px-2.5 py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-bold">👁 Kiểm tra đề</button>
          <button data-aex="docx" data-id="${ex.id}" class="aex-act px-2.5 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-700 text-white text-xs font-bold">📄 Word</button>
          <a href="${escapeHtml(url)}" target="_blank" class="inline-block px-2.5 py-1.5 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-bold">🌐 Link thi</a>
          <button data-aex="scores" data-id="${ex.id}" class="aex-act px-2.5 py-1.5 rounded-lg bg-sky-50 hover:bg-sky-100 text-sky-700 text-xs font-bold">📡 Điểm</button>
          <button data-aex="toggle" data-id="${ex.id}" data-open="${ex.is_open}" class="aex-act px-2.5 py-1.5 rounded-lg border border-slate-200 text-xs font-bold hover:bg-slate-50">${ex.is_open ? "🔒 Khóa" : "🔓 Mở"}</button>
          <button data-aex="delete" data-id="${ex.id}" class="aex-act px-2 py-1.5 rounded-lg border border-rose-200 text-rose-600 hover:bg-rose-50 text-xs font-bold">🗑</button>
        </td>
      </tr>
    `;
  }).join("");

  tbody.querySelectorAll(".aex-act").forEach((btn) => {
    btn.addEventListener("click", async () => {
      const act = btn.dataset.aex;
      const ex = allAdminExams.find((x) => x.id === btn.dataset.id);
      if (!ex) return;
      try {
        if (act === "inspect") {
          openInspectExamModal(ex);
        } else if (act === "docx") {
          const orig = btn.textContent;
          btn.disabled = true;
          btn.textContent = "⏳...";
          try {
            await exportExamToDocx(ex, { includeAnswers: true, includeSolutions: true, mathMode: "omml" });
          } finally {
            btn.disabled = false;
            btn.textContent = orig;
          }
        } else if (act === "scores") {
          await openScoresModal(ex);
        } else if (act === "toggle") {
          await toggleExamOpen(ex.id, !ex.is_open);
          await Promise.all([refreshAdminExamsList(), refreshExamsList()]);
        } else if (act === "delete") {
          if (!confirm(`Xóa vĩnh viễn đề "${ex.title}" của giáo viên ${ex.owner_email || ""}?`)) return;
          await deleteExam(ex.id);
          await Promise.all([refreshAdminExamsList(), refreshExamsList()]);
        }
      } catch (err) {
        alert("Lỗi thao tác đề thi: " + (err.message || err));
      }
    });
  });
}

function openInspectExamModal(exam) {
  inspectingExam = exam;
  inspectFilter = "all";
  const q = exam.questions || { part1: [], part2: [], part3: [] };
  const total = (q.part1?.length || 0) + (q.part2?.length || 0) + (q.part3?.length || 0);
  const miss = countExamMissingAnswers(exam);
  const st = exam.settings || {};

  $("inspectExamTitle").textContent = `👁 Kiểm tra đề: ${exam.title}`;
  $("inspectExamMeta").textContent =
    `GV: ${exam.owner_email || "—"} (${exam.teacher_name || "Chưa ghi tên"}) • ${total} câu • ${st.timeLimitMin || 90} phút • ${miss ? `⚠ Thiếu đáp án: ${miss} câu` : "✔ Đủ đáp án 100%"}`;
  $("inspectExamOpenLink").href = buildExamPublicUrl(exam.slug);

  document.querySelectorAll(".inspect-filter").forEach((b) => {
    b.className = b.dataset.ifilter === "all"
      ? "inspect-filter px-3 py-1 rounded-lg bg-indigo-600 text-white font-bold"
      : b.dataset.ifilter === "missing"
        ? "inspect-filter px-3 py-1 rounded-lg bg-amber-50 text-amber-800 border border-amber-200 font-bold"
        : "inspect-filter px-3 py-1 rounded-lg bg-slate-100 text-slate-700 font-bold";
  });

  renderInspectExamBody();
  $("inspectExamModal").classList.remove("hidden");
}

function renderInspectExamBody() {
  if (!inspectingExam) return;
  const q = inspectingExam.questions || { part1: [], part2: [], part3: [] };
  const imgMap = inspectingExam.image_urls || {};
  const getImg = (code) => (code && imgMap[code] ? imgMap[code] : "");

  const cards = [];

  if (inspectFilter === "all" || inspectFilter === "1" || inspectFilter === "missing") {
    (q.part1 || []).forEach((item) => {
      if (inspectFilter === "missing" && item.answer) return;
      const imgSrc = getImg(item.image);
      cards.push(`
        <div class="bg-white rounded-2xl border ${item.answer ? "border-slate-200" : "border-amber-300 bg-amber-50/40"} p-4 shadow-sm">
          <div class="flex items-center gap-2 mb-2">
            <span class="px-2.5 py-0.5 rounded-full bg-indigo-100 text-indigo-700 text-xs font-extrabold">${escapeHtml(item.maCau)} (Phần I)</span>
            <span class="px-2.5 py-0.5 rounded-full ${item.answer ? "bg-emerald-100 text-emerald-700" : "bg-amber-100 text-amber-800"} text-xs font-bold">
              Đáp án: ${escapeHtml(item.answer || "Chưa có")}
            </span>
          </div>
          <div class="text-sm leading-relaxed mb-2">${escapeHtml(item.noiDung).replace(/\n/g, "<br/>")}</div>
          ${imgSrc ? `<img src="${imgSrc}" class="max-h-56 mx-auto my-2 rounded-lg border border-slate-200" />` : ""}
          <div class="grid grid-cols-1 sm:grid-cols-2 gap-1.5 text-sm">
            ${["A", "B", "C", "D"].map((k) => `
              <div class="px-2.5 py-1.5 rounded-lg ${item.answer === k ? "bg-emerald-50 border border-emerald-300 font-semibold" : "bg-slate-50"}">
                <b>${k}.</b> ${escapeHtml((item.choices || {})[k] || "")}
              </div>`).join("")}
          </div>
          ${item.solution ? `<div class="mt-2 p-2.5 rounded-lg bg-emerald-50/60 border-l-4 border-emerald-500 text-xs"><b>Lời giải:</b> ${escapeHtml(item.solution).replace(/\n/g, "<br/>")}</div>` : ""}
        </div>
      `);
    });
  }

  if (inspectFilter === "all" || inspectFilter === "2" || inspectFilter === "missing") {
    (q.part2 || []).forEach((item) => {
      const ans = item.answers || {};
      const seq = `${ans.a || "?"}${ans.b || "?"}${ans.c || "?"}${ans.d || "?"}`;
      if (inspectFilter === "missing" && !seq.includes("?")) return;
      const imgSrc = getImg(item.image);
      cards.push(`
        <div class="bg-white rounded-2xl border ${seq.includes("?") ? "border-amber-300 bg-amber-50/40" : "border-slate-200"} p-4 shadow-sm">
          <div class="flex items-center gap-2 mb-2">
            <span class="px-2.5 py-0.5 rounded-full bg-purple-100 text-purple-700 text-xs font-extrabold">${escapeHtml(item.maCau)} (Phần II)</span>
            <span class="px-2.5 py-0.5 rounded-full bg-slate-100 text-slate-700 text-xs font-bold">Đáp án: ${seq}</span>
          </div>
          <div class="text-sm leading-relaxed mb-2">${escapeHtml(item.noiDungChung).replace(/\n/g, "<br/>")}</div>
          ${imgSrc ? `<img src="${imgSrc}" class="max-h-56 mx-auto my-2 rounded-lg border border-slate-200" />` : ""}
          <div class="space-y-1 text-sm">
            ${["a", "b", "c", "d"].map((k) => `
              <div class="flex justify-between items-start gap-2 px-2.5 py-1.5 rounded-lg bg-slate-50">
                <div><b>${k})</b> ${escapeHtml((item.y || {})[k] || "")}</div>
                <span class="px-2 py-0.5 rounded text-xs font-bold ${ans[k] === "Đ" ? "bg-emerald-100 text-emerald-700" : ans[k] === "S" ? "bg-rose-100 text-rose-700" : "bg-amber-100 text-amber-800"}">${ans[k] || "?"}</span>
              </div>`).join("")}
          </div>
          ${item.solution ? `<div class="mt-2 p-2.5 rounded-lg bg-emerald-50/60 border-l-4 border-emerald-500 text-xs"><b>Lời giải:</b> ${escapeHtml(item.solution).replace(/\n/g, "<br/>")}</div>` : ""}
        </div>
      `);
    });
  }

  if (inspectFilter === "all" || inspectFilter === "3" || inspectFilter === "missing") {
    (q.part3 || []).forEach((item) => {
      if (inspectFilter === "missing" && item.answer) return;
      const imgSrc = getImg(item.image);
      cards.push(`
        <div class="bg-white rounded-2xl border ${item.answer ? "border-slate-200" : "border-amber-300 bg-amber-50/40"} p-4 shadow-sm">
          <div class="flex items-center gap-2 mb-2">
            <span class="px-2.5 py-0.5 rounded-full bg-rose-100 text-rose-700 text-xs font-extrabold">${escapeHtml(item.maCau)} (Phần III)</span>
            <span class="px-2.5 py-0.5 rounded-full ${item.answer ? "bg-emerald-100 text-emerald-700" : "bg-amber-100 text-amber-800"} text-xs font-bold">
              Đáp số: ${escapeHtml(item.answer || "Chưa có")}
            </span>
          </div>
          <div class="text-sm leading-relaxed">${escapeHtml(item.noiDung).replace(/\n/g, "<br/>")}</div>
          ${imgSrc ? `<img src="${imgSrc}" class="max-h-56 mx-auto my-2 rounded-lg border border-slate-200" />` : ""}
          ${item.solution ? `<div class="mt-2 p-2.5 rounded-lg bg-emerald-50/60 border-l-4 border-emerald-500 text-xs"><b>Lời giải:</b> ${escapeHtml(item.solution).replace(/\n/g, "<br/>")}</div>` : ""}
        </div>
      `);
    });
  }

  $("inspectExamCountInfo").textContent = `Đang hiển thị ${cards.length} câu`;
  $("inspectExamBody").innerHTML = cards.length
    ? cards.join("")
    : `<div class="text-center py-12 text-slate-400 text-sm">${inspectFilter === "missing" ? "🎉 Đề thi này đã đủ đáp án 100%, không có câu nào thiếu!" : "Không có câu hỏi nào ở phần này."}</div>`;
  renderMathJax();
}

boot();
