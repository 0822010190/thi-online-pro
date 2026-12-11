import {
  countStudentAttempts,
  finalizeSubmission,
  getEffectiveAttempts,
  getExamBySlug,
  heartbeatSubmission,
  listMyStudents,
  sendViolationEmailViaEdge,
  startSubmission,
} from "./storageService.js";

const $ = (id) => document.getElementById(id);

let exam = null;
let renderQuestions = { part1: [], part2: [], part3: [] };
let currentInfo = null;
let currentSubmissionId = null;
let isAdmin = false;
let timeLimitSec = 90 * 60;
let remaining = 90 * 60;
let timerId = null;
let heartbeatId = null;
let submitted = false;
let examLocked = false;
let tabChangeCount = 0;
let pendingWarnMsg = "";
let violationReported = false;

function escapeHtml(s) {
  return String(s || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function normStr(s) {
  return String(s || "").trim().toLowerCase().replace(/\s+/g, " ");
}

function shuffleArray(arr) {
  for (let i = arr.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [arr[i], arr[j]] = [arr[j], arr[i]];
  }
  return arr;
}

function formatTextForHtml(raw) {
  if (!raw) return "";
  let t = String(raw).replace(/#ne/g, "\\ne");
  return escapeHtml(t).replace(/\n/g, "<br/>");
}

function resolveImageUrl(code) {
  if (!code || !exam?.image_urls) return "";
  return exam.image_urls[code] || (code.startsWith("http") || code.startsWith("data:") ? code : "");
}

function getExamSlugFromUrl() {
  const params = new URLSearchParams(window.location.search);
  const byQuery = params.get("id");
  if (byQuery) return byQuery.trim();
  const m = window.location.pathname.match(/\/thi\/([^/]+)/);
  return m ? decodeURIComponent(m[1]) : "";
}

function showBlockedNotice(msg) {
  $("loading").style.display = "none";
  $("studentInfoBox").style.display = "none";
  $("noticeBox").style.display = "block";
  $("noticeBox").innerHTML = `<div id="result" style="display:block;background:#fff7ed;border-color:#fdba74;"><h3>Thông báo</h3><p>${escapeHtml(msg)}</p></div>`;
}

function formatTimeDisplay(sec) {
  sec = Math.max(0, Math.floor(sec || 0));
  return `${Math.floor(sec / 60)} phút ${sec % 60} giây`;
}

function updateTimerDisplay() {
  const m = Math.floor(remaining / 60);
  const s = remaining % 60;
  const el = $("timer");
  el.textContent = `${m < 10 ? "0" + m : m}:${s < 10 ? "0" + s : s}`;
  if (remaining <= 10 && remaining > 0) {
    el.classList.add("timer-danger");
    try { $("tickSound").currentTime = 0; $("tickSound").play().catch(() => {}); } catch {}
  } else {
    el.classList.remove("timer-danger");
  }
}

function countAnsweredQuestions() {
  let cnt = 0;
  renderQuestions.part1.forEach((q) => {
    if (document.querySelector(`input[name="p1_${q.maCau}"]:checked`)) cnt++;
  });
  renderQuestions.part2.forEach((q) => {
    const anyChecked = ["a", "b", "c", "d"].some((l) =>
      document.querySelector(`input[name="p2_${q.maCau}_${l}"]:checked`)
    );
    if (anyChecked) cnt++;
  });
  renderQuestions.part3.forEach((q) => {
    const el = document.querySelector(`input[name="p3_${q.maCau}"]`);
    if (el && el.value.trim() !== "") cnt++;
  });
  return cnt;
}

function sendWebhookNotice(text) {
  const url = (exam?.settings?.notifyWebhookUrl || "").trim();
  if (!url || !url.startsWith("http")) return;
  try {
    // Tương thích cả Google Chat ({text}), Discord ({content}), và webhook phổ thông
    fetch(url, {
      method: "POST",
      mode: "no-cors",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ text, content: text }),
    }).catch(() => {});
  } catch {}
}

function lockExam(reason) {
  if (examLocked) return;
  examLocked = true;
  if (timerId) clearInterval(timerId);
  if (heartbeatId) clearInterval(heartbeatId);
  document.querySelectorAll("#quiz input, #submitBtn").forEach((el) => (el.disabled = true));
  if (reason) alert(reason);
}

function startTimer() {
  remaining = timeLimitSec;
  $("timerBoxTop").style.display = "inline-block";
  updateTimerDisplay();
  if (timerId) clearInterval(timerId);
  timerId = setInterval(() => {
    if (remaining > 0) {
      remaining--;
      updateTimerDisplay();
      if (remaining === 0) {
        clearInterval(timerId);
        handleSubmit({ isTrusted: true }, true);
      }
    }
  }, 1000);
}

async function boot() {
  const slug = getExamSlugFromUrl();
  if (!slug) {
    showBlockedNotice("Đường link bài thi không hợp lệ (thiếu mã đề).");
    return;
  }

  exam = await getExamBySlug(slug);
  if (!exam) {
    showBlockedNotice("Không tìm thấy đề thi này (hoặc đề đã bị giáo viên xóa).");
    return;
  }

  $("exam-title-line1").textContent = exam.title || "BÀI KIỂM TRA TRẮC NGHIỆM";
  $("exam-title-line2").textContent = exam.teacher_name || "";
  document.title = exam.title || "Bài kiểm tra trắc nghiệm";

  const st = exam.settings || {};
  timeLimitSec = Math.max(1, Number(st.timeLimitMin) || 90) * 60;

  if (exam.is_open === false) {
    showBlockedNotice("⛔ Bài kiểm tra hiện đang bị giáo viên tạm khóa.");
    return;
  }

  const now = new Date();
  if (st.startTime && now < new Date(st.startTime)) {
    showBlockedNotice(`⏳ Chưa đến giờ làm bài. Đề sẽ mở lúc: ${new Date(st.startTime).toLocaleString("vi-VN")}`);
    return;
  }
  if (st.endTime && now > new Date(st.endTime)) {
    showBlockedNotice("⛔ Đã hết thời gian làm bài. Link làm bài đã được khóa.");
    return;
  }

  $("loading").textContent = 'Đề đã sẵn sàng. Hãy điền thông tin và bấm "BẮT ĐẦU LÀM BÀI".';
  $("studentInfoBox").style.display = "block";
  $("startBtn").addEventListener("click", handleStart);
  $("submitBtn").addEventListener("click", (e) => handleSubmit(e, false));
  wireAntiCheat();
}

async function handleStart() {
  const hoTen = $("hoTen").value.trim();
  const lop = $("lop").value.trim();
  const maHS = $("maHS").value.trim();
  if (!hoTen || !lop || !maHS) {
    alert("Vui lòng nhập đầy đủ Họ tên, Lớp và Mã HS.");
    return;
  }

  const st = exam.settings || {};
  isAdmin =
    normStr(hoTen) === normStr(st.adminHoTen || "100") &&
    normStr(lop) === normStr(st.adminLop || "200") &&
    normStr(maHS) === normStr(st.adminMaHS || "GV");

  const btn = $("startBtn");
  btn.disabled = true;
  btn.textContent = "Đang kiểm tra...";

  try {
    // Tải lại cấu hình đề mới nhất từ server để áp dụng ngay khi GV vừa mở khóa hoặc reset lượt cho HS
    const freshExam = await getExamBySlug(exam.slug);
    if (freshExam) exam = freshExam;
    const latestSt = exam.settings || {};

    if (!isAdmin) {
      if (!exam.is_open) {
        alert("⛔ Đề thi này hiện đang bị giáo viên tạm khóa.");
        btn.disabled = false;
        btn.textContent = "BẮT ĐẦU LÀM BÀI";
        return;
      }

      if (latestSt.requireStudentList) {
        const roster = await listMyStudents(exam.owner_id);
        const matched = roster.some(
          (r) => normStr(r.ho_ten) === normStr(hoTen) && normStr(r.lop) === normStr(lop) && normStr(r.ma_hs) === normStr(maHS)
        );
        if (!matched) {
          alert("Thông tin không khớp với Danh sách học sinh của giáo viên. Vui lòng kiểm tra lại Họ tên, Lớp, Mã HS.");
          btn.disabled = false;
          btn.textContent = "BẮT ĐẦU LÀM BÀI";
          return;
        }
      }

      const maxAttempts = Number(latestSt.maxAttempts) || 0;
      if (maxAttempts > 0) {
        const actualUsed = await countStudentAttempts(exam.id, hoTen, lop, maHS);
        const effectiveUsed = getEffectiveAttempts(exam, actualUsed, hoTen, lop, maHS);
        if (effectiveUsed >= maxAttempts) {
          alert(`Bạn đã dùng hết ${effectiveUsed}/${maxAttempts} lần làm bài${actualUsed !== effectiveUsed ? ` (tổng lịch sử: ${actualUsed} lần)` : ""}. Vui lòng liên hệ giáo viên nếu cần mở thêm lượt.`);
          btn.disabled = false;
          btn.textContent = "BẮT ĐẦU LÀM BÀI";
          return;
        }
      }

      // Kiểm tra lịch thi RIÊNG theo từng lớp (nếu giáo viên có thiết lập)
      const schedules = Array.isArray(latestSt.classSchedules) ? latestSt.classSchedules : [];
      const clsRule = schedules.find((sc) => normStr(sc.lop) === normStr(lop));
      if (clsRule) {
        const now = new Date();
        if (clsRule.startTime && now < new Date(clsRule.startTime)) {
          alert(`⏳ Chưa đến giờ làm bài cho lớp ${lop}. Đề sẽ mở lúc: ${new Date(clsRule.startTime).toLocaleString("vi-VN")}`);
          btn.disabled = false;
          btn.textContent = "BẮT ĐẦU LÀM BÀI";
          return;
        }
        if (clsRule.endTime && now > new Date(clsRule.endTime)) {
          alert(`⛔ Đã hết thời gian làm bài cho lớp ${lop}. Vui lòng liên hệ giáo viên.`);
          btn.disabled = false;
          btn.textContent = "BẮT ĐẦU LÀM BÀI";
          return;
        }
      }
    }

    currentInfo = { hoTen, lop, maHS };
    const qSrc = exam.questions || { part1: [], part2: [], part3: [] };
    renderQuestions = {
      part1: [...(qSrc.part1 || [])],
      part2: [...(qSrc.part2 || [])],
      part3: [...(qSrc.part3 || [])],
    };

    const doShuffle = st.shuffle !== false && !isAdmin;
    if (doShuffle) {
      shuffleArray(renderQuestions.part1);
      shuffleArray(renderQuestions.part2);
      shuffleArray(renderQuestions.part3);
    }

    const totalQ = renderQuestions.part1.length + renderQuestions.part2.length + renderQuestions.part3.length;
    if (!isAdmin) {
      currentSubmissionId = await startSubmission(exam, currentInfo, totalQ);
      if (heartbeatId) clearInterval(heartbeatId);
      heartbeatId = setInterval(() => {
        if (!submitted && currentSubmissionId) {
          heartbeatSubmission(currentSubmissionId, countAnsweredQuestions(), totalQ).catch(() => {});
        }
      }, 15000);
    }

    $("hoTen").disabled = true;
    $("lop").disabled = true;
    $("maHS").disabled = true;
    btn.textContent = isAdmin ? "CHẾ ĐỘ ADMIN TEST" : "ĐANG LÀM BÀI";
    $("loading").style.display = "none";
    $("quiz").style.display = "block";

    renderQuiz(doShuffle);
    if (window.MathJax && MathJax.typesetPromise) {
      await MathJax.typesetPromise();
    }
    startTimer();
    window.scrollTo({ top: $("quiz").offsetTop - 10, behavior: "smooth" });
  } catch (err) {
    alert("Lỗi bắt đầu làm bài: " + (err.message || err));
    btn.disabled = false;
    btn.textContent = "BẮT ĐẦU LÀM BÀI";
  }
}

function getScoringConfig() {
  const sc = exam?.settings?.scoring || {};
  const p1 = Number(sc.p1PerQ);
  const p2 = Number(sc.p2PerQ);
  const p3 = Number(sc.p3PerQ);
  return {
    p1PerQ: Number.isFinite(p1) && p1 >= 0 ? p1 : 0.25,
    p2PerQ: Number.isFinite(p2) && p2 >= 0 ? p2 : 1.0,
    p3PerQ: Number.isFinite(p3) && p3 >= 0 ? p3 : 0.5,
    scaleTo10: Boolean(sc.scaleTo10),
  };
}

function fmtPt(v) {
  return String(Math.round(v * 1000) / 1000).replace(".", ",");
}

function renderQuiz(doShuffle) {
  const sc = getScoringConfig();
  const scaleTag = sc.scaleTo10 ? " — tự quy đổi thang 10" : "";
  $("sec1Wrap").style.display = renderQuestions.part1.length ? "block" : "none";
  $("sec2Wrap").style.display = renderQuestions.part2.length ? "block" : "none";
  $("sec3Wrap").style.display = renderQuestions.part3.length ? "block" : "none";
  $("sec1Title").textContent = `PHẦN 1. Trắc nghiệm 4 lựa chọn A, B, C, D (mỗi câu ${fmtPt(sc.p1PerQ)} điểm${scaleTag})`;
  $("sec2Title").textContent = `PHẦN 2. Trắc nghiệm Đúng/Sai (tối đa ${fmtPt(sc.p2PerQ)} điểm/câu${scaleTag})`;
  $("sec3Title").textContent = `PHẦN 3. Trả lời ngắn (mỗi câu ${fmtPt(sc.p3PerQ)} điểm${scaleTag})`;

  // Phần 1
  $("part1").innerHTML = renderQuestions.part1.map((q, idx) => {
    const keys = doShuffle ? shuffleArray(["A", "B", "C", "D"]) : ["A", "B", "C", "D"];
    const maxLen = Math.max(...["A", "B", "C", "D"].map((k) => String(q.choices?.[k] || "").length));
    const layoutClass = maxLen <= 25 ? "layout-4cols" : maxLen <= 80 ? "layout-2cols" : "layout-1col";
    const imgUrl = resolveImageUrl(q.image);
    return `
      <div class="question-card" data-part="1" data-macau="${escapeHtml(q.maCau)}">
        <div class="q-left-strip"></div>
        <div class="q-main">
          <div class="q-header">
            <span class="q-number-pill">Câu ${idx + 1}.</span>
            <div class="q-text">${formatTextForHtml(q.noiDung)}</div>
          </div>
          ${imgUrl ? `<div class="q-image"><img src="${imgUrl}" alt="Hình câu hỏi" /></div>` : ""}
          <div class="q-choices ${layoutClass}">
            ${keys.map((origKey, dispIdx) => `
              <label>
                <span class="choice-left">
                  <input type="radio" name="p1_${escapeHtml(q.maCau)}" value="${origKey}" />
                  <strong>${String.fromCharCode(65 + dispIdx)}.</strong>
                </span>
                <span class="choice-text">${formatTextForHtml(q.choices?.[origKey] || "")}</span>
              </label>`).join("")}
          </div>
        </div>
      </div>`;
  }).join("");

  // Phần 2
  $("part2").innerHTML = renderQuestions.part2.map((q, idx) => {
    const imgUrl = resolveImageUrl(q.image);
    return `
      <div class="question-card" data-part="2" data-macau="${escapeHtml(q.maCau)}">
        <div class="q-left-strip"></div>
        <div class="q-main">
          <div class="q-header">
            <span class="q-number-pill">Câu ${idx + 1}.</span>
            <div class="q-text">${formatTextForHtml(q.noiDungChung)}</div>
          </div>
          ${imgUrl ? `<div class="q-image"><img src="${imgUrl}" alt="Hình câu hỏi" /></div>` : ""}
          <table class="ds-table">
            <thead><tr><th>Ý</th><th>Nội dung</th><th>Đúng</th><th>Sai</th></tr></thead>
            <tbody>
              ${["a", "b", "c", "d"].map((k) => `
                <tr>
                  <td class="ds-center"><strong>${k})</strong></td>
                  <td>${formatTextForHtml(q.y?.[k] || "")}</td>
                  <td class="ds-center"><label class="ds-choice"><input type="radio" name="p2_${escapeHtml(q.maCau)}_${k}" value="Đ" /></label></td>
                  <td class="ds-center"><label class="ds-choice"><input type="radio" name="p2_${escapeHtml(q.maCau)}_${k}" value="S" /></label></td>
                </tr>`).join("")}
            </tbody>
          </table>
        </div>
      </div>`;
  }).join("");

  // Phần 3
  $("part3").innerHTML = renderQuestions.part3.map((q, idx) => {
    const imgUrl = resolveImageUrl(q.image);
    return `
      <div class="question-card" data-part="3" data-macau="${escapeHtml(q.maCau)}">
        <div class="q-left-strip"></div>
        <div class="q-main">
          <div class="q-header">
            <span class="q-number-pill">Câu ${idx + 1}.</span>
            <div class="q-text">${formatTextForHtml(q.noiDung)}</div>
          </div>
          ${imgUrl ? `<div class="q-image"><img src="${imgUrl}" alt="Hình câu hỏi" /></div>` : ""}
          <input type="text" class="short-answer-input" name="p3_${escapeHtml(q.maCau)}" placeholder="Ghi đáp án..." autocomplete="off" />
        </div>
      </div>`;
  }).join("");
}

function gradeLocally() {
  const sc = getScoringConfig();
  let s1 = 0, s2 = 0, s3 = 0;
  const detailLines = [];

  if (renderQuestions.part1.length) {
    detailLines.push("PHẦN 1: Trắc nghiệm 4 lựa chọn");
    renderQuestions.part1.forEach((q, idx) => {
      const checked = document.querySelector(`input[name="p1_${q.maCau}"]:checked`);
      const stu = checked ? checked.value : "";
      const cor = (q.answer || "").trim();
      const ok = Boolean(stu && stu === cor);
      if (ok) s1 += sc.p1PerQ;
      detailLines.push(`P1_${idx + 1} [${q.maCau}]: ${stu || "(bỏ trống)"} - ${ok ? "ĐÚNG" : `SAI (Đáp án: ${cor})`}`);
    });
    detailLines.push("");
  }

  if (renderQuestions.part2.length) {
    detailLines.push("PHẦN 2: Trắc nghiệm Đúng/Sai");
    const ratioMap = [0, 0.1, 0.25, 0.5, 1.0];
    renderQuestions.part2.forEach((q, idx) => {
      let correctCount = 0;
      const stuPat = [], corPat = [];
      ["a", "b", "c", "d"].forEach((l) => {
        const r = document.querySelector(`input[name="p2_${q.maCau}_${l}"]:checked`);
        const sv = r ? r.value : "";
        const cv = (q.answers?.[l] || "").trim();
        if (sv && sv === cv) correctCount++;
        stuPat.push(sv || "-");
        corPat.push(cv || "-");
      });
      s2 += (ratioMap[correctCount] || 0) * sc.p2PerQ;
      const fullOk = correctCount === 4;
      detailLines.push(`P2_${idx + 1} [${q.maCau}]: ${stuPat.join("")} - ${fullOk ? "ĐÚNG" : `SAI (Đáp án: ${corPat.join("")})`}`);
    });
    detailLines.push("");
  }

  if (renderQuestions.part3.length) {
    detailLines.push("PHẦN 3: Trả lời ngắn");
    renderQuestions.part3.forEach((q, idx) => {
      const el = document.querySelector(`input[name="p3_${q.maCau}"]`);
      const stu = el ? el.value.trim() : "";
      const cor = String(q.answer ?? "").trim();
      const stuN = stu.replace(",", ".");
      const corN = cor.replace(",", ".");
      let ok = false;
      if (stuN && corN) {
        const a = parseFloat(stuN), b = parseFloat(corN);
        ok = (!Number.isNaN(a) && !Number.isNaN(b)) ? Math.abs(a - b) < 1e-9 : stuN === corN;
      }
      if (ok) s3 += sc.p3PerQ;
      detailLines.push(`P3_${idx + 1} [${q.maCau}]: ${stu || "(bỏ trống)"} - ${ok ? "ĐÚNG" : `SAI (Đáp án: ${cor})`}`);
    });
  }

  const round2 = (v) => Math.round(v * 100) / 100;
  const rawTotal = s1 + s2 + s3;
  const rawMax =
    renderQuestions.part1.length * sc.p1PerQ +
    renderQuestions.part2.length * sc.p2PerQ +
    renderQuestions.part3.length * sc.p3PerQ;

  if (sc.scaleTo10 && rawMax > 0) {
    const factor = 10 / rawMax;
    const p1 = round2(s1 * factor);
    const p2 = round2(s2 * factor);
    const p3 = round2(s3 * factor);
    const total = round2(rawTotal * factor);
    return {
      p1, p2, p3, total,
      maxTotal: 10,
      scaledFrom: { rawTotal: round2(rawTotal), rawMax: round2(rawMax) },
      detailText: detailLines.join("\n"),
    };
  }

  return {
    p1: round2(s1),
    p2: round2(s2),
    p3: round2(s3),
    total: round2(rawTotal),
    maxTotal: round2(rawMax) || 10,
    scaledFrom: null,
    detailText: detailLines.join("\n"),
  };
}

async function handleSubmit(evt, isAutoTimeout) {
  if (!isAutoTimeout && (!evt || !evt.isTrusted)) return;
  if (submitted) return;
  submitted = true;

  const elapsed = Math.max(0, timeLimitSec - remaining);
  const timeDisplay = formatTimeDisplay(elapsed);
  lockExam(isAutoTimeout ? "Đã hết thời gian làm bài! Hệ thống tự động nộp bài." : "");

  const graded = gradeLocally();
  if (!isAdmin) {
    try {
      await finalizeSubmission(currentSubmissionId, exam, currentInfo, {
        ...graded,
        status: "Bình thường",
        timeDisplay,
      });
    } catch (err) {
      alert("Đã chấm điểm nhưng lỗi lưu lên máy chủ: " + (err.message || err));
    }
  }

  const div = $("result");
  div.style.display = "block";
  div.innerHTML = `
    <h3>Kết quả bài làm ${isAdmin ? "(Chế độ Admin test - không lưu điểm)" : ""}</h3>
    <p>
      <strong>Họ và tên:</strong> ${escapeHtml(currentInfo.hoTen)}<br/>
      <strong>Lớp:</strong> ${escapeHtml(currentInfo.lop)} &nbsp;|&nbsp; <strong>Mã HS:</strong> ${escapeHtml(currentInfo.maHS)}<br/>
      <strong>Thời gian làm bài:</strong> ${timeDisplay}
    </p>
    <hr style="border:0;border-top:1px solid #ccc;margin:12px 0;" />
    <p>Phần 1: <strong>${graded.p1.toFixed(2)}</strong> &nbsp;•&nbsp; Phần 2: <strong>${graded.p2.toFixed(2)}</strong> &nbsp;•&nbsp; Phần 3: <strong>${graded.p3.toFixed(2)}</strong></p>
    <p><span class="total-score">Tổng điểm: ${graded.total.toFixed(2)} / ${graded.maxTotal.toFixed(2)}</span>
      ${graded.scaledFrom && graded.scaledFrom.rawMax !== 10 ? `<br/><span style="font-size:15px;color:#475569;">(Đã quy đổi từ điểm gốc ${graded.scaledFrom.rawTotal.toFixed(2)} / ${graded.scaledFrom.rawMax.toFixed(2)} về thang 10)</span>` : ""}
    </p>
  `;

  const threshold = (Number(exam.settings?.showSolutionThreshold) || 85) / 100;
  if (isAdmin || graded.total / graded.maxTotal >= threshold) {
    const btn = document.createElement("button");
    btn.textContent = "Hiện lời giải chi tiết";
    btn.style.cssText = "margin-top:10px;padding:9px 20px;font-size:16px;border-radius:999px;border:none;cursor:pointer;background:#43a047;color:#fff;font-weight:700;";
    btn.onclick = () => {
      showSolutions();
      btn.disabled = true;
      btn.textContent = "Đã hiện lời giải";
      btn.style.opacity = ".7";
    };
    div.appendChild(btn);
  }
  window.scrollTo({ top: div.offsetTop - 20, behavior: "smooth" });
}

function renderSolHtml(solText) {
  if (!solText) return "";
  return String(solText).split("\n").map((line) => {
    const m = line.match(/\[\[IMG:\s*([^\]]+)\]\]/i);
    if (m) {
      const src = resolveImageUrl(m[1].trim());
      if (src) return `<img class="sol-img" src="${src}" alt="Ảnh lời giải" />`;
    }
    return `<div>${formatTextForHtml(line) || "&nbsp;"}</div>`;
  }).join("");
}

function showSolutions() {
  const appendSol = (part, maCau, sol, ansLabel) => {
    const card = document.querySelector(`.question-card[data-part="${part}"][data-macau="${maCau}"] .q-main`);
    if (!card || card.querySelector(".solution-block")) return;
    const div = document.createElement("div");
    div.className = "solution-block";
    div.innerHTML = `<div class="solution-title">Lời giải</div>${renderSolHtml(sol)}<div class="solution-answer">Đáp án: ${escapeHtml(ansLabel)}</div>`;
    card.appendChild(div);
  };
  renderQuestions.part1.forEach((q) => appendSol(1, q.maCau, q.solution, q.answer || ""));
  renderQuestions.part2.forEach((q) => appendSol(2, q.maCau, q.solution, `${q.answers?.a || ""}${q.answers?.b || ""}${q.answers?.c || ""}${q.answers?.d || ""}`));
  renderQuestions.part3.forEach((q) => appendSol(3, q.maCau, q.solution, q.answer || ""));
  if (window.MathJax && MathJax.typesetPromise) MathJax.typesetPromise();
}

function showInPageCheatWarning(count) {
  let banner = $("cheatWarnBanner");
  if (!banner) {
    banner = document.createElement("div");
    banner.id = "cheatWarnBanner";
    banner.style.cssText =
      "position:sticky;top:76px;z-index:998;margin:0 0 14px;padding:12px 16px;border-radius:12px;background:#fef2f2;border:2px solid #ef4444;color:#b91c1c;font-weight:700;font-size:17px;text-align:center;box-shadow:0 4px 12px rgba(239,68,68,.2);";
    const quizEl = $("quiz");
    quizEl.insertBefore(banner, quizEl.firstChild);
  }
  banner.textContent = `⚠ CẢNH BÁO VI PHẠM (${count}/3): Bạn vừa rời khỏi màn hình làm bài! Nếu vi phạm lần 3 bài thi sẽ bị khóa ngay lập tức.`;
}

function wireAntiCheat() {
  async function handleLeaveDetected(sourceReason) {
    if (!exam?.settings?.antiCheat || isAdmin) return;
    if ($("quiz").style.display !== "block" || submitted || violationReported) return;

    tabChangeCount++;
    if (tabChangeCount < 3) {
      showInPageCheatWarning(tabChangeCount);
      pendingWarnMsg = `⚠ Bạn đã rời khỏi màn hình làm bài ${tabChangeCount}/3 lần (${sourceReason}). Rời quá 3 lần sẽ bị khóa bài và báo giáo viên!`;
    } else {
      violationReported = true;
      submitted = true;
      pendingWarnMsg = "";
      lockExam();
      $("quiz").style.display = "none";
      showBlockedNotice("Bài làm đã bị khóa và đánh dấu VI PHẠM vì rời khỏi màn hình làm bài quá 3 lần.");

      const elapsed = Math.max(0, timeLimitSec - remaining);
      const timeStr = formatTimeDisplay(elapsed);
      const reason = "Rời khỏi tab / cửa sổ làm bài quá 3 lần";
      await finalizeSubmission(currentSubmissionId, exam, currentInfo, {
        p1: 0, p2: 0, p3: 0, total: 0, maxTotal: 10,
        status: "Vi phạm",
        timeDisplay: timeStr,
        detailText: `Khóa bài do vi phạm quy chế: ${reason}.`,
      });

      // 1. Gửi Webhook cảnh báo vi phạm tức thì (Google Chat / Discord / Telegram)
      sendWebhookNotice(
        `🚨 CẢNH BÁO VI PHẠM!\n- Đề: ${exam.title}\n- Học sinh: ${currentInfo.hoTen}\n- Lớp: ${currentInfo.lop} | Mã HS: ${currentInfo.maHS}\n- Thời gian làm: ${timeStr}\n- Lý do: ${reason}`
      );

      // 2. Gửi Email cảnh báo vi phạm (ưu tiên mail GV theo lớp -> mail nhận báo vi phạm -> Gmail chủ đề)
      const st = exam.settings || {};
      const clsRule = (st.classSchedules || []).find((sc) => normStr(sc.lop) === normStr(currentInfo.lop));
      const targetEmail = (clsRule && clsRule.teacherEmail) || st.violationEmail || exam.owner_email || "";
      if (targetEmail) {
        sendViolationEmailViaEdge({
          toEmail: targetEmail,
          examTitle: exam.title,
          student: currentInfo,
          reason,
          timeDisplay: timeStr,
        });
      }
    }
  }

  // Bắt chuyển tab / thu nhỏ trình duyệt (hiện alert ngay khi quay lại tab vì Chrome/Cốc Cốc chặn alert ở tab nền)
  document.addEventListener("visibilitychange", () => {
    if (document.hidden) {
      handleLeaveDetected("chuyển tab");
    } else if (pendingWarnMsg) {
      const msg = pendingWarnMsg;
      pendingWarnMsg = "";
      setTimeout(() => alert(msg), 120);
    }
  });

  // Chống chuột phải & phím tắt gian lận khi đang làm bài
  document.addEventListener("contextmenu", (e) => {
    if (exam?.settings?.antiCheat && !isAdmin && $("quiz").style.display === "block" && !submitted) {
      e.preventDefault();
    }
  });
  document.addEventListener("keydown", (e) => {
    if (!exam?.settings?.antiCheat || isAdmin || $("quiz").style.display !== "block" || submitted) return;
    if (e.key === "F12" || e.key === "PrintScreen" || (e.ctrlKey && ["u", "c", "v", "x", "s", "p"].includes(e.key.toLowerCase()))) {
      e.preventDefault();
      alert("🚫 Không được phép sử dụng thao tác này trong khi làm bài!");
    }
  });
}

boot();
