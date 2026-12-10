// Supabase Edge Function gửi Email báo VI PHẠM trực tiếp vào Gmail giáo viên
// Triển khai miễn phí bằng Resend (3.000 email/tháng):
//   supabase secrets set RESEND_API_KEY=re_xxxxxxxxx
//   supabase functions deploy send-violation-email --no-verify-jwt

import { serve } from "https://deno.land/std@0.177.0/http/server.ts";

const corsHeaders = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "authorization, x-client-info, apikey, content-type",
};

serve(async (req) => {
  if (req.method === "OPTIONS") {
    return new Response("ok", { headers: corsHeaders });
  }

  try {
    const apiKey = Deno.env.get("RESEND_API_KEY");
    if (!apiKey) {
      return new Response(JSON.stringify({ ok: false, error: "Missing RESEND_API_KEY" }), {
        status: 500,
        headers: { ...corsHeaders, "Content-Type": "application/json" },
      });
    }

    const { to, examTitle, hoTen, lop, maHS, reason, timeDisplay } = await req.json();
    if (!to) {
      return new Response(JSON.stringify({ ok: false, error: "Missing recipient email" }), {
        status: 400,
        headers: { ...corsHeaders, "Content-Type": "application/json" },
      });
    }

    const res = await fetch("https://api.resend.com/emails", {
      method: "POST",
      headers: {
        Authorization: `Bearer ${apiKey}`,
        "Content-Type": "application/json",
      },
      body: JSON.stringify({
        from: Deno.env.get("FROM_EMAIL") || "ThiOnline Pro <onboarding@resend.dev>",
        to: [to],
        subject: `🚨 Cảnh báo vi phạm: ${hoTen} (${lop}) - ${examTitle}`,
        html: `
          <div style="font-family:Segoe UI,Arial,sans-serif;max-width:560px;padding:18px;border:1px solid #fecaca;border-radius:12px;background:#fef2f2;">
            <h2 style="margin:0 0 12px;color:#b91c1c;">🚨 THÔNG BÁO HỌC SINH VI PHẠM QUY CHẾ</h2>
            <p style="margin:4px 0;"><b>Đề thi:</b> ${examTitle || ""}</p>
            <p style="margin:4px 0;"><b>Họ và tên:</b> ${hoTen || ""}</p>
            <p style="margin:4px 0;"><b>Lớp:</b> ${lop || ""} &nbsp;|&nbsp; <b>Mã HS:</b> ${maHS || ""}</p>
            <p style="margin:4px 0;"><b>Thời gian đã làm:</b> ${timeDisplay || "—"}</p>
            <p style="margin:4px 0;color:#991b1b;"><b>Lý do:</b> ${reason || "Rời khỏi tab làm bài quá 3 lần"}</p>
          </div>
        `,
      }),
    });

    const data = await res.json();
    return new Response(JSON.stringify({ ok: res.ok, data }), {
      status: res.ok ? 200 : 500,
      headers: { ...corsHeaders, "Content-Type": "application/json" },
    });
  } catch (err) {
    return new Response(JSON.stringify({ ok: false, error: String(err) }), {
      status: 500,
      headers: { ...corsHeaders, "Content-Type": "application/json" },
    });
  }
});
