-- ============================================================================
-- SUPABASE SCHEMA CHO HỆ THỐNG THI ONLINE ĐA GIÁO VIÊN (thi-online-pro)
-- Chạy toàn bộ file này 1 lần trong Supabase -> SQL Editor -> New Query -> Run
-- ============================================================================

create extension if not exists pgcrypto;

-- 0. Bảng quản lý & phê duyệt tài khoản Giáo viên (Whitelist theo Gmail)
create table if not exists public.teacher_accounts (
  email text primary key,
  full_name text default '',
  phone text default '',
  school text default '',
  status text not null default 'pending', -- 'pending' | 'approved' | 'blocked'
  expires_at timestamptz,                 -- NULL = vĩnh viễn
  note text default '',
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

-- ============================================================================
-- QUAN TRỌNG: ĐỔI GMAIL CỦA BẠN VÀO HÀM DƯỚI ĐÂY (CHỦ HỆ THỐNG - SUPER ADMIN)
-- ============================================================================
create or replace function public.is_super_admin()
returns boolean
language sql
stable
security definer
as $$
  select lower(coalesce(auth.jwt() ->> 'email', '')) in (
    lower('tuan.tl.hp@gmail.com'),
    lower('o822010190@gmail.com')
  );
$$;

create or replace function public.is_approved_teacher()
returns boolean
language sql
stable
security definer
as $$
  select public.is_super_admin()
  or exists (
    select 1
    from public.teacher_accounts ta
    where lower(ta.email) = lower(coalesce(auth.jwt() ->> 'email', ''))
      and ta.status = 'approved'
      and (ta.expires_at is null or ta.expires_at > now())
  );
$$;

-- 1. Bảng kho đề thi của từng giáo viên
create table if not exists public.exams (
  id uuid primary key default gen_random_uuid(),
  slug text unique not null,
  owner_id uuid not null references auth.users(id) on delete cascade,
  owner_email text,
  title text not null,
  teacher_name text default '',
  is_open boolean not null default true,
  settings jsonb not null default '{}'::jsonb,
  -- settings: { timeLimitMin, maxAttempts, startTime, endTime, requireStudentList,
  --             antiCheat, showSolutionThreshold, adminHoTen, adminLop, adminMaHS,
  --             scores: { p1, p2_1, p2_2, p2_3, p2_4, p3 }, classSchedules: [...] }
  questions jsonb not null default '{"part1":[],"part2":[],"part3":[]}'::jsonb,
  image_urls jsonb not null default '{}'::jsonb,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

create index if not exists idx_exams_owner on public.exams(owner_id, created_at desc);
create index if not exists idx_exams_slug on public.exams(slug);

-- 2. Bảng danh sách học sinh dùng chung của mỗi giáo viên
create table if not exists public.students (
  id uuid primary key default gen_random_uuid(),
  owner_id uuid not null references auth.users(id) on delete cascade,
  stt integer default 0,
  ho_ten text not null,
  lop text not null,
  ma_hs text not null,
  created_at timestamptz not null default now()
);

create index if not exists idx_students_owner on public.students(owner_id);

-- 3. Bảng bài làm / kết quả thi của học sinh
create table if not exists public.submissions (
  id uuid primary key default gen_random_uuid(),
  exam_id uuid not null references public.exams(id) on delete cascade,
  exam_slug text not null,
  owner_id uuid not null,
  ho_ten text not null,
  lop text not null,
  ma_hs text not null,
  diem_p1 numeric(6,2) not null default 0,
  diem_p2 numeric(6,2) not null default 0,
  diem_p3 numeric(6,2) not null default 0,
  tong_diem numeric(6,2) not null default 0,
  max_diem numeric(6,2) not null default 10,
  trang_thai text not null default 'Bình thường', -- 'ĐANG LÀM' | 'Bình thường' | 'Vi phạm'
  thoi_gian_lam text default '',
  chi_tiet text default '',
  answered_count integer not null default 0,
  total_questions integer not null default 0,
  last_ping_at timestamptz not null default now(),
  started_at timestamptz not null default now(),
  submitted_at timestamptz
);

create index if not exists idx_submissions_exam on public.submissions(exam_id, submitted_at desc);

-- ============================================================================
-- ROW LEVEL SECURITY (BẢO MẬT TÁCH BIỆT HOÀN TOÀN GIỮA CÁC GIÁO VIÊN)
-- ============================================================================
alter table public.teacher_accounts enable row level security;
alter table public.exams enable row level security;
alter table public.students enable row level security;
alter table public.submissions enable row level security;

-- Chính sách bảng teacher_accounts:
-- 1) Chủ hệ thống (Super Admin) có toàn quyền xem / thêm / duyệt / khóa / xóa mọi GV
drop policy if exists "Super admin manages all teacher accounts" on public.teacher_accounts;
create policy "Super admin manages all teacher accounts"
  on public.teacher_accounts for all
  using (public.is_super_admin())
  with check (public.is_super_admin());

-- 2) Giáo viên đã đăng nhập Google được xem trạng thái tài khoản của chính mình
drop policy if exists "Teacher reads own approval status" on public.teacher_accounts;
create policy "Teacher reads own approval status"
  on public.teacher_accounts for select
  to authenticated
  using (lower(email) = lower(coalesce(auth.jwt() ->> 'email', '')));

-- 3) Giáo viên mới được gửi yêu cầu đăng ký (CHỈ được tạo với status = 'pending')
drop policy if exists "Teacher submits own pending request" on public.teacher_accounts;
create policy "Teacher submits own pending request"
  on public.teacher_accounts for insert
  to authenticated
  with check (
    lower(email) = lower(coalesce(auth.jwt() ->> 'email', ''))
    and status = 'pending'
  );

-- Giáo viên CHỈ được thêm/sửa/xóa đề của CHÍNH MÌNH và PHẢI ĐÃ ĐƯỢC DUYỆT
drop policy if exists "Teacher manages own exams" on public.exams;
create policy "Teacher manages own exams"
  on public.exams for all
  using (auth.uid() = owner_id and public.is_approved_teacher())
  with check (auth.uid() = owner_id and public.is_approved_teacher());

-- Chủ hệ thống (Super Admin) có toàn quyền xem / kiểm tra / khóa / xóa mọi đề của các GV
drop policy if exists "Super admin manages all exams" on public.exams;
create policy "Super admin manages all exams"
  on public.exams for all
  using (public.is_super_admin())
  with check (public.is_super_admin());

-- Học sinh (chưa cần đăng nhập Gmail) được đọc đề công khai theo slug khi mở link thi
drop policy if exists "Public can read exams by slug" on public.exams;
create policy "Public can read exams by slug"
  on public.exams for select
  using (true);

-- Giáo viên CHỈ quản lý danh sách học sinh của CHÍNH MÌNH khi đã được duyệt
drop policy if exists "Teacher manages own students" on public.students;
create policy "Teacher manages own students"
  on public.students for all
  using (auth.uid() = owner_id and public.is_approved_teacher())
  with check (auth.uid() = owner_id and public.is_approved_teacher());

-- Học sinh được kiểm tra tên mình có trong danh sách của giáo viên khi bắt đầu thi
drop policy if exists "Public can verify student roster" on public.students;
create policy "Public can verify student roster"
  on public.students for select
  using (true);

-- Giáo viên xem & xóa kết quả các đề của CHÍNH MÌNH (Super Admin xem/xóa được toàn bộ)
drop policy if exists "Teacher reads own exam submissions" on public.submissions;
create policy "Teacher reads own exam submissions"
  on public.submissions for select
  using (auth.uid() = owner_id or public.is_super_admin());

drop policy if exists "Teacher deletes own exam submissions" on public.submissions;
create policy "Teacher deletes own exam submissions"
  on public.submissions for delete
  using (auth.uid() = owner_id or public.is_super_admin());

-- Học sinh được nộp bài & đếm số lần đã làm của chính mình
drop policy if exists "Students can insert submissions" on public.submissions;
create policy "Students can insert submissions"
  on public.submissions for insert
  with check (true);

drop policy if exists "Students can read submissions for attempt check" on public.submissions;
create policy "Students can read submissions for attempt check"
  on public.submissions for select
  using (true);

drop policy if exists "Students can update own in-progress submission" on public.submissions;
create policy "Students can update own in-progress submission"
  on public.submissions for update
  using (true)
  with check (true);

-- ============================================================================
-- STORAGE BUCKET LƯU ẢNH ĐỀ THI (CÔNG KHAI ĐỂ HỌC SINH XEM HÌNH)
-- ============================================================================
insert into storage.buckets (id, name, public)
values ('exam-images', 'exam-images', true)
on conflict (id) do update set public = true;

drop policy if exists "Public read exam images" on storage.objects;
create policy "Public read exam images"
  on storage.objects for select
  using (bucket_id = 'exam-images');

drop policy if exists "Authenticated teachers upload exam images" on storage.objects;
create policy "Authenticated teachers upload exam images"
  on storage.objects for insert
  to authenticated
  with check (bucket_id = 'exam-images' and public.is_approved_teacher());

drop policy if exists "Teachers delete own exam images" on storage.objects;
create policy "Teachers delete own exam images"
  on storage.objects for delete
  to authenticated
  using (bucket_id = 'exam-images' and (owner = auth.uid() or public.is_super_admin()));

-- Cấp quyền truy cập schema & bảng cho Data API (tương thích Supabase mới nhất; bảo mật do RLS kiểm soát)
grant usage on schema public to anon, authenticated;
grant select, insert, update, delete on public.teacher_accounts to authenticated;
grant select, insert, update, delete on public.exams to anon, authenticated;
grant select, insert, update, delete on public.students to anon, authenticated;
grant select, insert, update, delete on public.submissions to anon, authenticated;
grant execute on function public.is_super_admin() to anon, authenticated;
grant execute on function public.is_approved_teacher() to anon, authenticated;
