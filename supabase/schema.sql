-- 급식 운영 에이전트 DB 스키마 (다중 학교 + 학교 내 멀티 계정)
-- 사용법: Supabase 대시보드 → SQL Editor → 이 파일 전체 붙여넣기 → Run

-- 1) 학교 (테넌트)
create table if not exists schools (
  id uuid primary key default gen_random_uuid(),
  slug text unique not null,          -- 예: 'dalton'
  name text not null,
  created_at timestamptz default now()
);

-- 2) 계정 프로필 (auth.users ↔ 학교 소속)
create table if not exists profiles (
  user_id uuid primary key references auth.users(id) on delete cascade,
  school_id uuid not null references schools(id),
  role text not null default 'nutritionist',   -- nutritionist | admin
  display_name text,
  created_at timestamptz default now()
);

-- 3) 학교 데이터 (기존 웹의 DELTA 저장소 — store 단위 행)
--    store 예: feedback / dicEdit / dicNew / engEdit / review / etc / notice / headCfg / headOv / noticeDefault / noticeOv / months
create table if not exists school_data (
  school_id uuid not null references schools(id) on delete cascade,
  store text not null,
  value jsonb not null default '{}'::jsonb,
  updated_at timestamptz default now(),
  updated_by uuid references auth.users(id),
  primary key (school_id, store)
);

-- 4) 기본 학교 시드
insert into schools (slug, name) values ('dalton', '달튼')
on conflict (slug) do nothing;

-- 5) 신규 가입자는 자동으로 달튼 소속 (다중 학교 확장 시 초대 코드 방식으로 교체)
create or replace function handle_new_user()
returns trigger language plpgsql security definer set search_path = public as $$
begin
  insert into profiles (user_id, school_id)
  values (new.id, (select id from schools where slug = 'dalton'));
  return new;
end; $$;

drop trigger if exists on_auth_user_created on auth.users;
create trigger on_auth_user_created
  after insert on auth.users
  for each row execute function handle_new_user();

-- 6) 행 수준 보안 (RLS): 자기 학교 데이터만 읽기/쓰기
alter table schools enable row level security;
alter table profiles enable row level security;
alter table school_data enable row level security;

create policy "자기 프로필 조회" on profiles
  for select using (user_id = auth.uid());

create policy "자기 학교 조회" on schools
  for select using (id in (select school_id from profiles where user_id = auth.uid()));

create policy "학교 데이터 조회" on school_data
  for select using (school_id in (select school_id from profiles where user_id = auth.uid()));

create policy "학교 데이터 쓰기" on school_data
  for insert with check (school_id in (select school_id from profiles where user_id = auth.uid()));

create policy "학교 데이터 수정" on school_data
  for update using (school_id in (select school_id from profiles where user_id = auth.uid()));
