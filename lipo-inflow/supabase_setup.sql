-- Supabase → SQL Editor 에 붙여 넣고 Run
create table if not exists app_users (
  id          text primary key,          -- '이름-지점명'
  name        text not null,
  branch      text not null,
  pw_hash     text not null,             -- 비밀번호는 암호화(해시)해서만 저장
  status      text not null default 'pending',   -- pending / approved / disabled
  role        text not null default 'user',
  scope       text not null default 'all',       -- all 또는 지점명
  created_at  timestamptz not null default now(),
  approved_at timestamptz
);
-- 외부에서 직접 못 읽게 막기 (앱은 service_role 키로만 접근)
alter table app_users enable row level security;
-- 앱(service_role 키)이 이 표를 읽고 쓸 수 있게 허락
-- (새로 만든 Supabase 프로젝트는 이 허락이 자동으로 안 붙어서 'permission denied' 오류가 남)
grant select, insert, update, delete on public.app_users to service_role;
