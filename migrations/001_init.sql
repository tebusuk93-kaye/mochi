create table if not exists workspaces (
  id text primary key,
  viewer_sub text not null,
  name text not null,
  source_kind text not null,
  source_filename text,
  model_version text not null,
  dirty boolean not null default false,
  snapshot_stale boolean not null default false,
  model_json jsonb not null,
  snapshot_json jsonb,
  baseline_xlsx bytea not null,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

create unique index if not exists workspaces_viewer_sub_idx on workspaces (viewer_sub);
