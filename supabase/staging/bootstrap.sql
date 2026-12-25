-- Run once in a new, empty staging Supabase project before applying migrations.
BEGIN;

CREATE TABLE public.kinkin_state (
  key text PRIMARY KEY,
  value jsonb NOT NULL,
  updated_at timestamptz NOT NULL DEFAULT now()
);

ALTER TABLE public.kinkin_state ENABLE ROW LEVEL SECURITY;
REVOKE ALL ON public.kinkin_state FROM PUBLIC, anon, authenticated;

INSERT INTO public.kinkin_state (key, value)
VALUES (
  'kinkin_v1',
  '{
    "kas": [], "loans": [], "trips": [], "assets": [], "capital": [],
    "expenses": [], "importLogs": [], "activityLog": [], "pettyTopups": [],
    "loanPayments": [], "pettyHolders": []
  }'::jsonb
);

COMMIT;
