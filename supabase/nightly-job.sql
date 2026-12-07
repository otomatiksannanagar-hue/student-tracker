-- =====================================================================
--  Nightly job (2:00 am India time): deletes old online-class recordings and,
--  if WhatsApp API is set up with AUTO_REMINDERS = yes, sends fee reminders.
--  1) Replace YOUR-PROJECT-REF and YOUR-CRON-SECRET below.  2) Run it once.
-- =====================================================================
create extension if not exists pg_cron;
create extension if not exists pg_net;

select cron.unschedule('student-tracker-nightly') where exists (select 1 from cron.job where jobname = 'student-tracker-nightly');
select cron.schedule('student-tracker-nightly', '30 20 * * *', $$
  select net.http_post(
    url := 'https://YOUR-PROJECT-REF.supabase.co/functions/v1/app',
    headers := '{"Content-Type": "application/json"}'::jsonb,
    body := '{"fn": "cron", "args": ["YOUR-CRON-SECRET"]}'::jsonb
  );
$$);
