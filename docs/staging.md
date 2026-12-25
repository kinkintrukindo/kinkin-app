# Staging and Releases

| Pull request | What happens after merge |
| --- | --- |
| Feature branch → `staging` | GitHub runs the app checks. Vercel updates the staging branch URL using a dedicated Supabase project. |
| `staging` → `main` | GitHub checks the proposed production tree against the staging commit and requires that commit's Vercel deployment to be ready. After review and merge, Vercel deploys production. |

## One-time setup

1. Create a separate Supabase project for staging. In its SQL editor, run [the empty-ledger bootstrap](../supabase/staging/bootstrap.sql). Create the staging Auth user for `info@kinkintrukindo.com` before applying the owner migration. Use a separate password and synthetic financial records. Apply the SQL files in [the migrations directory](../supabase/migrations) in filename order. Complete all migrations before connecting Vercel so the legacy anonymous RPC grant is replaced by authenticated membership checks.
2. In the existing Vercel project, keep the production branch set to `main` and enable automatic exposure of System Environment Variables. In **Settings → Environment Variables**, set `STAGING_SUPABASE_URL` to the staging project's `https://…supabase.co` URL and `STAGING_SUPABASE_ANON_KEY` to its publishable or legacy anon key. Scope both to **Preview → staging**. Use browser-safe keys only. Keep `VITE_SUPABASE_URL` and `VITE_SUPABASE_ANON_KEY` scoped to **Production**. Preview builds require the dedicated staging variables and reject the existing production project.
3. In Vercel **Settings → Deployment Protection**, enable **Standard Protection** with Vercel Authentication for preview URLs. Redeploy the latest `staging` commit and copy the stable branch URL from that deployment's **Domains**. In staging Supabase Auth, set Site URL and allow redirects to that branch URL's `/admin.html`. Verify that signed-out visitors to the deployment see the Vercel access gate.
4. In GitHub **Settings → Rules → Rulesets**, require pull requests for both `staging` and `main`, with no bypass for routine pushes. Require **App tests and build** on both and **Verify staging promotion** on `main`. Enable strict status checks on `main`. Keep merge commits enabled, and use a merge commit on promotion PRs. If the check runs are missing from the picker, let a staging PR and a promotion PR run once before selecting them.

If the production Supabase project changes, update the production project ref in `vite.config.js` as part of the cutover.

## Verify and promote

1. Open a feature PR into `staging` and merge after the app checks and review.
2. Wait for Vercel to show **Ready** for the current `staging` commit. Open its stable branch URL and confirm the browser tab is labeled **Staging**.
3. Exercise the changed flow. For a release smoke test, open the home page, admin, and Orders. Check staging sign-in, one synthetic ledger edit and reload, and container lookup with a synthetic container. Remove the test entry and sign out.
4. Open the [promotion PR from staging into main](https://github.com/kinkintrukindo/kinkin-app/compare/main...staging?expand=1). Include the verified commit SHA, deployment link, and smoke-test results. If staging changes while the PR is open, verify the new deployment before merging. If the promotion check ran before Vercel was ready, re-run it after the deployment succeeds.
5. Merge the promotion PR, wait for the Vercel production deployment, then smoke-test the live home page and admin sign-in screen.

If main has changes that are absent from staging, merge main into staging and verify the resulting deployment before promotion. If a staging check fails, fix it on a branch targeting staging and repeat verification.
