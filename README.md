# LGF Schedule Viewer

Public PDF schedule viewer with administrator-only uploads/deletions. The viewer renders **only page 1** of each PDF using PDF.js. Schedule metadata is stored alongside PDFs in Cloudflare R2. A daily Cron Trigger deletes PDFs after their final valid date, using Taiwan local date.

## Repository
GitHub Pages site: `https://wuc361.github.io/lgf-schedule/`

## 1. GitHub Pages
In GitHub: Settings → Pages → Deploy from a branch → `main` / `/(root)`.

After publishing, edit `app.js` and replace `API_BASE` with your deployed Worker URL.

## 2. Cloudflare R2
Create an R2 bucket, then update `worker/wrangler.toml` bucket_name to its name.

## 3. Worker secrets and deployment
From the `worker` directory, deploy the Worker with your preferred Cloudflare CLI. Bind the R2 bucket as `SCHEDULES`. Set secrets:
- `ADMIN_PASSWORD`: a strong administrator password
- `SESSION_SECRET`: a separate long random secret (at least 32 random bytes)

The Worker Cron expression runs daily at 16:15 UTC (00:15 Taiwan time). It permanently deletes both PDF and metadata when endDate is earlier than the Taiwan current date.

## 4. Important configuration
- Configure the Worker CORS allow-origin to your GitHub Pages origin before production. The current wildcard is a setup default and should be restricted.
- Do not commit passwords or secrets.
- Verify the R2 binding and Worker URL before public use.
- Uploading is administrator-only; browsing is public.
- Date detection on upload attempts to read the first two PDF pages; always verify the suggested start/end dates before uploading.
- Expired schedules are permanently deleted. Keep a separate backup if retention is required.

## Current status
Frontend and Worker source templates are committed. The Cloudflare resources, secrets, Worker deployment, Pages activation, and actual PDF uploads still require account-side setup and verification.