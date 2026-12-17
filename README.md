# LGF Schedule Viewer

A static GitHub Pages website for viewing LGF schedule PDFs. No Cloudflare, Worker, database, server, API key, or website login is required.

## Website

https://wuc361.github.io/lgf-schedule/

## GitHub Pages setup

In the repository, open **Settings → Pages** and choose:

- **Build and deployment:** Deploy from a branch
- **Branch:** `main`
- **Folder:** `/(root)`

Save the settings. GitHub will publish the site at the URL above.

## Add or remove schedules

1. Open the repository's `schedules/` folder.
2. Upload a PDF directly to that folder using GitHub's **Add file → Upload files**.
3. Commit the upload. The PDF will appear in the viewer after the page is refreshed.
4. To remove an old schedule, delete its PDF from the same folder in GitHub.

The website is public. Repository write access controls who can add or delete schedule PDFs. There is no upload or administrator-login interface on the public website.

## PDF date detection

The viewer attempts to read the first two PDF pages and identify the first two full dates (YYYY/MM/DD or YYYY年M月D日). It uses those dates to label each schedule and automatically select the schedule valid for today's date in Taiwan.

If dates cannot be detected reliably, include both dates in the PDF filename, for example:

`PP27_2027-01-10_2027-01-23.pdf`

Only the first page of each PDF is rendered. Later pages, including signature pages, are not displayed.

## Notes

- Expired PDFs are **not** deleted automatically. Remove them manually from `schedules/` when no longer needed.
- PDFs in this public repository are publicly accessible.
- GitHub Pages may take a short time to publish changes after a commit.
- The viewer uses PDF.js from a public CDN and the GitHub Contents API to list PDFs in the repository.
