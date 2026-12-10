# Inbjudaren v2.2 - GitHub Pages Mock Mode

Repository provided by user: https://github.com/ZHQ1128/Inbjudaren/ . The Pages URL **assumed** from the default GitHub Pages convention is https://zhq1128.github.io/Inbjudaren/ . Check Settings > Pages for the actual published URL; if using a custom domain or different path, update `vite.config.ts`, `manifest.xml`, and MSAL redirect URI.

## Test without Client ID / Tenant ID

Mock Mode is ON by default (`VITE_MOCK_MODE=true`). The React UI loads sample Teams, Channels, Owners and unsubscribed members without signing in or calling Graph. Mock data is in `src/mockData.ts`. On selecting a Channel it displays Preview and a real-format unsubscribe URL. The `Apply to Event` button is **disabled** by default to prevent fictional `example.com` users from being added to real meetings.

For optional Office.js write tests, change the mock emails to controlled test mailbox addresses and build with `VITE_ALLOW_MOCK_APPLY=true` in your local `.env`; this **will modify** the currently open Outlook appointment. Never send invites to example.com addresses.

## Build and deploy via GitHub Actions

1. Extract the ZIP and copy **contents** of the `Inbjudaren-Mock` folder into the root of the `Inbjudaren` repository. Keep `.github/workflows/deploy.yml`.
2. Ensure `.env` and `node_modules` are not committed. `npm install` creates package-lock.json; commit the lockfile, because the workflow uses `npm ci`.
3. Run `npm install` and `npm run build` locally. Confirm `dist/index.html` and `dist/assets/*` exist.
4. Push to `main`. GitHub repository **Settings > Pages > Build and deployment > Source = GitHub Actions**.
5. In Actions, wait for **Deploy Inbjudaren to GitHub Pages**. Visit the Pages URL and verify Mock Teams and Channels render.
6. `manifest.xml` is **not** the GitHub Pages website itself; it is the file to sideload or deploy into Outlook. It already references the assumed Pages URL and PNG icons.
7. In Outlook create an organizer appointment and open **Open Inbjudaren**. Preview should show Alpha: 4 members, 2 owners, 1 eligible regular member, 1 unsubscribed member, 2 proposed co-organizers.

## Important

- A GitHub **repository URL** is not a GitHub **Pages URL**. Verify the Pages URL in repository settings. It was not possible to verify the live site from this environment.
- The web UI can be tested in a normal browser; the Office.js item APIs work only when the task pane is loaded by Outlook.
- Graph mode is retained in `src/graph.ts` for later, but its authentication and SharePoint Author mapping require separate tenant testing. Switch to `VITE_MOCK_MODE=false` only after configuring VITE_CLIENT_ID, VITE_TENANT_ID, and Entra SPA redirect URLs.
- Co-organizer assignment is NOT automated. After saving the meeting, set roles manually in Teams Meeting options.
- GitHub Pages is publicly reachable by default. Do not publish tenant secrets or sensitive data in the repo, source, or build outputs.
- Office Add-in manifest validation and actual three-client compatibility testing remain necessary; XML parsing alone is not schema validation.
