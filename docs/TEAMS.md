# Teams: share saved deals with your firm (self-host)

Off by default. Without a team, saved deals work exactly as in docs/WORKSPACE.md: one person, on their own computer.
With a team, one copy of the app runs on a computer or server everyone can reach, and each person signs in.

## What a team gets

- One shared pipeline: every saved deal, its versions, stage, notes and headline numbers (docs/WORKSPACE.md).
- A lead on each deal, and "Only deals I lead" on the deals page.
- Comments on each deal, with names and times. Type `@` and a name (`@Avery` or `@Avery Analyst`) to alert someone:
  it shows under "For you" on their deals page, and by email when the server has email set up. Being made a deal's
  lead alerts you the same way. A first name shared by two people alerts no one (use the full name).
- History: who saved, re-versioned, moved, renamed, re-assigned, commented on or deleted which deal, and when. Each deal
  has its own history; the Team page shows the whole team's latest 50.
- Roles:

| Role | Can |
|---|---|
| Owner | Everything: add people, change roles, remove people, delete deals |
| Editor | Save deals and new versions, change stage, name, notes and lead, comment |
| Viewer | See every deal, download workbooks, compare, export, comment |

The server checks the role on every change; the page only hides buttons you can't use. A team always keeps at least
one owner.

## Set it up from the desktop app (no command line)

1. Turn on saved deals (top of the page: "Save deals on this computer").
2. On "Your deals", fill in "Share these deals with your team" (your name, firm, work email) and press "Make the team".
   You're the owner and signed in.
3. On the Team page, press "Share on my office network", then close the app and start it again. When Windows asks
   whether to allow it, tick Private networks only and press Allow.
4. The Team page now shows the address teammates open (like `http://192.168.1.10:8765`). Add each person there; their
   sign-in link uses that address.

This computer holds the deals, so it must be on with the app running while people work. It's plain HTTP on your office
network: fine on a trusted office network or VPN, not on public Wi-Fi. For HTTPS, or Google / Microsoft sign-in, run it
on a server (below). If you sign out on this computer, "Sign in as the owner on this computer" on the sign-in page
brings you back; nobody on the network sees that button. "Stop sharing on the network" plus a restart turns it off.

## Set it up on a server

1. Pick the computer or server that will hold the deals (an office machine, or a small cloud server your firm runs).
   Install the app there from the repo (`pip install -e .`).
2. Make the team (this prints your own sign-in link):

       oyu-team --workspace /srv/oyu-deals --url https://deals.yourfirm.com init --owner "Your Name" --firm "Your Firm"

3. Start the app for the network, with the same folder:

       OYU_WORKSPACE=/srv/oyu-deals uvicorn oyu.web:app --host 0.0.0.0 --port 8000

   Put it behind HTTPS (your firm's reverse proxy, or Caddy) or keep it on the office network / VPN. Behind a proxy,
   add `--proxy-headers --forwarded-allow-ips <proxy IP>` so sign-in cookies are marked secure.
4. Open your link, press "Sign in", then add people on the Team page. Each person gets a link: send it to them
   yourself (email, Teams, Slack). Set `OYU_PUBLIC_URL` to the address people open so links and emails use it.

From a command line on the server you can also: `oyu-team list`, `oyu-team add "Name" --role editor`,
`oyu-team link "Name"` (a new link: lost the old one, new computer), `oyu-team role "Name" viewer`,
`oyu-team remove "Name"`.

## How sign-in works

- A link works once and for 7 days. Opening it shows whose link it is and a "Sign in" button; only pressing the button
  uses it, so a chat app previewing the link doesn't spend it. A new link for a person stops their older unused one.
- Signing in gives that browser a session cookie (HttpOnly, SameSite=Lax, Secure over HTTPS) for 30 days.
  "Sign out" ends it. Removing a person signs them out everywhere at once.
- team.json keeps only SHA-256 hashes of links and sessions, so a copy of the file can't be used to sign in.
- With a team, every page and API asks for a signed-in person, except the sign-in page and `/health`.
- Without a team, saved deals answer only on the computer running the app (127.0.0.1): a server shared over a network
  needs a team, so nobody reaches the deals without signing in.

## Sign in with Google or Microsoft (optional, server only)

Off until whoever runs the server sets it up. It never adds anyone: the owner adds each person on the Team page
with their work email ("Add email"), and Google or Microsoft only proves the person at the browser owns that email.
Both need the server's HTTPS address in `OYU_PUBLIC_URL` (e.g. `https://deals.yourfirm.com`).

Google (needs a Google account; free). Google renames these menus now and then; Google's own guide is
https://support.google.com/cloud/answer/15549257 :
1. Open https://console.cloud.google.com/ and create a project (top bar, project picker > "New project").
2. Open "Google Auth Platform" (search for it in the top bar). Set it up: app name Own Your Underwriting, and
   Audience "Internal" if your firm uses Google Workspace (only your firm's accounts), else "External".
3. Clients > "Create client". Type: Web application. Authorized redirect URI:
   `https://deals.yourfirm.com/auth/google/callback`. Create.
4. Copy the Client ID and Client secret into `OYU_GOOGLE_CLIENT_ID` and `OYU_GOOGLE_CLIENT_SECRET` on the server.
   Optional: `OYU_GOOGLE_DOMAIN=yourfirm.com` to allow only your Workspace domain.

Microsoft (Microsoft 365 / Entra ID; free with your firm's tenant, needs an admin). Microsoft's own guide is
https://learn.microsoft.com/en-us/graph/auth-register-app-v2 :
1. Open https://entra.microsoft.com/ and find "App registrations" (search for it in the top bar) > "New registration".
2. Name: Own Your Underwriting. Supported account types: accounts in this organizational directory only
   (single tenant). Redirect URI: Web, `https://deals.yourfirm.com/auth/microsoft/callback`. Register.
3. On the app's Overview page copy "Application (client) ID" into `OYU_MICROSOFT_CLIENT_ID` and
   "Directory (tenant) ID" into `OYU_MICROSOFT_TENANT`.
4. Certificates & secrets > "New client secret". Copy its Value into `OYU_MICROSOFT_CLIENT_SECRET`.
   (It expires; note the date and make a new one before then.)

Restart the app. The sign-in page shows "Sign in with Google / Microsoft"; the Team page says which are on.
What's checked: the state and nonce we sent, PKCE, the token's audience, issuer and expiry, and a verified email
(Google) or your own tenant (Microsoft). The `common` tenant is refused, because it would accept an email set by
any other company's admin. Details in `oyu/sso.py`.

## Email alerts (optional)

Off until the server has an outgoing mail account. Set `OYU_SMTP_HOST`, `OYU_SMTP_PORT` (587, or 465),
`OYU_SMTP_USER`, `OYU_SMTP_PASSWORD`, `OYU_SMTP_FROM` and `OYU_PUBLIC_URL` (for the link in the email). Microsoft 365:
host `smtp.office365.com`, port 587, a mailbox with SMTP AUTH allowed. Google Workspace: `smtp.gmail.com`, 587, an
app password. An alert goes only to someone with an email on the Team page, never to the writer, and holds who, which
deal, the comment and a link (no numbers from the deal). Without email, the "For you" list still works.

## What is saved, and where

Everything is in the workspace folder on the server:

    team.json         firm name, members, roles and emails, hashed sign-in links and sessions, when each person
                      last read their alerts, and a random key that signs the Google / Microsoft sign-in cookie
    deals.json        deals, stages, notes, lead, comments, each version's headline numbers with their cells
    activity.jsonl    history: time, person, what they did, deal name, the first 80 characters of a comment (never numbers read from the files)
    deals/<id>/v1.xlsx  the workbooks people chose to save
    .oyu.lock         an empty file used so two people saving at once never lose a change

Uploaded rent rolls, T-12s and OMs are still read in memory and never written to disk. A removed person's comments and
history stay, under the name they had.

## Not in this version

- The hosted app (ownyourunderwriting.com). It already has accounts and teams for billing, but saving deals there
  changes the "files never stored" promise, so it waits for Mack's go plus the list in docs/WORKSPACE.md.
- The desktop app shares only on your office network (plain HTTP), and only after its owner turns it on.
- Per-deal permissions, invites by email (the owner still sends the sign-in link), Slack / Teams alerts.

Tested in `tests/test_team.py`.
