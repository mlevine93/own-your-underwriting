# Teams: share saved deals with your firm (self-host)

Off by default. Without a team, saved deals work exactly as in docs/WORKSPACE.md: one person, on their own computer.
With a team, one copy of the app runs on a computer or server everyone can reach, and each person signs in.

## What a team gets

- One shared pipeline: every saved deal, its versions, stage, notes and headline numbers (docs/WORKSPACE.md).
- A lead on each deal, and "Only deals I lead" on the deals page.
- Comments on each deal, with names and times.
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

## Set it up

1. Pick the computer or server that will hold the deals (an office machine, or a small cloud server your firm runs).
   Install the app there from the repo (`pip install -e .`).
2. Make the team (this prints your own sign-in link):

       oyu-team --workspace /srv/oyu-deals --url https://deals.yourfirm.com init --owner "Your Name" --firm "Your Firm"

3. Start the app for the network, with the same folder:

       OYU_WORKSPACE=/srv/oyu-deals uvicorn oyu.web:app --host 0.0.0.0 --port 8000

   Put it behind HTTPS (your firm's reverse proxy, or Caddy) or keep it on the office network / VPN. Behind a proxy,
   add `--proxy-headers --forwarded-allow-ips <proxy IP>` so sign-in cookies are marked secure.
4. Open your link, press "Sign in", then add people on the Team page. Each person gets a link: send it to them
   yourself (email, Teams, Slack). This app sends no email.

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

## What is saved, and where

Everything is in the workspace folder on the server:

    team.json         firm name, members, roles, hashed sign-in links and sessions
    deals.json        deals, stages, notes, lead, comments, each version's headline numbers with their cells
    activity.jsonl    history: time, person, what they did, deal name, the first 80 characters of a comment (never numbers read from the files)
    deals/<id>/v1.xlsx  the workbooks people chose to save
    .oyu.lock         an empty file used so two people saving at once never lose a change

Uploaded rent rolls, T-12s and OMs are still read in memory and never written to disk. A removed person's comments and
history stay, under the name they had.

## Not in this version

- The hosted app (ownyourunderwriting.com). It already has accounts and teams for billing, but saving deals there
  changes the "files never stored" promise, so it waits for Mack's go plus the list in docs/WORKSPACE.md.
- The desktop app is for one person; it runs on 127.0.0.1 only.
- Email invites, single sign-on (Google / Microsoft), per-deal permissions, @mentions and notifications.

Tested in `tests/test_team.py`.
