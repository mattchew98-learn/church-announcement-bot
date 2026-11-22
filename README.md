# Church Announcements Bot: Setup (no computer needs to stay on)

The bot runs in the cloud on **Railway** (about $5/month on the Hobby plan). Everything is done in your web browser.
The pastor just DMs the bot in Discord.

## Steps 1–3 (Discord)
1. **Create the bot** at discord.com/developers/applications: New Application → Bot tab → Reset Token (copy it) → turn Public Bot off.
2. **Invite it**: OAuth2 → URL Generator → scopes `bot` + `applications.commands`; permissions View Channels, Send Messages,
   Embed Links, Read Message History, Add Reactions, Mention Everyone. Open the link and add the bot to the server
   (this needs Manage Server).
3. **Prep the server**: create a "Pastor" role and give it to the pastor and yourself. Make sure the bot can post in #announcements.

## Step 4: Copy 4 IDs
Discord → User Settings → Advanced → Developer Mode ON. Right-click each one → Copy ID:
server icon (`GUILD_ID`), #announcements (`ANNOUNCE_CHANNEL_ID`), Pastor role (`POSTER_ROLE_ID`), the pastor (`REMINDER_USER_IDS`).

## Step 5: Put the code on GitHub
github.com → **New repository** → name it `church-announce-bot` → **Private** → Create →
**uploading an existing file** → drag in the files from this folder (`bot.py`, `requirements.txt`, `railway.json`,
`README.md`, `PASTOR_GUIDE.md`) → **Commit changes**. Do **not** upload a `.env` file. Secrets go into Railway.

## Step 6: Deploy on Railway
1. railway.com → sign in with GitHub → **New Project → Deploy from GitHub repo** → pick `church-announce-bot`.
2. Click the service → **Variables** → **Raw Editor** → paste (with your values) → **Update Variables**:
   ```
   DISCORD_TOKEN=...
   GUILD_ID=...
   ANNOUNCE_CHANNEL_ID=...
   POSTER_ROLE_ID=...
   REMINDER_USER_IDS=...
   PING=none
   CHURCH_NAME=Your Church Name
   TIMEZONE=America/New_York
   ```
3. Right-click the service → **Attach Volume** → mount path `/data`. This keeps drafts across restarts; the bot finds it automatically.
4. Open **Deployments → View Logs** and wait for `Logged in as …`.

## Step 7: Test (2 minutes)
DM the bot a few sample announcements → **Post** → check #announcements (no ping yet, because `PING=none`).
Run `/announce-test-reminder` to see the Saturday reminder. Clean up with `/announce-remove`.

## Step 8: Go live
In Railway Variables, change `PING=none` → `PING=everyone` (Railway restarts the bot automatically).
Send the pastor `PASTOR_GUIDE.md`.

## Updating later
Edit or re-upload a file on GitHub and Railway redeploys automatically. To change settings, edit Variables.

## All settings (Railway Variables)
| Variable | Default | Meaning |
|---|---|---|
| `DISCORD_TOKEN` | required | Bot token |
| `GUILD_ID` | required | Server ID |
| `ANNOUNCE_CHANNEL_ID` | required | #announcements channel ID |
| `POSTER_ROLE_ID` | | Role allowed to post (plus anyone with Manage Server) |
| `REMINDER_USER_IDS` | | Who gets the weekly reminder DM (comma-separated) |
| `REMINDER_DAY` / `REMINDER_TIME` | saturday / 17:00 | When the reminder is sent |
| `PING` | everyone | everyone, here, a role ID, or none |
| `CHURCH_NAME` | Our Church | Shown in the header |
| `EMBED_COLOR` | #C9A227 | Accent color |
| `LOGO_URL` | server icon | Thumbnail image |
| `TIMEZONE` | America/New_York | For dates and the reminder |
| `GROQ_API_KEY` | | Free key from console.groq.com; adds a ✨ Fix spelling & grammar button |
| `DRAFTS_CHANNEL_ID` | | Optional drafts channel (needs Message Content Intent) |

## Troubleshooting
- **`/announce` missing:** re-invite with `applications.commands`, then click Redeploy in Railway.
- **"Missing settings":** check the Variables tab spelling.
- **"I don't have permission":** check the bot's permissions in #announcements.
- **Pastor gets "I only take announcements from the pastor":** give him the Pastor role.
- **Crash in logs:** copy the red error text and ask for help.
