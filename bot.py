"""
Church Weekly Announcements Bot
================================
The pastor sends this week's announcements in whatever way is easiest:

  • DM the bot: paste or type the announcements, or attach a Word doc
  • post them in a private #announcement-drafts channel (same options)
  • /announce: a fill-in form (or /announce file:<Word doc>)

The bot formats everything, shows a preview with Post / Edit / Cancel,
and when he clicks Post it publishes to #announcements, pings everyone,
and deletes last week's announcements.
"""
from __future__ import annotations

import asyncio
import datetime as dt
import difflib
import io
import json
import logging
import os
import re
import unicodedata
from pathlib import Path
from zoneinfo import ZoneInfo

import discord
from discord import app_commands
from discord.ext import tasks
from dotenv import load_dotenv

load_dotenv()
log = logging.getLogger("announce-bot")


# ───────────────────────────── Settings (.env) ─────────────────────────────
def _int(name: str) -> int:
    value = os.getenv(name, "").strip()
    return int(value) if value else 0


TOKEN = os.getenv("DISCORD_TOKEN", "").strip()
GUILD_ID = _int("GUILD_ID")
CHANNEL_ID = _int("ANNOUNCE_CHANNEL_ID")
DRAFTS_CHANNEL_ID = _int("DRAFTS_CHANNEL_ID")           # optional private drafts channel
ALLOW_DMS = os.getenv("ALLOW_DMS", "true").strip().lower() != "false"
PING = os.getenv("PING", "everyone").strip().lower()     # everyone | here | <role id> | none
POSTER_ROLE_ID = _int("POSTER_ROLE_ID")
CHURCH_NAME = os.getenv("CHURCH_NAME", "Our Church").strip()
LOGO_URL = os.getenv("LOGO_URL", "").strip() or None
COLOR = discord.Colour(int(os.getenv("EMBED_COLOR", "#C9A227").strip().lstrip("#"), 16))
TZ = ZoneInfo(os.getenv("TIMEZONE", "America/New_York").strip())
# Saved drafts live on a Railway volume if one is attached, otherwise next to bot.py
_VOLUME = os.getenv("RAILWAY_VOLUME_MOUNT_PATH", "").strip()
STATE_FILE = Path(os.getenv("STATE_FILE", "").strip()
                  or (Path(_VOLUME) / "state.json" if _VOLUME else Path(__file__).with_name("state.json")))

# Weekly reminder DM (e.g. Saturday 5:00 PM)
REMINDER_USER_IDS = [int(x) for x in re.split(r"[,\s]+", os.getenv("REMINDER_USER_IDS", "")) if x.isdigit()]
_DAYS = ["monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday"]
REMINDER_WEEKDAY = _DAYS.index(os.getenv("REMINDER_DAY", "saturday").strip().lower())
_h, _m = (int(x) for x in os.getenv("REMINDER_TIME", "17:00").strip().split(":"))
REMINDER_AT = dt.time(hour=_h, minute=_m, tzinfo=TZ)

# Optional AI proofreading (free Groq API key from console.groq.com)
GROQ_API_KEY = os.getenv("GROQ_API_KEY", "").strip()
GROQ_MODEL = os.getenv("GROQ_MODEL", "openai/gpt-oss-120b").strip()

DIVIDER = "✦ ━━━━━━━━━━━━━━━━━━ ✦"
FORM_FIELDS = ("week", "announcements", "events", "prayer", "verse")
MAX_FILE_BYTES = 5_000_000


# ───────────────────────────── Saved state ─────────────────────────────────
def load_state() -> dict:
    try:
        return json.loads(STATE_FILE.read_text(encoding="utf-8"))
    except (FileNotFoundError, json.JSONDecodeError):
        return {}


def save_state(state: dict) -> None:
    tmp = STATE_FILE.with_suffix(".tmp")
    tmp.write_text(json.dumps(state, indent=2, ensure_ascii=False), encoding="utf-8")
    tmp.replace(STATE_FILE)


def store_draft(draft: dict) -> int:
    """Save a new draft right away (so nothing is lost) and return its version number."""
    state = load_state()
    version = state.get("draft_version", 0) + 1
    state.update(draft=draft, draft_posted=False, draft_version=version)
    save_state(state)
    return version


def default_week_label() -> str:
    """'Sunday, November 22, 2026', meaning today if it's Sunday, otherwise the coming Sunday."""
    today = dt.datetime.now(TZ).date()
    sunday = today + dt.timedelta(days=(6 - today.weekday()) % 7)
    return f"{sunday:%A, %B} {sunday.day}, {sunday.year}"


# ───────────────────────────── Reading Word docs & files ───────────────────
class UnreadableFile(Exception):
    pass


def docx_to_text(data: bytes) -> str:
    """Turn a Word doc into plain text the parser understands.
    Bold/heading lines start a new announcement; bullet lists become '- item'."""
    from docx import Document  # python-docx
    from docx.table import Table

    doc = Document(io.BytesIO(data))
    out: list[str] = []

    def para_line(p) -> None:
        text = p.text.strip()
        if not text:
            out.append("")
            return
        style = (p.style.name if p.style is not None else "").lower()
        ppr = p._p.pPr
        is_list = style.startswith("list") or (ppr is not None and ppr.numPr is not None)
        text_runs = [r for r in p.runs if r.text.strip()]
        is_heading = style.startswith(("heading", "title")) or (
            len(text) <= 80 and text_runs and all(r.bold for r in text_runs)
        )
        if is_list and not is_heading:
            out.append(f"- {text}")
        elif is_heading:
            out.extend(["", text])  # blank line before → new announcement
        else:
            out.append(text)

    blocks = doc.iter_inner_content() if hasattr(doc, "iter_inner_content") else doc.paragraphs
    for block in blocks:
        if isinstance(block, Table):
            out.append("")
            for row in block.rows:
                cells = []
                for c in row.cells:
                    t = " ".join(c.text.split())
                    if t and t not in cells:
                        cells.append(t)
                if cells:
                    out.append(" – ".join(cells))
            out.append("")
        else:
            para_line(block)

    text = "\n".join(out)
    return re.sub(r"\n{3,}", "\n\n", text).strip()


async def attachment_to_text(att: discord.Attachment) -> str:
    name = att.filename.lower()
    if (att.content_type or "").startswith("image/"):
        raise UnreadableFile(f"I skipped the image **{att.filename}**. Pictures and flyers aren't supported yet.")
    if name.endswith(".doc"):
        raise UnreadableFile(
            f"**{att.filename}** is an older Word format. In Word, choose *File → Save As → Word Document (.docx)* "
            "and send that instead."
        )
    if att.size > MAX_FILE_BYTES:
        raise UnreadableFile(f"**{att.filename}** is too large (5 MB max).")
    if name.endswith(".docx"):
        try:
            return docx_to_text(await att.read())
        except Exception:
            log.exception("Could not read docx")
            raise UnreadableFile(f"I couldn't open **{att.filename}**. Is it a normal Word document?")
    if name.endswith((".txt", ".md")) or (att.content_type or "").startswith("text/"):
        return (await att.read()).decode("utf-8", errors="replace")  # long pastes arrive as message.txt
    raise UnreadableFile(f"I can't read **{att.filename}**. Send a Word (.docx) file or just paste the text.")


# ───────────────────────────── Understanding the pastor's text ─────────────
SECTION_HEADINGS = [
    ("events", r"(upcoming\s+)?events?|calendar|dates?\s+to\s+remember|save\s+the\s+dates?|schedule"),
    ("prayer", r"prayer(\s+requests?|\s+(&|and)\s+care|\s+list|\s+corner)?|please\s+pray(\s+for)?|pray\s+for"),
    ("verse", r"(memory\s+|weekly\s+)?verse(\s+of\s+the\s+week)?|scripture(\s+of\s+the\s+week)?"),
    ("announcements", r"(this\s+week'?s\s+|weekly\s+)?(church\s+)?announcements?|church\s+news|news"),
]
_MONTH = r"(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?\s+\d{1,2}(st|nd|rd|th)?"
_DATE = rf"(?:{_MONTH}|\d{{1,2}}/\d{{1,2}}(?:/\d{{2,4}})?)(?:,?\s*\d{{4}})?"


def _core(line: str) -> str:
    """Line without surrounding emoji, markdown, bullets or punctuation."""
    return re.sub(r"^[\W_]+|[\W_]+$", "", line).strip()


def _heading(line: str) -> tuple[str, str] | None:
    """If the line is a section heading, return (section, any text after a colon)."""
    core = _core(line).lower()
    for section, pat in SECTION_HEADINGS:
        if re.fullmatch(pat, core):
            return section, ""
        m = re.match(rf"^[\W_]*({pat})\s*[:：]\s+(.+)$", line.strip(), re.I)
        if m and section != "announcements":
            return section, m.group(m.lastindex).strip()
    return None


def _week_from(line: str) -> str | None:
    core = _core(line)
    if len(core) > 80 or not re.search(_DATE, core, re.I):
        return None
    is_date_only = re.fullmatch(rf"((sun|sunday|week\s+of),?\s*)?{_DATE}", core, re.I)
    if not (is_date_only or re.search(r"week\s+of|announcement|sunday", core, re.I)):
        return None
    week = re.sub(r"^.*?announcements?\s*(for|[-–—:|])?\s*", "", core, flags=re.I).strip(" -–—:|")
    return week or None


def parse_document(text: str) -> dict:
    """Split free text (a DM, a pasted email, a Word doc) into the form's sections."""
    sections = {k: [] for k in ("announcements", "events", "prayer", "verse")}
    current = "announcements"
    week = None
    lines = (text or "").replace("\r\n", "\n").split("\n")
    seen_content = False

    for line in lines:
        stripped = line.strip()
        if not seen_content and stripped and week is None:
            w = _week_from(stripped)
            if w:
                week = w
                continue
        h = _heading(stripped) if stripped else None
        if h:
            current, rest = h
            if rest:
                sections[current].append(rest)
            continue
        if stripped:
            seen_content = True
        sections[current].append(line.rstrip())

    draft = {k: "\n".join(v).strip() for k, v in sections.items()}
    draft["announcements"] = re.sub(r"\n{3,}", "\n\n", draft["announcements"])
    draft["week"] = week or default_week_label()
    return draft


# ───────────────────────────── Formatting ──────────────────────────────────
KEYWORD_EMOJI: list[tuple[tuple[str, ...], str]] = [
    (("christmas", "advent"), "🎄"),
    (("easter", "good friday", "holy week"), "✝️"),
    (("thanksgiving",), "🦃"),
    (("new year",), "🎆"),
    (("baptism", "baptiz"), "💧"),
    (("communion", "lord's supper"), "🍞"),
    (("potluck", "lunch", "dinner", "breakfast", "food", "meal", "snack"), "🍽️"),
    (("pray", "prayer"), "🙏"),
    (("bible", "study", "small group", "devotion", "sermon"), "📖"),
    (("retreat", "camp", "trip"), "⛺"),
    (("worship", "praise", "choir", "music", "band"), "🎶"),
    (("volunteer", "serve", "serving", "sign up", "signup", "sign-up", "help needed"), "🙌"),
    (("mission", "outreach", "evangel"), "🌍"),
    (("offering", "tithe", "giving", "donat", "fundrais"), "💝"),
    (("youth", "college", "student", "kids", "children", "vbs"), "🎓"),
    (("birthday", "celebrat", "congrat", "welcome", "wedding"), "🎉"),
    (("meeting", "council", "board", "committee"), "🗂️"),
    (("cancel", "no service", "closed", "change", "update", "reminder"), "⚠️"),
    (("service", "sunday"), "⛪"),
]
DEFAULT_EMOJI = "📌"


def _starts_with_emoji(text: str) -> bool:
    if not text:
        return False
    if text.startswith(("<:", "<a:")):  # Discord custom emoji
        return True
    return unicodedata.category(text[0]) == "So"


def pick_emoji(title: str) -> str:
    lowered = title.lower()
    for keywords, emoji in KEYWORD_EMOJI:
        if any(re.search(r"\b" + re.escape(k), lowered) for k in keywords):
            return emoji
    return DEFAULT_EMOJI


def _clean_bullet(line: str) -> str:
    return re.sub(r"^\s*(?:[-•*▸·]|\d+[.)])\s+", "", line).strip()


def _clean_title(line: str) -> str:
    t = _clean_bullet(line)
    t = re.sub(r"^#+\s*", "", t)                 # markdown headings
    t = re.sub(r"^\*\*(.+)\*\*$", r"\1", t)      # **bold**
    t = re.sub(r"^__(.+)__$", r"\1", t)
    return t.strip()


def parse_announcements(text: str) -> list[tuple[str, str]]:
    """
    • Blank line between announcements → first line is the title, the rest are details.
    • No blank lines at all → every line is its own announcement.
    • "Title: details" on one line also works.
    """
    text = (text or "").strip()
    if not text:
        return []
    blocks = [b for b in re.split(r"\n\s*\n", text) if b.strip()] if re.search(r"\n\s*\n", text) else text.splitlines()

    items = []
    for block in blocks:
        lines = [ln.rstrip() for ln in block.splitlines() if ln.strip()]
        if not lines:
            continue
        title = _clean_title(lines[0])
        body = "\n".join(lines[1:]).strip()
        if not body:
            m = re.match(r"^(.{1,60}?):\s+(.+)$", title)  # "Title: details" (won't split URLs)
            if m:
                title, body = m.group(1).strip(), m.group(2).strip()
        if not _starts_with_emoji(title):
            title = f"{pick_emoji(title)}  {title}"
        items.append((title, body))
    return items


def format_events(text: str) -> str:
    out = []
    for raw in (text or "").splitlines():
        line = _clean_bullet(raw)
        if not line:
            continue
        m = re.match(r"^(.{1,40}?)\s*(?:[–—-]|:)\s+(.+)$", line)
        out.append(f"🗓️ **{m.group(1)}** — {m.group(2)}" if m else f"🗓️ {line}")
    return "\n".join(out)


def format_prayer(text: str) -> str:
    return "\n".join(f"• {_clean_bullet(l)}" for l in (text or "").splitlines() if l.strip())


def format_verse(text: str) -> str:
    lines = [l.strip().strip('"“”') for l in (text or "").splitlines() if l.strip()]
    if not lines:
        return ""
    reference = None
    if len(lines) > 1 and len(lines[-1]) <= 40:
        reference = lines.pop().lstrip("-–—~ ").strip()
    else:  # "…praise. (Psalm 100:4)" or "…praise. – Psalm 100:4" on one line
        m = re.match(r"^(.*?)[\s(–—-]+([1-3]?\s?[A-Za-z]+\.?\s+\d+:\d+(?:[-–]\d+)?)\)?$", lines[-1])
        if m and m.group(1):
            lines[-1], reference = m.group(1).strip().strip('"“”'), m.group(2)
    quote = "\n".join(f"> *{l}*" for l in lines)
    return quote + (f"\n> \n> — **{reference}**" if reference else "")


def _cut(text: str, limit: int) -> str:
    return text if len(text) <= limit else text[: limit - 1] + "…"


def build_embeds(draft: dict, author: str, icon_url: str | None = None) -> list[discord.Embed]:
    week = draft.get("week") or default_week_label()
    header = discord.Embed(
        title=_cut(f"📢  {CHURCH_NAME} · Weekly Announcements", 256),
        description=f"**{_cut(week, 200)}**\n{DIVIDER}",
        colour=COLOR,
    )
    if LOGO_URL or icon_url:
        header.set_thumbnail(url=LOGO_URL or icon_url)

    embeds = [header]
    current = header
    items = parse_announcements(draft.get("announcements", ""))
    if not items:
        header.description += "\n*No announcements this week.*"

    for title, body in items:
        name = _cut(title, 256)
        value = _cut((body or "") + "\n​", 1024)  # ​ adds breathing room
        if len(current.fields) >= 25 or len(current) + len(name) + len(value) > 5000:
            current = discord.Embed(colour=COLOR)
            embeds.append(current)
        current.add_field(name=name, value=value, inline=False)

    for title, body in (
        ("🗓️  Upcoming Events", format_events(draft.get("events", ""))),
        ("🙏  Prayer & Care", format_prayer(draft.get("prayer", ""))),
        ("📖  Verse of the Week", format_verse(draft.get("verse", ""))),
    ):
        if body:
            embeds.append(discord.Embed(title=title, description=_cut(body, 4000), colour=COLOR))

    last = embeds[-1]
    last.set_footer(text=_cut(f"Posted by {author} · {CHURCH_NAME}", 2048), icon_url=LOGO_URL or icon_url)
    last.timestamp = dt.datetime.now(dt.timezone.utc)
    return embeds


def group_embeds(embeds: list[discord.Embed]) -> list[list[discord.Embed]]:
    """Discord allows 10 embeds / 6000 characters per message, so split if needed."""
    groups, current, size = [], [], 0
    for e in embeds:
        n = len(e)
        if current and (len(current) == 10 or size + n > 6000):
            groups.append(current)
            current, size = [], 0
        current.append(e)
        size += n
    if current:
        groups.append(current)
    return groups


def ping_content() -> tuple[str, discord.AllowedMentions]:
    msg = "📢 This week's announcements are here!"
    if PING in ("everyone", "here"):
        return f"@{PING} {msg}", discord.AllowedMentions(everyone=True, roles=False, users=False)
    if PING.isdigit():
        return f"<@&{PING}> {msg}", discord.AllowedMentions(everyone=False, roles=[discord.Object(int(PING))], users=False)
    return msg, discord.AllowedMentions.none()


def ping_description() -> str:
    if PING in ("everyone", "here"):
        return f"@{PING}"
    if PING.isdigit():
        return "the announcements role"
    return "nobody (pings are off)"


# ───────────────────────────── AI proofreading (Groq) ──────────────────────
PROOF_FIELDS = ("announcements", "events", "prayer")  # the week line and Bible verse are never touched
PROOF_PROMPT = """You are a careful copy editor for a church's weekly announcements.
Fix ONLY clear spelling, grammar, capitalization and punctuation mistakes.
Do NOT change: the meaning or tone; names of people, groups or places; dates, times, prices, phone numbers,
links or emails; emojis; Bible references; Korean or other non-English words; line breaks, blank lines,
list markers or the order of lines. Do not add, remove, summarize or reword content.
If a line is already correct, return it exactly as is.
You receive a JSON object. Return a JSON object with exactly the same keys, each value being the corrected text."""


class ProofreadError(Exception):
    pass


async def groq_proofread(draft: dict) -> dict:
    """Return a corrected copy of the draft. Fields that fail safety checks are left unchanged."""
    import aiohttp  # installed with discord.py

    payload_in = {k: draft.get(k, "") for k in PROOF_FIELDS if (draft.get(k) or "").strip()}
    if not payload_in:
        return dict(draft)
    body = {
        "model": GROQ_MODEL,
        "temperature": 0,
        "response_format": {"type": "json_object"},
        "messages": [
            {"role": "system", "content": PROOF_PROMPT},
            {"role": "user", "content": json.dumps(payload_in, ensure_ascii=False)},
        ],
    }
    if GROQ_MODEL.startswith("openai/gpt-oss"):
        body["reasoning_effort"] = "low"
    try:
        async with aiohttp.ClientSession(timeout=aiohttp.ClientTimeout(total=45)) as session:
            async with session.post(
                "https://api.groq.com/openai/v1/chat/completions",
                headers={"Authorization": f"Bearer {GROQ_API_KEY}"},
                json=body,
            ) as resp:
                if resp.status == 429:
                    raise ProofreadError("The free proofreading limit was reached. Try again in a little while.")
                if resp.status >= 400:
                    raise ProofreadError(f"The proofreading service returned an error ({resp.status}).")
                data = await resp.json()
        fixed = json.loads(data["choices"][0]["message"]["content"])
    except ProofreadError:
        raise
    except (aiohttp.ClientError, asyncio.TimeoutError, KeyError, ValueError, TypeError) as e:
        log.warning("Proofread failed: %s", e)
        raise ProofreadError("I couldn't reach the proofreading service right now.")

    result = dict(draft)
    for key, original in payload_in.items():
        new = fixed.get(key)
        if not isinstance(new, str) or not new.strip():
            continue
        new = new.strip()
        # Safety checks: keep the same lines and roughly the same length, or keep the original.
        same_lines = len(original.strip().splitlines()) == len(new.splitlines())
        ratio = len(new) / max(len(original), 1)
        if same_lines and 0.8 <= ratio <= 1.25:
            result[key] = new
        else:
            log.info("Proofread change to %s rejected by safety check", key)
    return result


def describe_changes(before: dict, after: dict, limit: int = 12) -> list[str]:
    changes = []
    for key in PROOF_FIELDS:
        a, b = (before.get(key) or "").split(), (after.get(key) or "").split()
        for op, i1, i2, j1, j2 in difflib.SequenceMatcher(a=a, b=b, autojunk=False).get_opcodes():
            if op == "equal":
                continue
            old, new = " ".join(a[i1:i2]), " ".join(b[j1:j2])
            if op == "replace":
                changes.append(f"~~{_cut(old, 60)}~~ → **{_cut(new, 60)}**")
            elif op == "insert":
                changes.append(f"added **{_cut(new, 60)}**")
            else:
                changes.append(f"removed ~~{_cut(old, 60)}~~")
    if len(changes) > limit:
        changes = changes[:limit] + [f"…and {len(changes) - limit} more"]
    return changes


# ───────────────────────────── Permissions ─────────────────────────────────
async def user_can_post(client: discord.Client, user: discord.abc.User) -> bool:
    """Admins (Manage Server) and the poster role. Works in the server and in DMs."""
    guild = client.get_guild(GUILD_ID)
    member = user if isinstance(user, discord.Member) and user.guild.id == GUILD_ID else None
    if member is None and guild is not None:
        member = guild.get_member(user.id)
        if member is None:
            try:
                member = await guild.fetch_member(user.id)
            except discord.HTTPException:
                return False
    if member is None:
        return False
    if POSTER_ROLE_ID and member.get_role(POSTER_ROLE_ID):
        return True
    return member.guild_permissions.manage_guild


# ───────────────────────────── Posting ─────────────────────────────────────
async def get_channel(client: discord.Client):
    return client.get_channel(CHANNEL_ID) or await client.fetch_channel(CHANNEL_ID)


def guild_icon(client: discord.Client) -> str | None:
    g = client.get_guild(GUILD_ID)
    return g.icon.url if g and g.icon else None


async def delete_old_posts(channel, bot_id: int, keep: set[int], known_ids: list[int]) -> int:
    """Remove last week's post: the IDs we saved, plus any other of our own messages."""
    targets = set(known_ids) - keep
    async for m in channel.history(limit=100):
        if m.author.id == bot_id and m.id not in keep:
            targets.add(m.id)
    removed = 0
    for mid in targets:
        try:
            await channel.get_partial_message(mid).delete()
            removed += 1
        except discord.NotFound:
            pass
        except discord.HTTPException as e:
            log.warning("Could not delete message %s: %s", mid, e)
    return removed


async def post_announcement(client: discord.Client, draft: dict, author: str) -> str:
    channel = await get_channel(client)
    groups = group_embeds(build_embeds(draft, author, guild_icon(client)))
    content, mentions = ping_content()

    # Post the new announcements first, so nothing is lost if Discord hiccups.
    new_messages = []
    for i, group in enumerate(groups):
        new_messages.append(
            await channel.send(
                content=content if i == 0 else None,
                embeds=group,
                allowed_mentions=mentions if i == 0 else discord.AllowedMentions.none(),
            )
        )

    state = load_state()
    keep = {m.id for m in new_messages}
    await delete_old_posts(channel, client.user.id, keep, state.get("message_ids", []))
    state.update(
        message_ids=list(keep),
        draft_posted=True,
        last_post_url=new_messages[0].jump_url,
        last_posted_at=dt.datetime.now(TZ).isoformat(timespec="minutes"),
        last_posted_by=author,
    )
    save_state(state)
    return new_messages[0].jump_url


# ───────────────────────────── Preview & buttons ───────────────────────────
PREVIEW_NOTE = (
    "👀 **Preview.** Look it over. **Post** sends it to <#{channel}>, pings {ping}, "
    "and replaces last week's announcements."
)
BUTTONS = {
    "post": ("Post", "✅", discord.ButtonStyle.success),
    "edit": ("Edit", "✏️", discord.ButtonStyle.primary),
    "fix": ("Fix spelling & grammar", "✨", discord.ButtonStyle.secondary),
    "orig": ("Use my original", "↩️", discord.ButtonStyle.secondary),
    "cancel": ("Cancel", None, discord.ButtonStyle.secondary),
}


class AnnounceButton(
    discord.ui.DynamicItem[discord.ui.Button],
    template=r"announce:(?P<action>post|edit|fix|orig|cancel):(?P<version>\d+)",
):
    """Buttons that keep working even if the bot restarts."""

    def __init__(self, action: str, version: int):
        label, emoji, style = BUTTONS[action]
        super().__init__(discord.ui.Button(label=label, emoji=emoji, style=style,
                                           custom_id=f"announce:{action}:{version}"))
        self.action, self.version = action, version

    @classmethod
    async def from_custom_id(cls, interaction, item, match):
        return cls(match["action"], int(match["version"]))

    async def callback(self, interaction: discord.Interaction):
        if not await user_can_post(interaction.client, interaction.user):
            return await interaction.response.send_message("Sorry, only the pastor and admins can do that.", ephemeral=True)

        state = load_state()
        if state.get("draft_version") != self.version:
            return await interaction.response.send_message(
                "This preview is out of date because a newer draft was sent after it. Use the newest preview.", ephemeral=True
            )
        draft = state.get("draft") or {}

        if self.action == "edit":
            return await interaction.response.send_modal(AnnouncementModal(draft))

        if self.action in ("fix", "orig"):
            return await self.proofread_or_restore(interaction, state, draft)

        if self.action == "cancel":
            return await interaction.response.edit_message(
                content="Cancelled. Nothing was posted. Your draft is saved for next time.", embeds=[], view=None
            )

        if state.get("draft_posted"):
            return await interaction.response.send_message(
                f"This was already posted ✅ {state.get('last_post_url', '')}", ephemeral=True
            )
        await interaction.response.edit_message(content="⏳ Posting…", embeds=[], view=None)
        try:
            url = await post_announcement(interaction.client, draft, interaction.user.display_name)
        except discord.Forbidden:
            return await interaction.edit_original_response(
                content="⚠️ I don't have permission to post or delete in the announcements channel. "
                        "Ask a server admin to check my channel permissions. Your draft is saved."
            )
        except discord.HTTPException as e:
            log.exception("Posting failed")
            return await interaction.edit_original_response(
                content=f"⚠️ Discord returned an error while posting ({e.status}). Your draft is saved, so try again."
            )
        await interaction.edit_original_response(
            content=f"✅ **Posted!** {url}\nLast week's announcements have been removed. 🙏"
        )


    async def proofread_or_restore(self, interaction: discord.Interaction, state: dict, draft: dict):
        ephemeral = bool(interaction.message and interaction.message.flags.ephemeral)
        if self.action == "orig":
            original = state.get("original_draft")
            if not original:
                return await interaction.response.send_message("I don't have the original saved anymore.", ephemeral=True)
            await interaction.response.edit_message(content="↩️ Switched back to your original wording.", embeds=[], view=None)
            version = store_draft(original)
            return await send_preview_followup(interaction, original, version, ephemeral=ephemeral)

        await interaction.response.edit_message(content="✨ Checking spelling and grammar…", embeds=[], view=None)
        try:
            fixed = await groq_proofread(draft)
        except ProofreadError as e:
            version = store_draft(draft)
            await interaction.edit_original_response(content=f"⚠️ {e}")
            return await send_preview_followup(interaction, draft, version, ephemeral=ephemeral,
                                               extra="Here's your preview, unchanged. You can still post it.")
        changes = describe_changes(draft, fixed)
        if not changes:
            await interaction.edit_original_response(content="✨ Checked. No mistakes found! 🎉")
            version = store_draft(draft)
            return await send_preview_followup(interaction, draft, version, ephemeral=ephemeral)

        await interaction.edit_original_response(content="✨ Checked. Here's what I'd fix:\n" + "\n".join(f"• {c}" for c in changes))
        version = store_draft(fixed)
        st = load_state()
        st["original_draft"] = draft
        save_state(st)
        await send_preview_followup(interaction, fixed, version, ephemeral=ephemeral, corrected=True,
                                    extra="**Corrected preview.** Tap **Use my original** if you prefer your wording.")


def preview_view(version: int, corrected: bool = False) -> discord.ui.View:
    view = discord.ui.View(timeout=None)
    actions = ["post", "edit"]
    if corrected:
        actions.append("orig")
    elif GROQ_API_KEY:
        actions.append("fix")
    actions.append("cancel")
    for action in actions:
        view.add_item(AnnounceButton(action, version))
    return view


def preview_parts(client, draft, author, version, corrected: bool = False):
    groups = group_embeds(build_embeds(draft, author, guild_icon(client)))
    note = PREVIEW_NOTE.format(channel=CHANNEL_ID, ping=ping_description())
    return note, groups, preview_view(version, corrected)


async def send_preview_followup(interaction: discord.Interaction, draft: dict, version: int, *,
                                ephemeral: bool, extra: str = "", corrected: bool = False):
    note, groups, view = preview_parts(interaction.client, draft, interaction.user.display_name, version, corrected)
    note = f"{extra}\n{note}".strip()
    for i, group in enumerate(groups):
        kwargs = dict(embeds=group, ephemeral=ephemeral)
        if i == 0:
            kwargs["content"] = note
        if i == len(groups) - 1:
            kwargs["view"] = view
        await interaction.followup.send(**kwargs)


async def preview_for_interaction(interaction: discord.Interaction, draft: dict, version: int, extra: str = ""):
    note, groups, view = preview_parts(interaction.client, draft, interaction.user.display_name, version)
    note = f"{extra}\n{note}".strip()
    send = interaction.followup.send if interaction.response.is_done() else None
    for i, group in enumerate(groups):
        kwargs = dict(embeds=group, ephemeral=True)
        if i == 0:
            kwargs["content"] = note
        if i == len(groups) - 1:
            kwargs["view"] = view
        if send is None:
            await interaction.response.send_message(**kwargs)
            send = interaction.followup.send
        else:
            await send(**kwargs)


async def preview_for_message(client: discord.Client, message: discord.Message, draft: dict, version: int, extra: str = ""):
    note, groups, view = preview_parts(client, draft, message.author.display_name, version)
    note = f"{extra}\n{note}".strip()
    for i, group in enumerate(groups):
        kwargs = dict(embeds=group)
        if i == len(groups) - 1:
            kwargs["view"] = view
        if i == 0:
            await message.reply(content=note, mention_author=False, **kwargs)
        else:
            await message.channel.send(**kwargs)


# ───────────────────────────── The form ────────────────────────────────────
class AnnouncementModal(discord.ui.Modal):
    def __init__(self, draft: dict):
        super().__init__(title="Weekly Announcements", timeout=None)

        def d(key, limit):
            v = (draft.get(key) or "").strip()
            return v[:limit] or None

        self.week = discord.ui.TextInput(label="Week of", default=d("week", 100), max_length=100,
                                         placeholder="e.g. Sunday, November 23, 2026")
        self.announcements = discord.ui.TextInput(
            label="Announcements", style=discord.TextStyle.paragraph, default=d("announcements", 4000),
            max_length=4000, placeholder="Title on the first line, details underneath. Leave a blank line between each one.")
        self.events = discord.ui.TextInput(
            label="Upcoming events (optional)", style=discord.TextStyle.paragraph, default=d("events", 4000),
            required=False, max_length=4000, placeholder="One per line, e.g.  Sun 11/30 – Thanksgiving potluck after service")
        self.prayer = discord.ui.TextInput(
            label="Prayer requests (optional)", style=discord.TextStyle.paragraph, default=d("prayer", 4000),
            required=False, max_length=4000, placeholder="One per line")
        self.verse = discord.ui.TextInput(
            label="Verse of the week (optional)", style=discord.TextStyle.paragraph, default=d("verse", 4000),
            required=False, max_length=4000, placeholder="Verse text, then the reference on its own last line")
        for item in (self.week, self.announcements, self.events, self.prayer, self.verse):
            self.add_item(item)

    async def on_submit(self, interaction: discord.Interaction):
        draft = {k: str(getattr(self, k).value or "").strip() for k in FORM_FIELDS}
        version = store_draft(draft)
        await preview_for_interaction(interaction, draft, version)

    async def on_error(self, interaction: discord.Interaction, error: Exception):
        log.exception("Form error", exc_info=error)
        await _reply(interaction, "⚠️ Something went wrong with the form. Please try again.")


async def _reply(interaction: discord.Interaction, text: str):
    if interaction.response.is_done():
        await interaction.followup.send(text, ephemeral=True)
    else:
        await interaction.response.send_message(text, ephemeral=True)


# ───────────────────────────── Weekly reminder ─────────────────────────────
REMINDER_TEXT = (
    "Hi Pastor! 👋 It's time for this week's announcements.\n\n"
    "**Just reply to this message** with them: paste or type them, or attach a Word document.\n"
    "Or tap a button below to use the form. I'll show you a preview before anything is posted. 🙏"
)


def posted_recently(state: dict, days: int = 5) -> bool:
    """True if announcements were already posted this week (so no reminder is needed)."""
    when = state.get("last_posted_at")
    if not when:
        return False
    try:
        return dt.datetime.now(TZ) - dt.datetime.fromisoformat(when) < dt.timedelta(days=days)
    except ValueError:
        return False


class FormButton(discord.ui.DynamicItem[discord.ui.Button], template=r"announce:form:(?P<mode>last|blank)"):
    def __init__(self, mode: str):
        label, emoji = ("Start from last week", "📝") if mode == "last" else ("Blank form", "📄")
        style = discord.ButtonStyle.primary if mode == "last" else discord.ButtonStyle.secondary
        super().__init__(discord.ui.Button(label=label, emoji=emoji, style=style, custom_id=f"announce:form:{mode}"))
        self.mode = mode

    @classmethod
    async def from_custom_id(cls, interaction, item, match):
        return cls(match["mode"])

    async def callback(self, interaction: discord.Interaction):
        if not await user_can_post(interaction.client, interaction.user):
            return await interaction.response.send_message("Sorry, only the pastor and admins can do that.", ephemeral=True)
        draft = {} if self.mode == "blank" else dict(load_state().get("draft") or {})
        draft["week"] = default_week_label()
        await interaction.response.send_modal(AnnouncementModal(draft))


def reminder_view() -> discord.ui.View:
    view = discord.ui.View(timeout=None)
    view.add_item(FormButton("last"))
    view.add_item(FormButton("blank"))
    return view


# ───────────────────────────── Bot ─────────────────────────────────────────
HELP_TEXT = (
    "Hi! 👋 Send me this week's announcements and I'll format them for you.\n"
    "• **Paste or type them** right here, or **attach a Word document**.\n"
    "• Put each announcement's title on its own line with details under it, and leave a blank line between announcements.\n"
    "• Optional sections: start a line with **Events**, **Prayer Requests**, or **Verse**.\n"
    "I'll show you a preview before anything is posted."
)


class AnnounceBot(discord.Client):
    def __init__(self):
        intents = discord.Intents.default()
        # DMs to the bot are readable without special permission. Reading a server
        # channel needs the "Message Content Intent", so only ask for it if a drafts channel is set.
        intents.message_content = bool(DRAFTS_CHANNEL_ID)
        super().__init__(intents=intents)
        self.tree = app_commands.CommandTree(self)

    async def setup_hook(self):
        self.add_dynamic_items(AnnounceButton, FormButton)
        if REMINDER_USER_IDS:
            self.weekly_reminder.start()
        guild = discord.Object(GUILD_ID)
        self.tree.copy_global_to(guild=guild)
        await self.tree.sync(guild=guild)  # server-only sync = commands appear instantly

    async def on_ready(self):
        log.info("Logged in as %s. Announcements: %s, drafts: %s, DMs: %s", self.user, CHANNEL_ID,
                 DRAFTS_CHANNEL_ID or "off", ALLOW_DMS)
        if REMINDER_USER_IDS:
            log.info("Reminder: every %s at %s to %s", _DAYS[REMINDER_WEEKDAY].title(),
                     REMINDER_AT.strftime("%I:%M %p"), REMINDER_USER_IDS)

    @tasks.loop(time=REMINDER_AT)
    async def weekly_reminder(self):
        if dt.datetime.now(TZ).weekday() == REMINDER_WEEKDAY:
            await self.send_reminders(REMINDER_USER_IDS)

    @weekly_reminder.before_loop
    async def _before_reminder(self):
        await self.wait_until_ready()

    async def send_reminders(self, user_ids: list[int], force: bool = False) -> int:
        if not force and posted_recently(load_state()):
            log.info("Announcements already posted this week; skipping reminder.")
            return 0
        sent = 0
        for uid in user_ids:
            try:
                user = self.get_user(uid) or await self.fetch_user(uid)
                await user.send(REMINDER_TEXT, view=reminder_view())
                sent += 1
            except discord.HTTPException as e:
                log.warning("Could not DM reminder to %s: %s", uid, e)
        return sent

    async def on_message(self, message: discord.Message):
        if message.author.bot:
            return
        is_dm = isinstance(message.channel, discord.DMChannel)
        in_drafts = DRAFTS_CHANNEL_ID and message.channel.id == DRAFTS_CHANNEL_ID
        if not ((is_dm and ALLOW_DMS) or in_drafts):
            return
        if not await user_can_post(self, message.author):
            if is_dm:
                await message.reply("Hi! I only take announcements from the pastor and server admins. 🙏")
            return

        parts, notes = [message.content], []
        for att in message.attachments:
            try:
                parts.append(await attachment_to_text(att))
            except UnreadableFile as e:
                notes.append(f"ℹ️ {e}")
        text = "\n\n".join(p for p in parts if p and p.strip()).strip()

        if not text or (len(text) < 15 and not message.attachments):
            if is_dm or notes:
                await message.reply("\n".join(notes) or HELP_TEXT, mention_author=False)
            return

        draft = parse_document(text)
        if not any(draft[k] for k in ("announcements", "events", "prayer", "verse")):
            await message.reply("I couldn't find any announcements in that. " + HELP_TEXT, mention_author=False)
            return
        version = store_draft(draft)
        try:
            await message.add_reaction("👀")
        except discord.HTTPException:
            pass
        await preview_for_message(self, message, draft, version, extra="\n".join(notes))


bot = AnnounceBot()


async def can_post(interaction: discord.Interaction) -> bool:
    return await user_can_post(interaction.client, interaction.user)


@bot.tree.command(name="announce", description="Write and post this week's announcements")
@app_commands.describe(
    file="Optional: a Word document (.docx) with the announcements",
    start_fresh="Start with a blank form instead of last week's text",
)
@app_commands.guild_only()
@app_commands.check(can_post)
async def announce(interaction: discord.Interaction, file: discord.Attachment | None = None, start_fresh: bool = False):
    if file is not None:
        await interaction.response.defer(ephemeral=True, thinking=True)
        try:
            draft = parse_document(await attachment_to_text(file))
        except UnreadableFile as e:
            return await interaction.followup.send(f"⚠️ {e}", ephemeral=True)
        version = store_draft(draft)
        return await preview_for_interaction(interaction, draft, version)

    state = load_state()
    draft = {} if start_fresh else dict(state.get("draft") or {})
    if start_fresh or state.get("draft_posted", True) or not draft.get("week"):
        draft["week"] = default_week_label()
    await interaction.response.send_modal(AnnouncementModal(draft))


@bot.tree.command(name="announce-remove", description="Take down the current announcements post")
@app_commands.guild_only()
@app_commands.check(can_post)
async def announce_remove(interaction: discord.Interaction):
    await interaction.response.defer(ephemeral=True)
    channel = await get_channel(bot)
    state = load_state()
    removed = await delete_old_posts(channel, bot.user.id, set(), state.get("message_ids", []))
    state["message_ids"] = []
    state.pop("last_posted_at", None)  # nothing is posted now, so the weekly reminder should go out
    save_state(state)
    await interaction.followup.send(f"🗑️ Removed {removed} message(s) from <#{CHANNEL_ID}>.", ephemeral=True)


@bot.tree.command(name="announce-test-reminder", description="Send yourself the weekly reminder DM to see what it looks like")
@app_commands.guild_only()
@app_commands.check(can_post)
async def announce_test_reminder(interaction: discord.Interaction):
    sent = await bot.send_reminders([interaction.user.id], force=True)
    who = ", ".join(f"<@{u}>" for u in REMINDER_USER_IDS) or "nobody yet (set REMINDER_USER_IDS)"
    await interaction.response.send_message(
        ("📬 Check your DMs!" if sent else "⚠️ I couldn't DM you. Are DMs from server members turned on?")
        + f"\nThe real reminder goes to {who} every {_DAYS[REMINDER_WEEKDAY].title()} at {REMINDER_AT:%I:%M %p}.",
        ephemeral=True,
    )


@bot.tree.error
async def on_app_command_error(interaction: discord.Interaction, error: app_commands.AppCommandError):
    if isinstance(error, app_commands.CheckFailure):
        await _reply(interaction, "Sorry, only the pastor and server admins can post announcements.")
    else:
        log.exception("Command error", exc_info=error)
        await _reply(interaction, "⚠️ Something went wrong. Please try again.")


def main():
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s: %(message)s")
    missing = [n for n, v in (("DISCORD_TOKEN", TOKEN), ("GUILD_ID", GUILD_ID), ("ANNOUNCE_CHANNEL_ID", CHANNEL_ID)) if not v]
    if missing:
        raise SystemExit(f"Missing settings in .env: {', '.join(missing)}")
    bot.run(TOKEN, log_handler=None)


if __name__ == "__main__":
    main()
