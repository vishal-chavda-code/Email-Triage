"""
Monday Morning Email Triage Tool
Connects to local Outlook via COM, summarises threads, and uses an
OpenAI-compatible LLM API to identify threads where you owe a response
or have open action items.
"""

import argparse
import json
import logging
import os
import sys
from datetime import datetime, timedelta

from openai import OpenAI
from dotenv import load_dotenv

load_dotenv()

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("triage")

# ---------------------------------------------------------------------------
# Outlook helpers
# ---------------------------------------------------------------------------

# Outlook message class constants
NORMAL_MESSAGE_CLASS = "IPM.Note"
ALLOWED_MESSAGE_CLASSES = {
    "IPM.Note",
    "IPM.Note.SMIME",
    "IPM.Note.SMIME.MultipartSigned",
}

# Subject prefixes / patterns that indicate automated junk
AUTO_SUBJECT_PREFIXES = (
    "automatic reply:",
    "auto-reply:",
    "out of office:",
    "undeliverable:",
    "delivery status notification",
    "read:",
    "not read:",
)


def connect_outlook():
    """Return (outlook_app, my_email, my_aliases)."""
    import win32com.client

    outlook = win32com.client.Dispatch("Outlook.Application")
    namespace = outlook.GetNamespace("MAPI")
    my_email = namespace.CurrentUser.AddressEntry.GetExchangeUser()
    if my_email:
        my_email = my_email.PrimarySmtpAddress.lower()
    else:
        # Fallback for non-Exchange accounts
        my_email = namespace.Accounts.Item(1).SmtpAddress.lower()

    aliases_env = os.getenv("EMAIL_ALIASES", "")
    aliases = {a.strip().lower() for a in aliases_env.split(",") if a.strip()}
    aliases.add(my_email)

    log.info("Outlook connected — identity: %s  (aliases: %s)", my_email, aliases)
    return outlook, namespace, my_email, aliases


def _resolve_sender(mail_item):
    """Best-effort extraction of sender SMTP address."""
    try:
        sender_type = mail_item.SenderEmailType
        if sender_type == "EX":
            sender = mail_item.Sender.GetExchangeUser()
            if sender:
                return sender.PrimarySmtpAddress.lower()
        return (mail_item.SenderEmailAddress or "").lower()
    except Exception:
        return (getattr(mail_item, "SenderEmailAddress", "") or "").lower()


def _extract_recipients(mail_item):
    """Return set of recipient SMTP addresses."""
    addrs = set()
    try:
        for recip in mail_item.Recipients:
            try:
                ae = recip.AddressEntry
                if ae.AddressEntryUserType in (0, 5):  # Exchange / SMTP
                    exu = ae.GetExchangeUser()
                    if exu:
                        addrs.add(exu.PrimarySmtpAddress.lower())
                        continue
                addrs.add(ae.Address.lower())
            except Exception:
                pass
    except Exception:
        pass
    return addrs


def is_junk(mail_item):
    """Return True if the mail should be filtered out."""
    msg_class = getattr(mail_item, "MessageClass", "")
    if msg_class not in ALLOWED_MESSAGE_CLASSES:
        return True
    subject = (getattr(mail_item, "Subject", "") or "").lower()
    if any(subject.startswith(p) for p in AUTO_SUBJECT_PREFIXES):
        return True
    # Distribution-list blasts heuristic: many recipients
    try:
        if mail_item.Recipients.Count > 25:
            return True
    except Exception:
        pass
    return False


def pull_emails(namespace, days):
    """Pull Inbox + Sent Items messages from the last *days* days."""
    cutoff = datetime.now() - timedelta(days=days)
    cutoff_str = cutoff.strftime("%m/%d/%Y %H:%M %p")

    messages = []
    for folder_id in (6, 5):  # 6=Inbox, 5=SentMail
        folder = namespace.GetDefaultFolder(folder_id)
        items = folder.Items
        items.Sort("[ReceivedTime]", True)
        restriction = f"[ReceivedTime] >= '{cutoff_str}'"
        restricted = items.Restrict(restriction)
        count = 0
        for item in restricted:
            if is_junk(item):
                continue
            messages.append(item)
            count += 1
        log.info(
            "Folder %s: %d messages after filtering (last %d days)",
            "Inbox" if folder_id == 6 else "Sent",
            count,
            days,
        )
    log.info("Total messages pulled: %d", len(messages))
    return messages


# ---------------------------------------------------------------------------
# Threading / summary
# ---------------------------------------------------------------------------


def build_thread_summaries(messages, my_aliases):
    """Group messages by ConversationTopic and build summary dicts."""
    threads: dict[str, list] = {}
    for msg in messages:
        topic = getattr(msg, "ConversationTopic", None) or getattr(msg, "Subject", "")
        topic = (topic or "").strip()
        if not topic:
            continue
        threads.setdefault(topic, []).append(msg)

    summaries = []
    for topic, msgs in threads.items():
        msgs.sort(key=lambda m: getattr(m, "ReceivedTime", datetime.min))
        last = msgs[-1]

        sender = _resolve_sender(last)
        participants = set()
        for m in msgs:
            participants.add(_resolve_sender(m))
            participants |= _extract_recipients(m)
        participants.discard("")

        body = (getattr(last, "Body", "") or "")[:500]

        last_from_me = sender in my_aliases

        # Check whether I ever replied in the thread
        my_msgs = [m for m in msgs if _resolve_sender(m) in my_aliases]
        my_last_action = "reply" if my_msgs and my_msgs[-1] == last else "none"
        if my_msgs and my_msgs[-1] != last:
            my_last_action = "earlier_reply"

        # Count how many others replied after my last message
        replies_after_me = 0
        if my_msgs:
            last_my_idx = msgs.index(my_msgs[-1])
            replies_after_me = len([
                m for m in msgs[last_my_idx + 1:]
                if _resolve_sender(m) not in my_aliases
            ])

        # Skip threads where the last message is mine and nobody replied after
        if last_from_me and my_last_action == "reply":
            continue

        summaries.append(
            {
                "topic": topic,
                "participants": sorted(participants),
                "last_message_date": str(getattr(last, "ReceivedTime", "")),
                "last_sender": sender,
                "last_from_me": last_from_me,
                "my_last_action": my_last_action,
                "replies_after_me": replies_after_me,
                "body_preview": body,
                "has_attachment": bool(getattr(last, "Attachments", None) and last.Attachments.Count > 0),
                "message_count": len(msgs),
            }
        )

    log.info("Threads formed: %d  (after skipping ball-not-in-my-court)", len(summaries))
    return summaries


# ---------------------------------------------------------------------------
# LLM interaction
# ---------------------------------------------------------------------------

SYSTEM_PROMPT = """\
You are an executive assistant performing a Monday-morning email triage.
You will receive a JSON array of email thread summaries.  For each thread,
decide whether the user owes a response or has an open action item.

Key fields to consider:
- "my_last_action": "earlier_reply" means the user already replied earlier in the thread.
- "replies_after_me": how many other people replied after the user's last message.
  If the user asked a question and multiple people have already answered
  (replies_after_me >= 1), the loop is likely closed — omit these unless the
  body_preview suggests the replies didn't actually resolve things.
- "last_from_me": if true and replies_after_me > 0, others responded to the user —
  check whether the user still needs to act on those responses.

Return ONLY a JSON array (no markdown fences, no commentary) where each
element has these keys:
  - "topic": the conversation topic string (verbatim from input)
  - "urgency": one of "high", "medium", or "low"
  - "action": a single-sentence description of what the user should do

Omit threads where the user does NOT owe any action.
Sort the array by urgency (high first).
"""

TOKEN_BUDGET = 30_000
# Rough estimate: 1 token ≈ 4 chars
CHAR_BUDGET = TOKEN_BUDGET * 4


def _batch_summaries(summaries):
    """Split summaries into batches that fit within the token budget."""
    batches, current, current_size = [], [], 0
    overhead = len(SYSTEM_PROMPT) + 200  # system + framing
    for s in summaries:
        chunk = json.dumps(s)
        size = len(chunk)
        if current and (current_size + size + overhead > CHAR_BUDGET):
            batches.append(current)
            current, current_size = [], 0
        current.append(s)
        current_size += size
    if current:
        batches.append(current)
    return batches


def call_llm(summaries):
    """Send thread summaries to an OpenAI-compatible API and return parsed action items."""
    client = OpenAI(
        api_key=os.getenv("LLM_API_KEY"),
        base_url=os.getenv("LLM_BASE_URL", "https://api.openai.com/v1"),
    )
    model = os.getenv("LLM_MODEL", "gpt-4o")
    batches = _batch_summaries(summaries)
    log.info("LLM batches: %d  (total threads: %d)  model: %s", len(batches), len(summaries), model)

    all_actions = []
    for i, batch in enumerate(batches, 1):
        log.info("Sending batch %d/%d  (%d threads)", i, len(batches), len(batch))
        payload = json.dumps(batch, default=str)
        response = client.chat.completions.create(
            model=model,
            max_tokens=4096,
            messages=[
                {"role": "system", "content": SYSTEM_PROMPT},
                {"role": "user", "content": payload},
            ],
        )
        text = response.choices[0].message.content.strip()
        # Strip markdown fences if the model wraps them
        if text.startswith("```"):
            text = text.split("\n", 1)[1]
            if text.endswith("```"):
                text = text[: text.rfind("```")]
        try:
            actions = json.loads(text)
        except json.JSONDecodeError:
            log.error("Failed to parse LLM response for batch %d:\n%s", i, text[:500])
            continue
        all_actions.extend(actions)

    return all_actions


# ---------------------------------------------------------------------------
# Output
# ---------------------------------------------------------------------------


def write_markdown(actions, output_path="triage_output.md"):
    """Write a grouped-by-urgency markdown digest."""
    grouped = {"high": [], "medium": [], "low": []}
    for a in actions:
        grouped.get(a.get("urgency", "low"), grouped["low"]).append(a)

    lines = [
        f"# Monday Triage — {datetime.now().strftime('%Y-%m-%d %H:%M')}",
        "",
    ]

    for level in ("high", "medium", "low"):
        items = grouped[level]
        emoji = {"high": "!!!", "medium": "!!", "low": "!"}[level]
        lines.append(f"## {level.upper()}  ({emoji})")
        lines.append("")
        if not items:
            lines.append("_No items._")
            lines.append("")
            continue
        for item in items:
            lines.append(f"- **{item['topic']}**")
            lines.append(f"  {item.get('action', '')}")
            lines.append("")

    content = "\n".join(lines)
    with open(output_path, "w", encoding="utf-8") as f:
        f.write(content)
    log.info("Digest written to %s  (%d action items)", output_path, len(actions))


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------


def main():
    parser = argparse.ArgumentParser(description="Monday morning email triage")
    parser.add_argument("--days", type=int, default=14, help="Look-back window in days (default: 14)")
    parser.add_argument("--dry-run", action="store_true", help="Output thread JSON without calling the LLM")
    parser.add_argument("-o", "--output", default="triage_output.md", help="Output markdown file path")
    args = parser.parse_args()

    if not args.dry_run and not os.getenv("LLM_API_KEY"):
        log.error("LLM_API_KEY not set. Use --dry-run or set the variable.")
        sys.exit(1)

    outlook, namespace, my_email, my_aliases = connect_outlook()
    messages = pull_emails(namespace, args.days)
    summaries = build_thread_summaries(messages, my_aliases)

    if args.dry_run:
        print(json.dumps(summaries, indent=2, default=str))
        log.info("Dry-run complete — %d thread summaries printed.", len(summaries))
        return

    actions = call_llm(summaries)
    write_markdown(actions, args.output)
    print(f"\nDone — see {args.output}")


if __name__ == "__main__":
    main()
