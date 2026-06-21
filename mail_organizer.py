#!/usr/bin/env python3
"""
Apple Mail Mass Organizer
Automatically sorts inbox mail into labeled folders, flags important messages,
detects duplicates, and runs bulk cleanup rules.

Uses Python for rule matching and JXA (JavaScript for Automation) to control Mail.app.

Compatible with Apple Mail 16.x on macOS Ventura (13), Sonoma (14), Sequoia (15),
and Tahoe (26). Tested on macOS 26.5 with Mail 16.0.

Usage:
  # Preview what would happen (default dry-run):
  python3 ~/scripts/mail_organizer/mail_organizer.py

  # Apply sorting rules to inbox:
  python3 ~/scripts/mail_organizer/mail_organizer.py --apply

  # Create configured folders only (fast — no inbox scan):
  python3 ~/scripts/mail_organizer/mail_organizer.py --folders-only --apply

  # Create configured folders, then organize:
  python3 ~/scripts/mail_organizer/mail_organizer.py --create-folders --apply

  # Run cleanup rules only (archive/delete old mail in category folders):
  python3 ~/scripts/mail_organizer/mail_organizer.py --cleanup-only --apply

  # Limit to one account:
  python3 ~/scripts/mail_organizer/mail_organizer.py --account iCloud --apply

  # Custom rules file:
  python3 ~/scripts/mail_organizer/mail_organizer.py --config ~/my_rules.json --apply
"""

from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys
from collections import defaultdict
from datetime import datetime, timedelta, timezone
from email.utils import parseaddr
from typing import Any

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
BRIDGE_SCRIPT = os.path.join(SCRIPT_DIR, "mail_bridge.js")
DEFAULT_CONFIG = os.path.join(SCRIPT_DIR, "rules.json")


class MailBridgeError(RuntimeError):
    pass


def expand(path: str) -> str:
    return os.path.expanduser(path)


def run_bridge(operation: str, payload: dict | None = None) -> Any:
    args = ["osascript", "-l", "JavaScript", BRIDGE_SCRIPT, operation]
    if payload is not None:
        args.append(json.dumps(payload))
    proc = subprocess.run(args, capture_output=True, text=True)
    if proc.returncode != 0:
        stderr = proc.stderr.strip() or proc.stdout.strip()
        raise MailBridgeError(f"Mail bridge failed ({operation}): {stderr}")
    raw = proc.stdout.strip()
    if not raw:
        return None
    try:
        return json.loads(raw)
    except json.JSONDecodeError:
        return raw


def load_config(path: str) -> dict:
    with open(path, encoding="utf-8") as fh:
        return json.load(fh)


def parse_date(value: str) -> datetime | None:
    if not value:
        return None
    try:
        dt = datetime.fromisoformat(value.replace("Z", "+00:00"))
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=timezone.utc)
        return dt
    except ValueError:
        return None


def extract_domain(sender: str) -> str:
    _, addr = parseaddr(sender)
    if "@" not in addr:
        lowered = sender.lower()
        match = re.search(r"[\w.-]+\.[a-z]{2,}", lowered)
        return match.group(0) if match else ""
    return addr.split("@", 1)[1].lower()


def normalize_text(value: str) -> str:
    return (value or "").strip().lower()


def condition_needs_source(conditions: list[dict]) -> bool:
    return any(c.get("type") == "header_contains" for c in conditions)


def all_rules_need_source(rules: list[dict]) -> bool:
    for rule in rules:
        if not rule.get("enabled", True):
            continue
        if condition_needs_source(rule.get("conditions", [])):
            return True
    return False


def match_condition(message: dict, condition: dict, now: datetime) -> bool:
    ctype = condition.get("type", "")
    value = condition.get("value", "")
    subject = normalize_text(message.get("subject", ""))
    sender = normalize_text(message.get("sender", ""))
    domain = extract_domain(message.get("sender", ""))
    msg_date = parse_date(message.get("date_received", ""))

    if ctype == "sender_contains":
        return normalize_text(value) in sender
    if ctype == "sender_matches":
        return bool(re.search(value, message.get("sender", ""), re.IGNORECASE))
    if ctype == "subject_contains":
        return normalize_text(value) in subject
    if ctype == "subject_matches":
        return bool(re.search(value, message.get("subject", ""), re.IGNORECASE))
    if ctype == "domain":
        return domain == normalize_text(value) or domain.endswith("." + normalize_text(value))
    if ctype == "date_older_than_days":
        if not msg_date:
            return False
        cutoff = now - timedelta(days=int(value))
        return msg_date < cutoff
    if ctype == "date_newer_than_days":
        if not msg_date:
            return False
        cutoff = now - timedelta(days=int(value))
        return msg_date >= cutoff
    if ctype == "is_flagged":
        return bool(message.get("flagged")) == bool(value)
    if ctype == "header_contains":
        source = message.get("source", "")
        return normalize_text(value) in normalize_text(source)
    if ctype == "sender_domain_in":
        allowed = {normalize_text(v) for v in value} if isinstance(value, list) else {normalize_text(value)}
        return domain in allowed
    return False


def rule_matches(message: dict, rule: dict, now: datetime) -> bool:
    conditions = rule.get("conditions", [])
    if not conditions:
        return False
    mode = rule.get("match", "any")
    results = [match_condition(message, cond, now) for cond in conditions]
    return all(results) if mode == "all" else any(results)


def build_action_records(message: dict, action: dict) -> dict:
    record = {
        "type": action["type"],
        "account": message["account"],
        "mailbox": message["mailbox"],
        "id": message["id"],
        "subject": message.get("subject", ""),
        "sender": message.get("sender", ""),
    }
    if action["type"] in ("move",):
        record["folder"] = action["folder"]
    return record


def sort_rules(rules: list[dict]) -> list[dict]:
    return sorted(
        [r for r in rules if r.get("enabled", True)],
        key=lambda r: int(r.get("priority", 0)),
        reverse=True,
    )


def plan_inbox_actions(messages: list[dict], rules: list[dict], stop_on_first_match: bool) -> tuple[list[dict], list[dict]]:
    now = datetime.now(timezone.utc)
    planned: list[dict] = []
    matches: list[dict] = []
    ordered_rules = sort_rules(rules)

    for message in messages:
        matched_rule = None
        for rule in ordered_rules:
            if rule_matches(message, rule, now):
                matched_rule = rule
                break
        if not matched_rule:
            continue

        rule_actions = []
        for action in matched_rule.get("actions", []):
            rule_actions.append(build_action_records(message, action))

        if not rule_actions:
            continue

        matches.append(
            {
                "rule": matched_rule["name"],
                "account": message["account"],
                "id": message["id"],
                "subject": message.get("subject", ""),
                "sender": message.get("sender", ""),
                "actions": [a["type"] for a in rule_actions],
            }
        )
        planned.extend(rule_actions)

        if stop_on_first_match:
            continue

    return planned, matches


def plan_cleanup_actions(messages: list[dict], cleanup_rules: list[dict]) -> tuple[list[dict], list[dict]]:
    now = datetime.now(timezone.utc)
    planned: list[dict] = []
    matches: list[dict] = []

    for rule in cleanup_rules:
        if not rule.get("enabled", True):
            continue
        target_mailbox = rule.get("mailbox")
        if not target_mailbox:
            continue

        for message in messages:
            if message.get("mailbox") != target_mailbox:
                continue
            if not rule_matches(message, rule, now):
                continue

            rule_actions = [build_action_records(message, action) for action in rule.get("actions", [])]
            if not rule_actions:
                continue

            matches.append(
                {
                    "rule": rule["name"],
                    "account": message["account"],
                    "id": message["id"],
                    "subject": message.get("subject", ""),
                    "sender": message.get("sender", ""),
                    "actions": [a["type"] for a in rule_actions],
                }
            )
            planned.extend(rule_actions)

    return planned, matches


def duplicate_key(message: dict) -> str:
    msg_id = normalize_text(message.get("message_id", ""))
    if msg_id:
        return f"mid:{msg_id}"
    subject = normalize_text(message.get("subject", ""))
    sender = normalize_text(message.get("sender", ""))
    date = message.get("date_received", "")[:16]
    return f"fallback:{subject}|{sender}|{date}"


def plan_duplicate_actions(messages: list[dict], settings: dict) -> tuple[list[dict], list[dict]]:
    dup_settings = settings.get("duplicate_detection", {})
    if not dup_settings.get("enabled", False):
        return [], []

    keep_mode = dup_settings.get("keep", "newest")
    action_type = dup_settings.get("action", "delete")
    groups: dict[str, list[dict]] = defaultdict(list)

    for message in messages:
        groups[duplicate_key(message)].append(message)

    planned: list[dict] = []
    matches: list[dict] = []

    for key, group in groups.items():
        if len(group) < 2:
            continue

        def sort_key(msg: dict) -> datetime:
            dt = parse_date(msg.get("date_received", ""))
            return dt or datetime.min.replace(tzinfo=timezone.utc)

        group_sorted = sorted(group, key=sort_key, reverse=(keep_mode == "newest"))
        keeper = group_sorted[0]
        duplicates = group_sorted[1:]

        for dup in duplicates:
            action = {
                "type": action_type,
                "account": dup["account"],
                "mailbox": dup["mailbox"],
                "id": dup["id"],
                "subject": dup.get("subject", ""),
                "sender": dup.get("sender", ""),
            }
            if action_type == "move":
                action["folder"] = dup_settings.get("folder", "Trash")

            planned.append(action)
            matches.append(
                {
                    "rule": "duplicate_detection",
                    "account": dup["account"],
                    "id": dup["id"],
                    "subject": dup.get("subject", ""),
                    "sender": dup.get("sender", ""),
                    "actions": [action_type],
                    "kept_id": keeper["id"],
                    "duplicate_key": key,
                }
            )

    return planned, matches


def dedupe_actions(actions: list[dict]) -> list[dict]:
    seen: set[tuple] = set()
    unique: list[dict] = []
    for action in actions:
        key = (action["account"], action["mailbox"], action["id"], action["type"], action.get("folder"))
        if key in seen:
            continue
        seen.add(key)
        unique.append(action)
    return unique


def write_log(path: str, entry: dict) -> None:
    path = expand(path)
    history = []
    if os.path.exists(path):
        try:
            with open(path, encoding="utf-8") as fh:
                history = json.load(fh)
        except (json.JSONDecodeError, OSError):
            history = []
    history.append(entry)
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(history[-200:], fh, indent=2)


def print_summary(title: str, matches: list[dict], actions: list[dict], dry_run: bool) -> None:
    mode = "DRY RUN" if dry_run else "APPLIED"
    print(f"\n=== {title} ({mode}) ===")
    print(f"Matched messages: {len(matches)}")
    print(f"Planned actions:  {len(actions)}")

    by_rule: dict[str, int] = defaultdict(int)
    for item in matches:
        by_rule[item["rule"]] += 1
    if by_rule:
        print("By rule:")
        for rule_name, count in sorted(by_rule.items(), key=lambda kv: (-kv[1], kv[0])):
            print(f"  - {rule_name}: {count}")

    preview_limit = 15
    if matches:
        print(f"\nSample matches (up to {preview_limit}):")
        for item in matches[:preview_limit]:
            subj = (item.get("subject") or "")[:70]
            acts = ", ".join(item.get("actions", []))
            print(f"  [{item['rule']}] {acts} :: {subj}")


def ensure_folders(config: dict, accounts: list[str], dry_run: bool) -> None:
    folders = config.get("folders", [])
    if not folders:
        return
    if dry_run:
        print(f"Would ensure folders exist: {', '.join(folders)}")
        return
    result = run_bridge("ensure_folders", {"accounts": accounts, "folders": folders})
    created = result.get("created", [])
    existing = result.get("existing", [])
    print(f"Folders ready. Created: {len(created)}, already existed: {len(existing)}")


def fetch_for_rules(config: dict, accounts: list[str], mailboxes: list[str], rules: list[dict], limit: int) -> list[dict]:
    include_source = all_rules_need_source(rules)
    all_messages: list[dict] = []
    for mailbox in mailboxes:
        payload = {
            "accounts": accounts,
            "mailbox": mailbox,
            "include_source": include_source,
            "limit": limit,
        }
        all_messages.extend(run_bridge("fetch_messages", payload))
    return all_messages


def apply_actions(actions: list[dict], dry_run: bool) -> dict:
    if not actions:
        return {"applied": 0, "skipped": 0, "errors": []}
    return run_bridge("apply_actions", {"actions": actions, "dry_run": dry_run})


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Organize Apple Mail inbox with configurable rules.")
    parser.add_argument("--config", default=DEFAULT_CONFIG, help="Path to rules JSON config")
    parser.add_argument("--apply", action="store_true", help="Apply actions (default is dry-run)")
    parser.add_argument("--create-folders", action="store_true", help="Create configured folders before organizing")
    parser.add_argument("--folders-only", action="store_true", help="Only create folders; skip inbox scan")
    parser.add_argument("--cleanup-only", action="store_true", help="Only run cleanup rules on category folders")
    parser.add_argument("--duplicates-only", action="store_true", help="Only run duplicate detection")
    parser.add_argument("--account", action="append", default=[], help="Limit to specific Mail account (repeatable)")
    parser.add_argument("--limit", type=int, default=0, help="Max messages per mailbox (0 = all)")
    parser.add_argument("--no-duplicates", action="store_true", help="Disable duplicate detection")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    config = load_config(expand(args.config))
    settings = config.get("settings", {})
    dry_run = not args.apply
    if args.apply:
        settings["dry_run"] = False
    else:
        settings["dry_run"] = settings.get("dry_run", True)

    accounts = args.account or settings.get("accounts", [])
    if args.no_duplicates:
        settings.setdefault("duplicate_detection", {})["enabled"] = False

    try:
        version_info = run_bridge("mail_version")
        account_list = run_bridge("list_accounts")
    except MailBridgeError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        print("Grant Automation permission: System Settings → Privacy & Security → Automation → Terminal/Python → Mail", file=sys.stderr)
        return 1

    print("Apple Mail Mass Organizer")
    print(f"Mail version: {version_info.get('mail_version')}")
    print(f"Accounts: {', '.join(account_list)}")
    print(f"Mode: {'DRY RUN' if dry_run else 'APPLY'}")

    if args.folders_only or args.create_folders:
        ensure_folders(config, accounts, dry_run)

    if args.folders_only:
        if dry_run:
            print("\nDry run complete. Re-run with --folders-only --apply to create folders.")
        return 0

    all_actions: list[dict] = []
    all_matches: list[dict] = []

    if args.cleanup_only:
        cleanup_rules = config.get("cleanup", [])
        mailboxes = sorted({r.get("mailbox") for r in cleanup_rules if r.get("mailbox")})
        messages = fetch_for_rules(config, accounts, mailboxes, cleanup_rules, args.limit)
        actions, matches = plan_cleanup_actions(messages, cleanup_rules)
        all_actions.extend(actions)
        all_matches.extend(matches)
        print_summary("Cleanup", matches, actions, dry_run)
    elif args.duplicates_only:
        messages = fetch_for_rules(config, accounts, ["INBOX"], [], args.limit)
        actions, matches = plan_duplicate_actions(messages, settings)
        all_actions.extend(actions)
        all_matches.extend(matches)
        print_summary("Duplicate Detection", matches, actions, dry_run)
    else:
        inbox_rules = config.get("rules", [])
        messages = fetch_for_rules(config, accounts, ["INBOX"], inbox_rules, args.limit)
        actions, matches = plan_inbox_actions(
            messages,
            inbox_rules,
            settings.get("stop_on_first_match", True),
        )
        all_actions.extend(actions)
        all_matches.extend(matches)
        print_summary("Inbox Rules", matches, actions, dry_run)

        dup_actions, dup_matches = plan_duplicate_actions(messages, settings)
        all_actions.extend(dup_actions)
        all_matches.extend(dup_matches)
        if dup_matches:
            print_summary("Duplicate Detection", dup_matches, dup_actions, dry_run)

        if not args.cleanup_only:
            cleanup_rules = config.get("cleanup", [])
            if cleanup_rules and args.apply:
                cleanup_mailboxes = sorted({r.get("mailbox") for r in cleanup_rules if r.get("mailbox")})
                cleanup_messages = fetch_for_rules(config, accounts, cleanup_mailboxes, cleanup_rules, args.limit)
                cleanup_actions, cleanup_matches = plan_cleanup_actions(cleanup_messages, cleanup_rules)
                all_actions.extend(cleanup_actions)
                all_matches.extend(cleanup_matches)
                if cleanup_matches:
                    print_summary("Cleanup", cleanup_matches, cleanup_actions, dry_run)

    all_actions = dedupe_actions(all_actions)
    result = apply_actions(all_actions, dry_run)

    print(f"\nAction result: applied={result.get('applied', 0)}, skipped={result.get('skipped', 0)}")
    errors = result.get("errors", [])
    if errors:
        print(f"Errors: {len(errors)}")
        for err in errors[:10]:
            print(f"  - {err}")

    log_path = settings.get("log_file", "~/scripts/mail_organizer/organizer_log.json")
    write_log(
        log_path,
        {
            "timestamp": datetime.now(timezone.utc).isoformat(),
            "dry_run": dry_run,
            "matches": len(all_matches),
            "actions": len(all_actions),
            "result": result,
        },
    )
    print(f"Log written to {expand(log_path)}")

    if dry_run:
        print("\nDry run complete. Re-run with --apply to execute changes.")

    return 1 if errors else 0


if __name__ == "__main__":
    raise SystemExit(main())