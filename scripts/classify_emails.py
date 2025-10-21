import json
import os
import re
from datetime import datetime, timedelta

import win32com.client  # Outlook
import pandas as pd

CONFIG = "rules.json"

def load_config(path):
    with open(path, "r", encoding="utf-8") as f:
        cfg = json.load(f)
    for r in cfg["rules"]:
        r["keyword"] = r["keyword"].lower()
    cfg["rules"].sort(key=lambda x: x.get("priority", 999))
    return cfg

def ensure_folder(ns, root_folder, sub_name):
    try:
        target = root_folder.Folders(sub_name)
    except Exception:
        target = root_folder.Folders.Add(sub_name)
    return target

def get_body_text(mail):
    try:
        txt = mail.Body or ""
    except Exception:
        txt = ""
    if not txt:
        try:
            html = mail.HTMLBody or ""
            txt = re.sub("<[^>]+>", " ", html)
        except Exception:
            txt = ""
    return txt

def sender_domain(addr: str) -> str:
    if not addr:
        return ""
    addr = addr.strip().lower()
    if "@" in addr:
        return addr.split("@")[-1]
    return ""

def main():
    cfg = load_config(CONFIG)
    outlook_ns = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    inbox = outlook_ns.GetDefaultFolder(6)  # Inbox

    targets = {}
    for key, name in cfg["folders"]["targets"].items():
        targets[key] = ensure_folder(outlook_ns, inbox, name)

    days_back = 14
    since = (datetime.now() - timedelta(days=days_back)).strftime("%m/%d/%Y %H:%M %p")
    items = inbox.Items
    items.IncludeRecurrences = True
    items.Sort("[ReceivedTime]", True)
    try:
        filtered = items.Restrict(f"[ReceivedTime] >= '{since}'")
    except Exception:
        filtered = items

    logs = []
    for mail in filtered:
        try:
            if mail.Class != 43:
                continue

            subj = mail.Subject or ""
            sender_name = getattr(mail, "SenderName", "") or ""
            sender_email = getattr(mail, "SenderEmailAddress", "") or ""
            sdomain = sender_domain(sender_email)
            body = get_body_text(mail)

            match = None
            s = subj.lower()
            b = body.lower()
            for r in cfg["rules"]:
                kw = r["keyword"]
                if len(kw) < cfg["match"].get("min_word_len", 3):
                    continue
                cond_subj = (kw in s) if cfg["match"].get("check_subject", True) else False
                cond_body = (kw in b) if cfg["match"].get("check_body", True) else False
                if cond_subj or cond_body:
                    match = r
                    break

            if match:
                category = match["category"]
                owner = match["owner"]
                move_to = match["move_to"]
            else:
                category = "Unclassified"
                owner = ""
                move_to = "Unclassified"

            dest_folder_name = cfg["folders"]["targets"].get(move_to, "Review")
            dest_folder = targets.get(move_to) or ensure_folder(outlook_ns, inbox, dest_folder_name)
            moved = mail.Move(dest_folder)

            # extras
            has_attach = False
            attach_count = 0
            try:
                attach_count = int(getattr(mail, "Attachments").Count)
                has_attach = attach_count > 0
            except Exception:
                pass
            size_kb = 0
            try:
                size_kb = int(round(int(getattr(mail, "Size", 0)) / 1024))
            except Exception:
                size_kb = 0
            try:
                received_time = str(getattr(mail, "ReceivedTime"))
            except Exception:
                received_time = ""

            logs.append({
                "Timestamp": datetime.now().isoformat(timespec="seconds"),
                "ReceivedTime": received_time,
                "From": sender_name,
                "SenderEmail": sender_email,
                "SenderDomain": sdomain,
                "Subject": subj,
                "Category": category,
                "Owner": owner,
                "MatchedKeyword": (match["keyword"] if match else ""),
                "MovedTo": dest_folder_name,
                "HasAttachment": has_attach,
                "AttachmentCount": attach_count,
                "SizeKB": size_kb,
                "EntryID": moved.EntryID if moved else mail.EntryID
            })

        except Exception as e:
            logs.append({
                "Timestamp": datetime.now().isoformat(timespec="seconds"),
                "ReceivedTime": "",
                "From": "",
                "SenderEmail": "",
                "SenderDomain": "",
                "Subject": f"__ERROR__ {str(e)}",
                "Category": "Error",
                "Owner": "",
                "MatchedKeyword": "",
                "MovedTo": "",
                "HasAttachment": "",
                "AttachmentCount": "",
                "SizeKB": "",
                "EntryID": ""
            })

    if logs:
        df = pd.DataFrame(logs)
        header = not os.path.exists(cfg["logging"]["log_csv"])
        df.to_csv(cfg["logging"]["log_csv"], mode="a", index=False, header=header, encoding="utf-8")
        try:
            if os.path.exists(cfg["logging"]["log_xlsx"]):
                old = pd.read_excel(cfg["logging"]["log_xlsx"])
                out = pd.concat([old, df], ignore_index=True)
            else:
                out = df
            out.to_excel(cfg["logging"]["log_xlsx"], index=False)
        except Exception:
            pass

if __name__ == "__main__":
    main()