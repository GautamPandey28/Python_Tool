# -*- coding: utf-8 -*-
"""
Created on Wed Dec 24 16:25:02 2025

@author: gautkuma
"""
'''
****************GUI*****************
Username --> typed in
Password --> typed in(hidden)
Component(dropdown -- Same as key defined)(ComboBox)
Output file(Save as dialog)

Please make sure that VPN is connected








'''
import requests
import pandas as pd
import re
from getpass import getpass
from datetime import datetime, timedelta
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import threading
import traceback


# ===== VPN / Network Reminder Popup =====
temp_root = tk.Tk()
temp_root.withdraw()

messagebox.showinfo(
    "Network Reminder",
    "Please make sure you are connected to VPN.\n\n"
    "If you are inside the Keysight office network, VPN is not required."
)

temp_root.destroy()

# ================= CONFIG =================
JIRA_URL = "https://jira.it.keysight.com"
BITBUCKET_URL = "https://bitbucket.it.keysight.com"

SEARCH_API = f"{JIRA_URL}/rest/api/2/search"
FIELDS_API = f"{JIRA_URL}/rest/api/2/field"

BITBUCKET_PROJECT = "NESPCAT"
COMPONENT_REPO_MAP = {
    "PCAT RAK": ["rakuten"],
    "PCAT VZW": ["verizon"],
    "PCAT T-Mobile": ["t-mobile"],
    "PCAT ATT": ["atnt"],
    "PCAT CMCC": ["cmcc"],
    "PCAT DISH": ["dish"],
    "PCAT JTBA": ["jtba"],
    "PCAT CU": ["cu"],
    "PCAT CTC": ["ctc"],
    "PCAT COMCAST": ["comcast"],
    "PCAT Charter": ["charter"],
}

MAX_RESULTS = 100
VERIFY_SSL = True

CUSTOM_FIELDS = {
    "severity": "Severity",
    "preventative_action": "Preventative Action",
    "regression": "Regression",
    "root_cause": "Root cause",
    "root_cause_comment": "Root Cause Comment"
}

JIRA_KEY_PATTERN = re.compile(r"NESPCAT-\d+", re.IGNORECASE)


# ================= HELPERS =================
def clean(v):
    if v is None:
        return ""
    return ILLEGAL_CHARACTERS_RE.sub("", str(v))


def fmt_date(d):
    if not d:
        return ""
    try:
        return datetime.strptime(d[:19], "%Y-%m-%dT%H:%M:%S").strftime("%d-%m-%Y %H:%M")
    except:
        return d


def get_custom_field_ids(user, pwd):
    r = requests.get(FIELDS_API, auth=(user, pwd), verify=VERIFY_SSL, timeout=20)
    r.raise_for_status()
    ids = {}
    for f in r.json():
        for k, name in CUSTOM_FIELDS.items():
            if f.get("name", "").lower() == name.lower():
                ids[k] = f.get("id")
    return ids


# ================= BITBUCKET =================
def fetch_merged_issue_keys(auth, repos):
    merged_keys = set()

    for repo in repos:
        print(f"🔍 Scanning Bitbucket repo: {repo}")
        start = 0
        url = f"{BITBUCKET_URL}/rest/api/1.0/projects/{BITBUCKET_PROJECT}/repos/{repo}/pull-requests"

        while True:
            params = {"state": "MERGED", "start": start, "limit": 100}
            r = requests.get(url, params=params, auth=auth, verify=VERIFY_SSL, timeout=20)
            if r.status_code != 200:
                print(f"⚠ Skipping repo {repo} (HTTP {r.status_code})")
                break

            data = r.json()
            for pr in data.get("values", []):
                text = (
                    f"{pr.get('title','')} "
                    f"{pr.get('description','')} "
                    f"{pr.get('fromRef',{}).get('displayId','')}"
                )
                for key in JIRA_KEY_PATTERN.findall(text):
                    merged_keys.add(key.upper())

            if data.get("isLastPage"):
                break
            start = data.get("nextPageStart")

    return merged_keys


# ================= ISSUE PARSER =================
def parse_issue(issue, cf_ids, merged_keys):
    f = issue["fields"]
    issue_key = issue["key"].upper()

    def cf(key):
        fid = cf_ids.get(key)
        if not fid:
            return ""
        val = f.get(fid)
        if isinstance(val, dict):
            return clean(val.get("value") or val.get("name"))
        return clean(val)

    linked = []
    for l in f.get("issuelinks", []):
        if "outwardIssue" in l:
            linked.append(l["outwardIssue"]["key"])
        if "inwardIssue" in l:
            linked.append(l["inwardIssue"]["key"])

    return {
        "Key": issue_key,
        "Issue Type": clean((f.get("issuetype") or {}).get("name")),
        "Summary": clean(f.get("summary")),
        "Assignee": clean((f.get("assignee") or {}).get("displayName")),
        "Reporter": clean((f.get("reporter") or {}).get("displayName")),
        "Priority": clean((f.get("priority") or {}).get("name")),
        "Status": clean((f.get("status") or {}).get("name")),
        "Created": fmt_date(f.get("created")),
        "Updated": fmt_date(f.get("updated")),
        "Affects Version/s": ", ".join(v["name"] for v in f.get("versions", [])),
        "Fix Version/s": ", ".join(v["name"] for v in f.get("fixVersions", [])),
        "Severity": cf("severity"),
        "Development": "MERGED" if issue_key in merged_keys else "",
        "Linked Issues": ", ".join(linked),
        "Labels": ", ".join(f.get("labels", [])),
        "Project": clean((f.get("project") or {}).get("key")),
        "Preventative Action": cf("preventative_action"),
        "Regression": cf("regression"),
        "Root Cause": cf("root_cause"),
        "Root Cause Comment": cf("root_cause_comment"),
    }


# ================= FETCH =================
def fetch_issues(jql, user, pwd, cf_ids, merged_keys):
    start = 0
    rows = []

    while True:
        payload = {
            "jql": jql,
            "startAt": start,
            "maxResults": MAX_RESULTS,
            "fields": [
                "summary","assignee","reporter","priority","status",
                "created","updated","versions","fixVersions",
                "issuetype","labels","project","issuelinks"
            ] + list(cf_ids.values())
        }

        r = requests.post(SEARCH_API, json=payload, auth=(user, pwd),
                          verify=VERIFY_SSL, timeout=25)
        r.raise_for_status()
        data = r.json()

        for issue in data.get("issues", []):
            rows.append(parse_issue(issue, cf_ids, merged_keys))

        if start + MAX_RESULTS >= data.get("total", 0):
            break
        start += MAX_RESULTS

    return pd.DataFrame(rows)


# ================= GUI RUNNER =================
def run_tool(user, pwd, component_input, output):

    component_key = component_input.strip()
    repos = COMPONENT_REPO_MAP.get(component_key)

    if not repos:
        raise ValueError(f"No Bitbucket repo mapped for component: {component_input}")

    cf_ids = get_custom_field_ids(user, pwd)
    merged_keys = fetch_merged_issue_keys((user, pwd), repos)

    jql = f'component="{component_input}" ORDER BY updated DESC'
    df = fetch_issues(jql, user, pwd, cf_ids, merged_keys)

    stale_date = datetime.now() - timedelta(days=20)

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="All_Issues", index=False)
# ===================HDR SHEETS (Reporter == Jitterbit admin) =========================
        df[(df["Issue Type"]=="Bug") &
           (df["Priority"].isin(["Blocker","Urgent","High"])) &
           (~df["Status"].isin(["Closed","More Data Requested","Integrated"])) &
           (df["Reporter"].str.lower()=="jitterbit admin")
        ].to_excel(writer, sheet_name="Critical_HDRs", index=False)

        df[(df["Issue Type"]=="Bug") &
           (df["Reporter"].str.lower()=="jitterbit admin") &
           (~df["Status"].str.lower().eq("closed")) &
           (df["Labels"].str.contains("PCAT_IN_CFS|PCAT_FOR_CFS|PCAT_OUT_CFS", na=False))
        ].to_excel(writer, sheet_name="CFS_HDRs", index=False)

        df[(df["Issue Type"]=="Bug") &
           (df["Priority"].isin(["Blocker","Urgent"])) &
           (df["Status"]=="In Progress") &
           (pd.to_datetime(df["Updated"], format="%d-%m-%Y %H:%M", errors="coerce") < stale_date) &
           (df["Reporter"].str.lower()=="jitterbit admin")
        ].to_excel(writer, sheet_name="No_Update_3Weeks_HDRs", index=False)

        df[(df["Issue Type"]=="Bug") &
           (df["Status"].isin(["In Progress","Closed","Resolved","Integrated","Fixed"])) &
           (df["Fix Version/s"]=="") &
           (df["Reporter"].str.lower()=="jitterbit admin")
        ].to_excel(writer, sheet_name="FixVer_Missing_HDRs", index=False)

        df[(df["Issue Type"]=="Bug") &
           (df["Fix Version/s"]!="") &
           (df["Development"]!="MERGED") &
           (df["Reporter"].str.lower()=="jitterbit admin")
        ].to_excel(writer, sheet_name="Fixver_is_Upcoming_Rel_HDRs", index=False)

        missing_cols = ["Regression","Root Cause","Preventative Action","Root Cause Comment"]
        df_rca = df.copy()
        df_rca[missing_cols] = (
            df_rca[missing_cols]
            .astype(str)
            .apply(lambda col: col.str.strip())
            .replace({"":pd.NA, "None": pd.NA, "nan": pd.NA})
        )
        rca_missing_mask = df_rca[missing_cols].isna().any(axis=1)

        df[(df["Issue Type"] == "Bug") &
           (df["Status"].isin(["In Progress","Closed","Resolved","Integrated","Fixed"])) &
           rca_missing_mask &
           (df["Reporter"].str.lower() == "jitterbit admin")
        ].to_excel(writer, sheet_name="RCA_PA_Reg_Missing_HDRs", index=False)
# ======================== INTERNAL Jira's (Reporter != Jitterbit admin) ==================================
        df[(df["Issue Type"]=="Bug") &
           (df["Priority"].isin(["Blocker","Urgent","High"])) &
           (~df["Status"].isin(["Closed","More Data Requested","Integrated"])) &
           (df["Reporter"].str.lower()!="jitterbit admin")
        ].to_excel(writer, sheet_name="Critical_Internal_Jiras", index=False)

        df[(df["Issue Type"]=="Bug") &
           (df["Labels"].str.contains("PCAT_IN_CFS|PCAT_FOR_CFS|PCAT_OUT_CFS", na=False)) &
           (~df["Status"].str.lower().eq("closed")) &
           (df["Reporter"].str.lower()!="jitterbit admin")
        ].to_excel(writer, sheet_name="CFS_Internal_Jiras", index=False)

        df[(df["Issue Type"]=="Bug") &
           (df["Priority"].isin(["Blocker","Urgent"])) &
           (df["Status"]=="In Progress") &
           (pd.to_datetime(df["Updated"], format="%d-%m-%Y %H:%M", errors="coerce") < stale_date) &
           (df["Reporter"].str.lower()!="jitterbit admin")
        ].to_excel(writer, sheet_name="No_Update_3Weeks_Internal_Jiras", index=False)

        df[(df["Issue Type"]=="Bug") &
           (df["Status"].isin(["In Progress","Closed","Resolved","Integrated","Fixed"])) &
           (df["Fix Version/s"]=="") &
           (df["Reporter"].str.lower()!="jitterbit admin")
        ].to_excel(writer, sheet_name="FixVer_Missing_Internal_Jiras", index=False)

        df[(df["Issue Type"]=="Bug") &
           (df["Fix Version/s"]!="") &
           (df["Development"]!="MERGED") &
           (df["Reporter"].str.lower()!="jitterbit admin")
        ].to_excel(writer, sheet_name="FixVer_Upcoming_Internal_Jiras", index=False)

        df[(df["Issue Type"]=="Bug") &
           (df["Status"].isin(["In Progress","Closed","Resolved","Integrated","Fixed"])) &
           rca_missing_mask &
           (df["Reporter"].str.lower()!="jitterbit admin")
        ].to_excel(writer, sheet_name="RCA_PA_Missing_Internal_Jiras", index=False)


# ================= GUI =================
def run_filter():
    user = username_var.get().strip()
    pwd = password_var.get().strip()
    component = component_var.get().strip()

    if not user or not pwd or not component:
        messagebox.showerror("Missing Input", "Username, password and component are required.")
        return

    output = filedialog.asksaveasfilename(
        defaultextension=".xlsx",
        filetypes=[("Excel Files", "*.xlsx")],
        title="Save Report As"
    )

    if not output:
        return

    progress.start()
    status_var.set("Running... Please wait")

    def task():
        try:
            run_tool(user, pwd, component, output)

            root.after(0, lambda: (
                progress.stop(),
                status_var.set("Completed successfully"),
                messagebox.showinfo("Success", f"Excel created:\n{output}")
            ))

        except requests.exceptions.SSLError:
            root.after(0, lambda: (
                progress.stop(),
                status_var.set("SSL/VPN Error"),
                messagebox.showerror("SSL Error", "SSL or VPN issue. Please connect to corporate VPN.")
            ))

        except requests.exceptions.Timeout:
            root.after(0, lambda: (
                progress.stop(),
                status_var.set("Timeout Error"),
                messagebox.showerror("Timeout", "Request timed out. Please retry.")
            ))

        except requests.exceptions.HTTPError as e:
            root.after(0, lambda e=e: (
                progress.stop(),
                status_var.set("Auth/HTTP Error"),
                messagebox.showerror("HTTP Error", f"Authentication/HTTP error:\n{e}")
            ))

        except Exception as e:
            tb = traceback.format_exc()
            root.after(0, lambda e=e, tb=tb: (
                progress.stop(),
                status_var.set("Failed"),
                messagebox.showerror("Error", f"{e}\n\n{tb}")
            ))

    threading.Thread(target=task, daemon=True).start()


# ---- Dark Theme GUI ----
root = tk.Tk()
root.title("PQA Bug Report Generator")
root.geometry("520x400")
root.resizable(False, False)

style = ttk.Style(root)
root.tk.call("tk", "scaling", 1.2)
style.theme_use("clam")

bg = "#121212"
fg = "#EEEEEE"
accent = "#00ADB5"

root.configure(bg=bg)
style.configure(".", background=bg, foreground=fg, fieldbackground="#1E1E1E")
style.configure("TButton", background=accent, foreground="black", padding=8)
style.map("TButton", background=[("active", "#03C4CE")])
style.configure("TEntry", fieldbackground="#1E1E1E")
style.configure("TCombobox", fieldbackground="#1E1E1E")

tk.Label(
    root, text="PQA Bug Report Generator",
    bg=bg, fg=accent, font=("Segoe UI", 16, "bold")
).pack(pady=15)

frame = tk.Frame(root, bg=bg)
frame.pack(pady=5)

username_var = tk.StringVar()
password_var = tk.StringVar()
component_var = tk.StringVar()

tk.Label(frame, text="Username:", bg=bg, fg=fg).pack(anchor="w", pady=3)
ttk.Entry(frame, textvariable=username_var, width=40).pack(pady=3)

tk.Label(frame, text="Password:", bg=bg, fg=fg).pack(anchor="w", pady=3)
ttk.Entry(frame, textvariable=password_var, width=40, show="*").pack(pady=3)

tk.Label(frame, text="Component:", bg=bg, fg=fg).pack(anchor="w", pady=3)
ttk.Combobox(
    frame,
    textvariable=component_var,
    values=list(COMPONENT_REPO_MAP.keys()),
    state="readonly",
    width=37
).pack(pady=3)

ttk.Button(root, text="Generate Report", command=run_filter).pack(pady=15)

progress = ttk.Progressbar(root, mode="indeterminate", length=280)
progress.pack(pady=5)

status_var = tk.StringVar(value="Ready.")
tk.Label(root, textvariable=status_var, bg=bg, fg="#BBBBBB").pack(pady=5)

root.mainloop()