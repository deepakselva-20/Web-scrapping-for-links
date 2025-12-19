#Deep Scan Scraper with “Extract Exact <a> Href and <span> from Subpages and parent link, with hybrid approach on full page keyword search if not found in <a> and <span> tag.”

#Layer	Scope	Match Type	What It Captures
#Parent <a>	Anchor text / href	parent-a	Direct link on parent page
#Parent <span>	Visible inline text	parent-span	Non-link keyword
#Subpage <a>	Anchor text / href	sub-a	Link inside a subpage
#Subpage <span>	Inline text in subpage	sub-span	Contextual mention
#Full-page fallback (parent or subpage)	All text on page

import requests
from bs4 import BeautifulSoup
import openpyxl
from urllib.parse import urljoin
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import re
import os
from datetime import datetime


# ============================================================
# POST-FILTER EXCLUSION HELPER
# ============================================================

def should_exclude_output(row, exclusion_keywords):
    """
    row format:
    [parent_url, keyword, match_type, count, link1, link2, ...]
    """
    combined = " ".join(str(x).lower() for x in row if x)
    for exc in exclusion_keywords:
        if exc in combined:
            return True
    return False


# ============================================================
# SUBPAGE SCAN
# ============================================================

def scan_sublink_for_keywords(session, subpage_url, keyword_patterns, timeout=10):
    results = []
    try:
        resp = session.get(subpage_url, timeout=timeout)
        resp.raise_for_status()
        soup = BeautifulSoup(resp.text, "html.parser")
    except Exception:
        return results

    matched = set()

    for span in soup.find_all("span"):
        text = span.get_text(" ", strip=True)
        for kw, pat in keyword_patterns.items():
            if pat.search(text):
                results.append((kw, subpage_url, "sub-span"))
                matched.add(kw)

    for a in soup.find_all("a", href=True):
        a_text = a.get_text(" ", strip=True)
        abs_href = urljoin(subpage_url, a["href"])
        for kw, pat in keyword_patterns.items():
            if pat.search(a_text) or pat.search(a["href"]):
                results.append((kw, abs_href, "sub-a"))
                matched.add(kw)

    page_text = soup.get_text(" ", strip=True)
    for kw, pat in keyword_patterns.items():
        if kw not in matched and pat.search(page_text):
            results.append((kw, subpage_url, "page-text"))

    return results


# ============================================================
# PARENT PAGE + HYBRID DEEP SCAN
# ============================================================

def fetch_parent_and_deep_scan(session, parent_url, keywords,
                               timeout=10, max_sublinks=10, sub_workers=5):
    try:
        resp = session.get(parent_url, timeout=timeout)
        resp.raise_for_status()
        soup = BeautifulSoup(resp.text, "html.parser")
    except Exception:
        return [], parent_url

    anchors = [(a.get_text(" ", strip=True), a["href"])
               for a in soup.find_all("a", href=True)]
    spans = [s.get_text(" ", strip=True) for s in soup.find_all("span")]

    keyword_patterns = {
        kw: re.compile(
            r"\b" + re.escape(kw).replace(r"\ ", r"[\s\-_]*") + r"\b", re.I
        )
        for kw in keywords
    }

    parent_matches = {kw: [] for kw in keywords}

    for a_text, a_href in anchors:
        abs_href = urljoin(parent_url, a_href)
        for kw, pat in keyword_patterns.items():
            if pat.search(a_text) or pat.search(a_href):
                parent_matches[kw].append((abs_href, "parent-a"))

    for span_text in spans:
        for kw, pat in keyword_patterns.items():
            if pat.search(span_text):
                parent_matches[kw].append((parent_url, "parent-span"))

    page_text = soup.get_text(" ", strip=True)
    for kw, pat in keyword_patterns.items():
        if not parent_matches[kw] and pat.search(page_text):
            parent_matches[kw].append((parent_url, "page-text"))

    # Priority: abstract book
    if "abstract book" in keyword_patterns and parent_matches.get("abstract book"):
        links = list(dict.fromkeys(parent_matches["abstract book"]))
        flat = [l[0] for l in links]
        return [[parent_url, "abstract book", "priority", len(flat)] + flat], None

    sub_links = [urljoin(parent_url, h) for _, h in anchors][:max_sublinks]
    deep_results = []

    with ThreadPoolExecutor(max_workers=sub_workers) as sub_exec:
        futures = {
            sub_exec.submit(
                scan_sublink_for_keywords, session, sub, keyword_patterns, timeout
            ): sub for sub in sub_links
        }
        for f in as_completed(futures):
            deep_results.extend(f.result())

    grouped = {}
    for kw, link, typ in deep_results:
        grouped.setdefault((kw, typ), []).append(link)

    for kw, lst in parent_matches.items():
        for link, typ in lst:
            grouped.setdefault((kw, typ), []).append(link)

    rows = []
    for (kw, typ), links in grouped.items():
        dedup = list(dict.fromkeys(links))
        if dedup:
            rows.append([parent_url, kw, typ, len(dedup)] + dedup)

    if not rows:
        return [], parent_url

    return rows, None


# ============================================================
# MAIN SCRAPER + EXCEL WRITER (POST-FILTER)
# ============================================================

def scrape_all_to_excel(input_file, keyword_file, exclusion_file,
                        output_file, progress_bar, status_label,
                        timeout=10, workers=10, max_sublinks=10, sub_workers=5):

    start = time.time()

    with open(input_file, "r", encoding="utf-8") as f:
        parents = [l.strip() for l in f if l.strip()]

    with open(keyword_file, "r", encoding="utf-8") as f:
        keywords = [l.strip().lower() for l in f if l.strip()]

    exclusion_keywords = []
    if exclusion_file:
        with open(exclusion_file, "r", encoding="utf-8") as f:
            exclusion_keywords = [l.strip().lower() for l in f if l.strip()]

    session = requests.Session()
    session.headers.update({"User-Agent": "Mozilla/5.0"})

    results = []
    skipped = []
    max_links = 0

    progress_bar["maximum"] = len(parents)

    with ThreadPoolExecutor(max_workers=workers) as pool:
        futures = {
            pool.submit(
                fetch_parent_and_deep_scan,
                session, p, keywords,
                timeout, max_sublinks, sub_workers
            ): p for p in parents
        }

        for i, f in enumerate(as_completed(futures), start=1):
            p = futures[f]
            try:
                rows, skip = f.result()
                if rows:
                    results.extend(rows)
                    for r in rows:
                        max_links = max(max_links, len(r) - 4)
                if skip:
                    skipped.append(skip)
            except Exception:
                skipped.append(p)

            elapsed = time.time() - start
            eta = (elapsed / i) * (len(parents) - i)
            m, s = divmod(int(eta), 60)
            status_label.config(text=f"Processed {i}/{len(parents)} | ETA {m}m {s}s")
            progress_bar["value"] = i
            progress_bar.update()

    # ================= POST-FILTER =================
    filtered_results = [
        row for row in results
        if not should_exclude_output(row, exclusion_keywords)
    ]

    # ================= WRITE EXCEL =================
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Hybrid Scan Results"

    headers = ["Parent URL", "Keyword", "Match Type", "Count"] + \
              [f"Link_{i+1}" for i in range(max_links)]
    ws.append(headers)

    link_font = Font(color="0000EE", underline="single")

    for row in filtered_results:
        r = ws.max_row + 1
        parent, kw, typ, count, *links = row

        c = ws.cell(r, 1, parent)
        c.hyperlink = parent
        c.font = link_font

        ws.cell(r, 2, kw)
        ws.cell(r, 3, typ)
        ws.cell(r, 4, count)

        for j, link in enumerate(links, start=5):
            cl = ws.cell(r, j, link)
            cl.hyperlink = link
            cl.font = link_font

    for url in skipped:
        r = ws.max_row + 1
        c = ws.cell(r, 1, url)
        c.hyperlink = url
        c.font = link_font

    last = get_column_letter(len(headers))
    ws.auto_filter.ref = f"A1:{last}{ws.max_row}"
    ws.freeze_panes = "A2"

    wb.save(output_file)
    return time.time() - start


# ============================================================
# GUI
# ============================================================

def run_gui():
    root = tk.Tk()
    root.title("Hybrid Scan (Post-Filter Exclusion)")

    tk.Label(root, text="Hybrid Scan with Output Exclusion",
             font=("Arial", 14, "bold")).pack(pady=8)

    frame = tk.Frame(root)
    frame.pack(pady=5)

    input_file = tk.StringVar()
    keyword_file = tk.StringVar()
    exclusion_file = tk.StringVar()

    def browse(var):
        path = filedialog.askopenfilename(filetypes=[("Text Files", "*.txt")])
        if path:
            var.set(path)

    tk.Label(frame, text="Input Links:").grid(row=0, column=0, sticky="w")
    tk.Entry(frame, textvariable=input_file, width=40).grid(row=0, column=1)
    tk.Button(frame, text="Browse", command=lambda: browse(input_file)).grid(row=0, column=2)

    tk.Label(frame, text="Keywords:").grid(row=1, column=0, sticky="w")
    tk.Entry(frame, textvariable=keyword_file, width=40).grid(row=1, column=1)
    tk.Button(frame, text="Browse", command=lambda: browse(keyword_file)).grid(row=1, column=2)

    tk.Label(frame, text="Exclusion Keywords:").grid(row=2, column=0, sticky="w")
    tk.Entry(frame, textvariable=exclusion_file, width=40).grid(row=2, column=1)
    tk.Button(frame, text="Browse", command=lambda: browse(exclusion_file)).grid(row=2, column=2)

    progress = ttk.Progressbar(root, length=420)
    progress.pack(pady=8)

    status = tk.Label(root, text="Waiting...")
    status.pack()

    def start():
        if not input_file.get() or not keyword_file.get():
            messagebox.showwarning("Missing files", "Input and Keyword files required")
            return

        out = os.path.join(
            os.path.dirname(input_file.get()),
            f"results_{datetime.now().strftime('%Y-%m-%d_%H-%M-%S')}.xlsx"
        )

        try:
            scrape_all_to_excel(
                input_file.get(),
                keyword_file.get(),
                exclusion_file.get(),
                out,
                progress,
                status
            )
            messagebox.showinfo("Done", f"Saved to:\n{out}")
        except Exception as e:
            messagebox.showerror("Error", str(e))

    tk.Button(root, text="Start Scan", bg="green", fg="white",
              font=("Arial", 12), command=start).pack(pady=10)

    root.mainloop()


if __name__ == "__main__":
    run_gui()
