import tkinter as tk
from tkinter import filedialog, ttk
import pandas as pd
import pyperclip
import json
import re
import time
import threading
import os
import sys
import webbrowser
import asyncio
import math
from datetime import datetime
from collections import deque
from playwright.async_api import async_playwright, TimeoutError as PWTimeoutError
import logging
import traceback

AUTO_CLEAR_SECONDS = 12  # change via UI
KEEP_BROWSER_MS = 5 * 60 * 1000  # 5 minutes
TV_COMPANION_URL = "https://www.netflix.com/tv2"
DEFAULT_CHECK_THREADS = 2

def find_matching_braces(s, start_idx):
    depth = 0
    for i in range(start_idx, len(s)):
        ch = s[i]
        if ch == '{':
            depth += 1
        elif ch == '}':
            depth -= 1
            if depth == 0:
                return i
    return None

def extract_cookie_json(s, marker='COOKIES'):
    m = re.search(r'\b' + re.escape(marker) + r'\b', s, flags=re.I)
    if not m:
        return None
    post = s[m.end():]
    idx_rel = post.find('{')
    if idx_rel == -1:
        return None
    start_idx = m.end() + idx_rel
    end_idx = find_matching_braces(s, start_idx)
    if end_idx is None:
        return s[start_idx:].strip()
    return s[start_idx:end_idx+1]

def parse_proxy(proxy_str):
    """
    Parse proxy string into Playwright proxy dict.
    Supports formats:
    - host:port
    - host:port:username:password
    - http://host:port
    - http://host:port:username:password
    - socks5://host:port
    Returns None if invalid or empty.
    """
    if not proxy_str or not isinstance(proxy_str, str):
        return None
    proxy_str = proxy_str.strip()
    if not proxy_str:
        return None
    
    # Remove protocol if present
    protocol = "http"
    if "://" in proxy_str:
        parts = proxy_str.split("://", 1)
        protocol = parts[0].lower()
        proxy_str = parts[1]
    
    # Parse host:port or host:port:user:pass
    parts = proxy_str.split(":")
    if len(parts) < 2:
        return None
    
    host = parts[0].strip()
    try:
        port = int(parts[1].strip())
    except (ValueError, IndexError):
        return None
    
    proxy_dict = {
        "server": f"{protocol}://{host}:{port}"
    }
    
    # Add authentication if provided
    if len(parts) >= 4:
        username = parts[2].strip()
        password = parts[3].strip()
        if username and password:
            proxy_dict["username"] = username
            proxy_dict["password"] = password
    
    return proxy_dict

def parse_row_text(s):
    s = str(s or "").strip()
    out = {'raw': s, 'email': '', 'password': '', 'cookie_url': '', 'cookies_raw': '', 'proxy': ''}
    m = re.search(r'([^\s:|,;]+@[^\s:|,;]+)\s*:\s*([^|\n]+)', s)
    if m:
        out['email'] = m.group(1).strip()
        pwd = m.group(2).strip()
        if '|' in pwd:
            # Check if there's proxy after password
            pwd_parts = pwd.split('|')
            out['password'] = pwd_parts[0].strip()
            if len(pwd_parts) > 1:
                # Try to extract proxy from remaining parts
                proxy_candidate = '|'.join(pwd_parts[1:]).strip()
                if ':' in proxy_candidate and not proxy_candidate.startswith('{'):
                    out['proxy'] = proxy_candidate
        else:
            out['password'] = pwd
    cookies = extract_cookie_json(s)
    if cookies:
        out['cookies_raw'] = cookies
        try:
            obj = json.loads(cookies)
            if isinstance(obj, dict):
                url = obj.get('url') or obj.get('uri') or obj.get('origin')
                if url: out['cookie_url'] = url
        except Exception:
            pass
    return out

class App:
    def __init__(self, root):
        self.root = root
        root.title("Netflix Account Manager")
        root.geometry("1000x600")

        # Set custom app icon
        self._app_icon = None
        try:
            base_dir = os.path.dirname(os.path.abspath(sys.argv[0]))
            logo_path = os.path.join(base_dir, "assets", "netflix_logo.png")
            if os.path.exists(logo_path):
                self._app_icon = tk.PhotoImage(file=logo_path)
                root.iconphoto(True, self._app_icon)
        except Exception:
            pass

        top = tk.Frame(root)
        top.pack(fill="x", padx=10, pady=8)
        tk.Button(top, text="Open Excel (single-column)", command=self.open_excel).pack(side="left")
        tk.Label(top, text="Auto-clear (s):").pack(side="left", padx=(20,4))
        self.sec_var = tk.IntVar(value=AUTO_CLEAR_SECONDS)
        tk.Entry(top, textvariable=self.sec_var, width=4).pack(side="left")
        tk.Label(top, text="Width:").pack(side="left", padx=(20,4))
        self.win_w_var = tk.IntVar(value=360)
        tk.Entry(top, textvariable=self.win_w_var, width=5).pack(side="left")
        tk.Label(top, text="Height:").pack(side="left", padx=(6,4))
        self.win_h_var = tk.IntVar(value=240)
        tk.Entry(top, textvariable=self.win_h_var, width=5).pack(side="left")
        tk.Label(top, text="Threads:").pack(side="left", padx=(12,4))
        self.thread_count_var = tk.IntVar(value=DEFAULT_CHECK_THREADS)
        tk.Entry(top, textvariable=self.thread_count_var, width=3).pack(side="left")

        # TV code input controls
        self.tv_code_var = tk.StringVar(value="")
        self.tv_code_confirmed = ""
        self.tv_code_confirmed = ""
        self.tv_code_expired_notified = False
        self.tv_code_invalid_notified = False
        self.tv_network_blocked = False
        self.tv_network_blocked = False
        self.tv_code_expired_notified = False
        self.tv_code_queue = deque()
        self.pending_tv_account_idx = None
        tv_code_frame = tk.Frame(root)
        tv_code_frame.pack(fill="x", padx=10, pady=(0, 6))
        tk.Label(tv_code_frame, text="TV Code (8 ký tự):").pack(side="left")
        self._code_entry_style = ttk.Style()
        self._code_entry_style.configure("Code.TEntry", padding=(10, 2, 10, 2))
        self._tv_code_validate_cmd = root.register(self._validate_tv_code_input)
        self.tv_code_entry = ttk.Entry(
            tv_code_frame,
            style="Code.TEntry",
            textvariable=self.tv_code_var,
            width=18,
            justify="center",
            validate="key",
            validatecommand=(self._tv_code_validate_cmd, "%P"),
        )
        self._tv_code_trace_paused = False
        self.tv_code_entry.pack(side="left", padx=(12,6))
        self.tv_code_var.trace_add("write", self._sanitize_tv_code_var)
        self.tv_code_entry.bind("<FocusIn>", self.focus_tv_code_entry)
        tk.Button(tv_code_frame, text="OK", width=6, command=self.confirm_tv_code).pack(side="left", padx=(12,0))
        
        # Proxy settings frame
        proxy_frame = tk.Frame(root)
        proxy_frame.pack(fill="x", padx=10, pady=(0, 8))
        tk.Label(proxy_frame, text="Proxy:").pack(side="left", padx=(0, 4))
        self.proxy_var = tk.StringVar(value="")
        self.proxy_entry = tk.Entry(proxy_frame, textvariable=self.proxy_var, width=40)
        self.proxy_entry.pack(side="left", padx=(0, 4))
        tk.Label(proxy_frame, text="(host:port or host:port:user:pass)", font=("Arial", 8)).pack(side="left", padx=(0, 8))
        self.proxy_enable_var = tk.BooleanVar(value=False)
        tk.Checkbutton(proxy_frame, text="Enable Proxy", variable=self.proxy_enable_var).pack(side="left")

        main = tk.PanedWindow(root, orient=tk.HORIZONTAL, sashrelief="raised", sashwidth=6)
        main.pack(fill="both", expand=True, padx=10, pady=8)

        left = tk.Frame(main)
        self.tree = ttk.Treeview(left, columns=("row","email","password","cookie_url"), show="headings")
        for c,w in [("row",60),("email",260),("password",190),("cookie_url",260)]:
            self.tree.heading(c, text=c.upper())
            self.tree.column(c, width=w, anchor="w")
        self.tree.pack(fill="both", expand=True, side="top")

        btns = tk.Frame(left)
        btns.pack(fill="x", side="bottom", pady=6)
        tk.Button(btns, text="Copy Email", command=lambda:self.copy_field("email")).pack(side="left")
        tk.Button(btns, text="Copy Password", command=lambda:self.copy_field("password")).pack(side="left", padx=6)
        tk.Button(btns, text="Copy Cookies JSON", command=lambda:self.copy_field("cookies_raw")).pack(side="left")
        # Auto login with selected credentials
        tk.Button(btns, text="Stop Tool", command=self.request_emergency_stop, fg="red").pack(side="right")
        tk.Button(btns, text="TV Code Sequential", command=self.run_tv_sequence).pack(side="right", padx=6)
        tk.Button(btns, text="Auto Login", command=self.auto_login_selected).pack(side="right", padx=6)

        main.add(left, minsize=500)

        updates_frame = tk.LabelFrame(main, text="UPDATES")
        updates_toolbar = tk.Frame(updates_frame)
        updates_toolbar.pack(fill="x", padx=6, pady=(4, 0))
        tk.Button(
            updates_toolbar,
            text="Clear Updates",
            command=self.clear_updates,
        ).pack(side="right")
        self.updates_text = tk.Text(updates_frame, height=10, wrap="word", state="disabled")
        self.updates_text.pack(fill="both", expand=True, padx=4, pady=(2, 4))

        main.add(updates_frame, minsize=260)
        def _set_sash():
            try:
                main.sash_place(0, int(self.root.winfo_width() * 0.58), 0)
            except Exception:
                pass
        self.root.after(200, _set_sash)

        self.cleaned = None
        self.stop_event = threading.Event()
        self.tv_sequence_running = False
        self.checking_accounts = False
        self.tree.bind("<<TreeviewSelect>>", self.on_select)

        # Status/progress label
        self.status_var = tk.StringVar(value="Ready")

        # Configure simple file logger
        try:
            log_path = os.path.join(os.path.dirname(sys.argv[0]), "app.log")
            logging.basicConfig(
                filename=log_path,
                filemode="a",
                level=logging.INFO,
                format="%(asctime)s %(levelname)s: %(message)s",
            )
            logging.info("Application started")
            self.append_update("Application started")
        except Exception:
            pass

    def on_select(self, e=None):
        idx = self.get_selected_index()
        if idx is None: return

    def open_excel(self):
        path = filedialog.askopenfilename(filetypes=[("Excel","*.xlsx;*.xls")])
        if not path: return
        try:
            df = pd.read_excel(path, engine="openpyxl", header=None)
        except Exception as e:
            self.notify_user(f"Không thể mở file: {e}", "error")
            return
        col0 = df.iloc[:,0].astype(str)
        rows = []
        for i, cell in enumerate(col0, start=1):
            p = parse_row_text(cell)
            p["row_index"] = i
            rows.append(p)
        self.cleaned = pd.DataFrame(rows)[["row_index","email","password","cookie_url","cookies_raw","proxy","raw"]]
        self.refresh_table()
        try:
            filename = os.path.basename(path)
        except Exception:
            filename = path
        self.notify_user(f"Đã nạp {len(self.cleaned)} dòng từ {filename}", "info")
        self.check_all_accounts(auto_start=True)

    def refresh_table(self):
        for r in self.tree.get_children():
            self.tree.delete(r)
        if self.cleaned is None: return
        for i, row in self.cleaned.iterrows():
            self.tree.insert("", "end", iid=str(i), values=(row["row_index"], row["email"], row["password"], row["cookie_url"]))

    def get_selected_index(self):
        sel = self.tree.selection()
        if not sel: 
            self.notify_user("Chưa chọn dòng nào.", "info")
            return None
        return int(sel[0])

    def copy_field(self, field):
        if self.cleaned is None: 
            self.notify_user("Chưa có dữ liệu.", "info")
            return
        idx = self.get_selected_index()
        if idx is None: return
        value = str(self.cleaned.at[idx, field] or "")
        pyperclip.copy(value)
        self.notify_user(f"Đã copy {field}.", "info")

    def auto_login_selected(self):
        if self.cleaned is None:
            self.notify_user("Chưa có dữ liệu.", "info")
            return
        idx = self.get_selected_index()
        if idx is None:
            return
        
        # Check if cookies exist, use cookies if available
        cookies_raw = str(self.cleaned.at[idx, "cookies_raw"] or "").strip()
        cookies_list = None
        if cookies_raw:
            try:
                cookies_obj = json.loads(cookies_raw)
                cookies_list = cookies_obj.get("cookies") if isinstance(cookies_obj, dict) else cookies_obj
            except Exception:
                cookies_list = None
        if not isinstance(cookies_list, list) or not cookies_list:
            self.notify_user("Auto Login hiện chỉ hỗ trợ bằng Cookies. Dòng được chọn chưa có Cookies JSON khả dụng.", "warning")
            return

        # Run cookie login in background (fast mode, không mở TV tab)
        threading.Thread(
            target=self._run_login_by_cookies_thread,
            args=(idx, cookies_list, True),
            daemon=True,
        ).start()

    def _run_login_thread(self, idx, email, password):
        try:
            row_proxy = self.cleaned.at[idx, "proxy"] if self.cleaned is not None else None
            proxy_config = self._get_proxy_config(row_proxy)
            result = asyncio.run(self._login_netflix_async(email, password, headless=False, slot_index=0, proxy=proxy_config))
        except Exception as e:
            self.root.after(0, lambda err=e: self._log_exception("Playwright error in _run_login_thread", err))
            return

        row_label = None
        try:
            row_label = int(self.cleaned.at[idx, "row_index"])
        except Exception:
            row_label = idx + 1

        if not result or not result.get("success"):
            msg = result.get("message") if isinstance(result, dict) else "Đăng nhập thất bại."
            self.notify_user(f"Login failed for row {row_label}: {msg}", "error")
            return

        cookies = result.get("cookies") or []
        page_url = result.get("url") or ""
        try:
            cookies_json = json.dumps({"url": page_url, "cookies": cookies}, ensure_ascii=False)
        except Exception:
            cookies_json = json.dumps(cookies, ensure_ascii=False)

        def apply_updates():
            # Update DataFrame
            self.cleaned.at[idx, "cookies_raw"] = cookies_json
            self.cleaned.at[idx, "cookie_url"] = page_url
            self.refresh_table()
            # Reselect and show cookies
            try:
                self.tree.selection_set(str(idx))
            except Exception:
                pass
            self.notify_user(f"Login success for row {row_label}: cookies refreshed.", "info")

        self.root.after(0, apply_updates)

    def check_all_accounts(self, auto_start: bool = False):
        if self.cleaned is None or self.cleaned.empty:
            self.notify_user("Chưa có dữ liệu.", "info")
            return
        if self.tv_sequence_running:
            self.notify_user("Đang chạy chức năng đăng nhập TV. Vui lòng đợi.", "info")
            if auto_start:
                self.root.after(1500, lambda: self.check_all_accounts(auto_start=True))
            return
        if self.checking_accounts:
            self.notify_user("Đang kiểm tra tài khoản. Vui lòng đợi.", "info")
            if auto_start:
                self.root.after(1500, lambda: self.check_all_accounts(auto_start=True))
            return
        try:
            requested_threads = int(self.thread_count_var.get())
        except Exception:
            requested_threads = DEFAULT_CHECK_THREADS
        # Clamp to avoid opening too many browsers accidentally
        max_threads = max(1, min(12, requested_threads or DEFAULT_CHECK_THREADS))
        self.stop_event.clear()
        self.checking_accounts = True
        total = len(self.cleaned)
        self.status_var.set(f"Đang kiểm tra {total} tài khoản với {max_threads} luồng...")
        threading.Thread(target=self._check_all_accounts_thread, args=(max_threads,), daemon=True).start()
        if auto_start:
            self.notify_user(f"Đã nạp file và bắt đầu kiểm tra {total} tài khoản với {max_threads} luồng.", "info")
        else:
            self.notify_user(f"Đang kiểm tra toàn bộ tài khoản với {max_threads} luồng.", "info")

    def _check_all_accounts_thread(self, max_threads: int):
        indices = list(self.cleaned.index)
        total = len(indices)
        drop_counts = {"sign": 0, "payment": 0, "error": 0}
        drop_indices = []
        success_count = 0
        progress = {"processed": 0}
        error_holder = []
        semaphore = threading.Semaphore(max_threads)
        results_lock = threading.Lock()
        slot_lock = threading.Lock()
        slot_counter = {"val": 0}

        def acquire_slot_index() -> int:
            with slot_lock:
                idx = slot_counter["val"]
                slot_counter["val"] += 1
                return idx

        def worker(idx_local: int):
            nonlocal success_count
            if self.stop_event.is_set():
                return
            with semaphore:
                if self.stop_event.is_set():
                    return
                try:
                    slot_idx = acquire_slot_index()
                    try:
                        row_index_disp = int(self.cleaned.loc[idx_local].get("row_index") or (idx_local + 1))
                    except Exception:
                        row_index_disp = idx_local + 1
                    self.root.after(0, lambda r=row_index_disp: self.status_var.set(
                        f"Đang kiểm tra tài khoản row {r}..."
                    ))
                    result = self._process_account_batch(idx_local, slot_idx, fast_mode=True)
                except Exception as e:
                    with results_lock:
                        error_holder.append(e)
                    self._log_exception("Check accounts worker error", e)
                    return

                with results_lock:
                    progress["processed"] += 1
                    if result.get("success"):
                        nonlocal success_count
                        success_count += 1
                    else:
                        if result.get("sign_state"):
                            drop_counts["sign"] += 1
                        elif result.get("hold_state"):
                            drop_counts["payment"] += 1
                        else:
                            drop_counts["error"] += 1
                        drop_indices.append(idx_local)
                    done = progress["processed"]

                self.root.after(0, lambda d=done, tt=total: self.status_var.set(
                    f"Đã kiểm tra {d}/{tt} tài khoản..."
                ))

        threads = []
        for idx in indices:
            if self.stop_event.is_set():
                break
            t = threading.Thread(target=worker, args=(idx,), daemon=True)
            t.start()
            threads.append(t)
        for t in threads:
            t.join()

        stop_requested = self.stop_event.is_set()
        processed = progress["processed"]
        error = error_holder[0] if error_holder else None
        self.root.after(0, lambda: self._finalize_check_all(
            drop_indices, drop_counts, success_count, processed, total, stop_requested, error
        ))

    def _finalize_check_all(self, drop_indices, drop_counts, success_count, processed, total, stop_requested, error=None):
        self.checking_accounts = False
        drop_set = list(set(drop_indices or []))
        if self.cleaned is not None and drop_set:
            try:
                self.cleaned = self.cleaned.drop(index=drop_set, errors="ignore").reset_index(drop=True)
            except Exception as drop_err:
                self._log_exception("Drop after check failed", drop_err)
        self.refresh_table()
        # Cookies viewer removed; no action needed here.

        removed = sum(drop_counts.values())
        if processed == 0 and total > 0 and not stop_requested and error is None:
            status_msg = "Chưa kiểm tra được tài khoản nào."
        else:
            status_msg = f"Đã kiểm tra {processed}/{total} tài khoản."
        status_msg += f" Giữ {success_count} tài khoản tốt, xoá {removed} tài khoản lỗi."
        if stop_requested:
            status_msg += " (Đã dừng theo yêu cầu)"
        self.status_var.set(status_msg)

        if error:
            self.notify_user(f"Đã xảy ra lỗi khi kiểm tra tài khoản: {error}", "error")
        else:
            self.notify_user("Check all accounts hoàn tất.", "info")

        self.stop_event.clear()

    def run_tv_sequence(self):
        if self.cleaned is None or self.cleaned.empty:
            self.notify_user("Chưa có dữ liệu.", "info")
            return
        if self.tv_sequence_running:
            self.notify_user("Chuỗi đăng nhập TV đang chạy. Vui lòng đợi.", "info")
            return
        if not self.tv_code_queue and not self.tv_code_confirmed:
            self.notify_user("Chưa có mã TV trong hàng đợi. Nhập mã và nhấn OK trước khi chạy.", "error")
            return
        self.tv_code_expired_notified = False
        self.tv_code_invalid_notified = False
        self.stop_event.clear()
        self.tv_sequence_running = True
        self.status_var.set("Đang chạy TV code tuần tự...")
        threading.Thread(target=self._run_tv_code_sequence_thread, daemon=True).start()

    def _run_tv_code_sequence_thread(self):
        if self.cleaned is None:
            return
        indices = list(self.cleaned.index)
        processed = []
        drop_reasons = {}
        success_result = None
        error = None
        try:
            total = len(indices)
            if total == 0:
                return
            if (
                self.pending_tv_account_idx is not None
                and self.pending_tv_account_idx in indices
            ):
                start_pos = indices.index(self.pending_tv_account_idx)
            else:
                start_pos = 0
                self.pending_tv_account_idx = None
            pos = start_pos
            while pos < len(indices):
                idx = indices[pos]
                if self.stop_event.is_set():
                    break
                try:
                    row_index_disp = int(self.cleaned.loc[idx].get("row_index") or (idx + 1))
                except Exception:
                    row_index_disp = idx + 1
                self.root.after(0, lambda p=pos, t=total, r=row_index_disp: self.status_var.set(
                    f"TV code: đang chạy tài khoản {p}/{t} (row {r})"
                ))
                if self.stop_event.is_set():
                    break
                # Fetch next TV code
                code_to_use = ""
                if self.tv_code_confirmed:
                    code_to_use = self.tv_code_confirmed
                    self.tv_code_confirmed = ""
                elif self.tv_code_queue:
                    code_to_use = self.tv_code_queue.popleft()
                if not code_to_use:
                    self.pending_tv_account_idx = idx
                    self.stop_event.set()
                    self.notify_user("Hết mã TV trong hàng đợi. Tool dừng và chờ mã mới.", "warning")
                    break
                self.tv_code_confirmed = code_to_use
                result = self._run_tv_login_for_row(idx, code_to_use, slot_index=0)
                if result.get("success"):
                    self.notify_user(f"Đã dùng mã TV {code_to_use} cho row {row_index_disp}.", "info")
                elif result.get("message"):
                    self.notify_user(f"TV login lỗi (row {row_index_disp}): {result.get('message')}", "error")
                code_failure = (
                    self.tv_code_invalid_notified
                    or self.tv_code_expired_notified
                    or self.tv_network_blocked
                )
                if (not result.get("success")) and not code_failure:
                    self.pending_tv_account_idx = idx
                    self.stop_event.set()
                    break
                if code_failure:
                    reason = "Mã TV lỗi."
                    if self.tv_code_invalid_notified:
                        reason = "Mã TV không đúng/đã dùng."
                    elif self.tv_code_expired_notified:
                        reason = "Mã TV đã hết hạn."
                    elif self.tv_network_blocked:
                        reason = "Netflix báo lỗi mạng/IP."
                    if self.tv_code_queue:
                        self.notify_user(f"{reason} Đang thử mã tiếp theo cho row {row_index_disp}.", "warning")
                        self.status_var.set(reason)
                        self.tv_code_confirmed = ""
                        self.tv_code_invalid_notified = False
                        self.tv_code_expired_notified = False
                        self.tv_network_blocked = False
                        continue  # retry same account with next code
                    else:
                        self.pending_tv_account_idx = idx
                        self.tv_code_confirmed = ""
                        self.stop_event.set()
                        self.notify_user(f"{reason} Hết mã TV. Tool dừng để chờ mã mới.", "warning")
                        break
                if result.get("success") and result.get("tv_success"):
                    processed.append(idx)
                    success_result = result
                    self.pending_tv_account_idx = None
                    self.tv_code_confirmed = ""
                    break
                pos += 1
            else:
                self.pending_tv_account_idx = None
        except Exception as e:
            error = e
            self._log_exception("TV code sequence error", e)
        finally:
            self.tv_code_confirmed = ""
            stop_requested = self.stop_event.is_set()
            self.root.after(0, lambda: self._finalize_tv_sequence(processed, drop_reasons, success_result, error, stop_requested))

    def _finalize_tv_sequence(self, processed_indices, drop_reasons, success_result, error=None, stop_requested=False):
        self.tv_sequence_running = False
        reason_counts = {"sign": 0, "payment": 0}
        for reason in drop_reasons.values():
            if reason in reason_counts:
                reason_counts[reason] += 1
        expired_code = getattr(self, "tv_code_expired_notified", False)
        invalid_code = getattr(self, "tv_code_invalid_notified", False)
        network_block = getattr(self, "tv_network_blocked", False)
        if error:
            self.notify_user(f"Loi khi chay chuoi TV code: {error}", "error")
            self.status_var.set("Loi: TV code.")
            self.stop_event.clear()
            return
        drop_set = set(drop_reasons.keys())
        if success_result:
            drop_set.update(processed_indices or [])
        if self.cleaned is not None and drop_set:
            try:
                self.cleaned = self.cleaned.drop(index=list(drop_set), errors="ignore").reset_index(drop=True)
            except Exception as drop_err:
                self._log_exception("Drop processed rows failed", drop_err)
        if self.cleaned is not None:
            self.refresh_table()

        if success_result:
            email = success_result.get("email") or ""
            row_idx = success_result.get("row_index")
            self.status_var.set("Da dung sau khi dang nhap TV thanh cong.")
            notes = []
            if reason_counts["sign"]:
                notes.append(f"Da loai {reason_counts['sign']} tai khoan yeu cau Sign In/Out")
            if reason_counts["payment"]:
                notes.append(f"Da loai {reason_counts['payment']} tai khoan loi thanh toan")
            extra_note = ("; ".join(notes)) if notes else ""
            extra_note = f" {extra_note}" if extra_note else ""
            self.notify_user(
                f"Dang nhap TV thanh cong voi tai khoan {email or '(khong email)'} (row {row_idx}). Tool da dung va loai cac tai khoan da chay.{extra_note}",
                "info",
            )
        else:
            if stop_requested:
                if expired_code:
                    status_msg = "Ma TV da het han. Tool da dung."
                elif invalid_code:
                    status_msg = "Ma TV khong dung/da dung. Tool da dung."
                elif network_block:
                    status_msg = "Netflix bao loi mang/IP. Tool da dung."
                else:
                    status_msg = "Da dung theo yeu cau khan cap."
            else:
                status_msg = "Da chay het nhung chua tai khoan nao dang nhap TV thanh cong."
            if reason_counts["sign"]:
                status_msg += f" Da loai bo {reason_counts['sign']} tai khoan yeu cau Sign In/Out."
            if reason_counts["payment"]:
                status_msg += f" Da loai bo {reason_counts['payment']} tai khoan loi thanh toan."
            if network_block and not stop_requested:
                status_msg += " Netflix bao loi mang/IP. Hay doi mang/IP va thu lai."
            self.status_var.set(status_msg)
            self.notify_user(status_msg, "warning")
    def _process_account_batch(self, idx: int, slot_index: int, fast_mode: bool = False) -> dict:
        row = self.cleaned.loc[idx]
        email = str(row.get("email") or "").strip()
        password = str(row.get("password") or "").strip()
        cookies_raw = str(row.get("cookies_raw") or "").strip()
        row_proxy = row.get("proxy")
        if self.stop_event.is_set():
            return {
                "row_index": int(row.get("row_index")) if str(row.get("row_index")) != "nan" else None,
                "email": email,
                "success": False,
                "message": "Đã yêu cầu dừng tool.",
                "sign_state": False,
                "hold_state": False,
            }

        proxy_config = self._get_proxy_config(row_proxy)

        try:
            if cookies_raw:
                try:
                    cookies_obj = json.loads(cookies_raw)
                    cookies_list = cookies_obj.get("cookies") if isinstance(cookies_obj, dict) else cookies_obj
                except Exception:
                    cookies_list = None
                if isinstance(cookies_list, list) and cookies_list:
                    res = asyncio.run(self._login_netflix_by_cookies_async(
                        cookies_list,
                        headless=False,
                        slot_index=slot_index,
                        proxy=proxy_config,
                        fast_mode=fast_mode,
                    ))
                else:
                    res = {"success": False, "message": "Cookies JSON không hợp lệ."}
            else:
                if not email or not password:
                    return {
                        "row_index": row.get("row_index"),
                        "email": email,
                        "success": False,
                        "message": "Thiếu email/password và không có cookies."
                    }
                res = asyncio.run(self._login_netflix_async(
                    email,
                    password,
                    headless=False,
                    slot_index=slot_index,
                    proxy=proxy_config,
                    fast_mode=fast_mode,
                ))

            if res and res.get("success"):
                cookies = res.get("cookies") or []
                page_url = res.get("url") or ""
                try:
                    cookies_json = json.dumps({"url": page_url, "cookies": cookies}, ensure_ascii=False)
                except Exception:
                    cookies_json = json.dumps(cookies, ensure_ascii=False)

                self.cleaned.at[idx, "cookies_raw"] = cookies_json
                self.cleaned.at[idx, "cookie_url"] = page_url

                return {
                    "row_index": int(row.get("row_index")) if str(row.get("row_index")) != "nan" else None,
                    "email": email,
                    "success": True,
                    "url": page_url,
                    "tv_success": bool(res.get("tv_success")),
                    "sign_state": False,
                    "hold_state": False,
                }
            else:
                msg = res.get("message") if isinstance(res, dict) else "Đăng nhập thất bại."
                sign_state = self._is_sign_prompt_message(msg)
                hold_state = self._is_payment_hold_message(msg)
                return {
                    "row_index": int(row.get("row_index")) if str(row.get("row_index")) != "nan" else None,
                    "email": email,
                    "success": False,
                    "message": msg,
                    "sign_state": sign_state,
                    "hold_state": hold_state,
                }
        except Exception as e:
            msg = f"Lỗi: {e}"
            sign_state = self._is_sign_prompt_message(msg)
            hold_state = self._is_payment_hold_message(msg)
            return {
                "row_index": int(row.get("row_index")) if str(row.get("row_index")) != "nan" else None,
                "email": email,
                "success": False,
                "message": msg,
                "sign_state": sign_state,
                "hold_state": hold_state,
            }

    def _get_proxy_config(self, row_proxy=None):
        """
        Get proxy configuration. Priority:
        1. Row-specific proxy (from Excel)
        2. Global proxy from UI (if enabled)
        Returns None if no proxy should be used.
        """
        # Check row-specific proxy first
        if row_proxy:
            proxy_str = str(row_proxy).strip()
            if proxy_str:
                proxy_dict = parse_proxy(proxy_str)
                if proxy_dict:
                    return proxy_dict
        
        # Check global proxy setting
        if self.proxy_enable_var.get():
            proxy_str = str(self.proxy_var.get() or "").strip()
            if proxy_str:
                proxy_dict = parse_proxy(proxy_str)
                if proxy_dict:
                    return proxy_dict
        
        return None

    def _format_proxy(self, proxy: dict) -> str:
        if not proxy:
            return ""
        server = proxy.get("server") or ""
        user = proxy.get("username")
        return f"{server} (user:{user})" if user else server

    def _compute_window_position(self, slot_index: int, width: int, height: int):
        # Arrange windows in a screen-aware grid, left->right then top->bottom
        try:
            screen_w = int(self.root.winfo_screenwidth())
            screen_h = int(self.root.winfo_screenheight())
        except Exception:
            screen_w, screen_h = 1366, 768

        margin_x = 12
        margin_y = 50  # leave space for taskbar/title
        cell_w = width + margin_x
        cell_h = height + margin_y
        cols = max(1, screen_w // max(1, cell_w))
        if cols < 1:
            cols = 1
        col = slot_index % cols
        row = slot_index // cols
        x = col * cell_w
        y = row * cell_h
        # Keep within screen bounds
        x = max(0, min(x, max(0, screen_w - width)))
        y = max(0, min(y, max(0, screen_h - height)))
        return x, y

    def _log_exception(self, context: str, err: Exception):
        try:
            msg = f"{context}: {err}\n{traceback.format_exc()}"
            logging.error(msg)
            # Also reflect brief info in status bar
            self.status_var.set(f"Error: {context} – {err}")
            self.append_update(f"ERROR - {context}: {err}")
        except Exception:
            pass

    def append_update(self, message: str):
        """Append a message to the Updates board with timestamp."""
        timestamp = datetime.now().strftime("%H:%M:%S")
        entry = f"[{timestamp}] {message}\n"

        def _append():
            try:
                self.updates_text.configure(state="normal")
                self.updates_text.insert("end", entry)
                self.updates_text.see("end")
                self.updates_text.configure(state="disabled")
            except Exception:
                pass

        try:
            self.root.after(0, _append)
        except Exception:
            _append()

    def clear_updates(self):
        """Clear the updates panel."""
        def _clear():
            try:
                self.updates_text.configure(state="normal")
                self.updates_text.delete("1.0", "end")
                self.updates_text.configure(state="disabled")
            except Exception:
                pass
            try:
                self.status_var.set("Updates board cleared.")
            except Exception:
                pass

        try:
            self.root.after(0, _clear)
        except Exception:
            _clear()

    def notify_user(self, message: str, level: str = "info"):
        """Route user-facing notifications to the updates panel."""
        prefix = level.upper()
        self.append_update(f"{prefix}: {message}")

    def request_emergency_stop(self):
        """Signal all background tasks to stop as soon as possible."""
        self.stop_event.set()
        self.status_var.set("Đã yêu cầu dừng tool khẩn cấp. Đợi hoàn tất tác vụ hiện tại...")
        self.notify_user("Đã gửi yêu cầu dừng. Tool sẽ dừng sau khi hoàn tất tác vụ đang chạy.", "warning")

    def _json_default(self, obj):
        try:
            import numpy as np
            if isinstance(obj, np.integer):
                return int(obj)
            if isinstance(obj, np.floating):
                return float(obj)
            if isinstance(obj, np.bool_):
                return bool(obj)
        except Exception:
            pass
        # Fallback to string to avoid writer failure
        try:
            return obj.__str__()
        except Exception:
            return str(obj)

    def _is_sign_prompt_message(self, message: str) -> bool:
        """Heuristic to detect messages indicating Netflix is showing Sign In/Sign Out."""
        if not message:
            return False
        msg = str(message).lower()
        keywords = [
            "sign in",
            "sign-in",
            "sign out",
            "sign-out",
            "đăng xuất",
            "đăng nhập",
        ]
        return any(k in msg for k in keywords)

    def _is_payment_hold_message(self, message: str) -> bool:
        """Detect when Netflix reports payment hold / billing errors."""
        if not message:
            return False
        msg = str(message).lower()
        keywords = [
            "payment hold",
            "retry your payment",
            "update your payment",
            "update payment method",
            "payment information",
            "account is on hold",
            "tài khoản bị giữ",
            "thanh toán",
            "giữ tài khoản",
        ]
        return any(k in msg for k in keywords)

    async def _is_signin_page(self, page) -> bool:
        """Detect if current page shows a Sign In prompt."""
        try:
            current_url = (page.url or "").lower()
            if "/login" in current_url or "signin" in current_url:
                return True
            selectors = [
                'a[href*="/login"]',
                '[data-uia="header-login-link"]',
                'button[data-uia="sign-in-button"]',
                'button:has-text("Sign In")',
                'a:has-text("Sign In")',
                'button:has-text("Đăng nhập")',
                'a:has-text("Đăng nhập")',
            ]
            for selector in selectors:
                try:
                    el = await page.query_selector(selector)
                    if el and await el.is_visible():
                        return True
                except Exception:
                    continue
        except Exception:
            pass
        return False


    async def _select_any_profile(self, page, attempts: int = 15, delay_ms: int = 80) -> bool:
        """On the Netflix profile gate, click the first available profile as fast as possible."""
        for _ in range(max(1, attempts)):
            try:
                clicked = await page.evaluate(
                    """
                    () => {
                        const selectors = [
                            'a[href*="SwitchProfile"]',
                            'a[href*="switchprofile"]',
                            'a[data-uia="profile-link"]',
                            'a.profile-link',
                            'button[data-uia="profile-button"]',
                            '.profile-button',
                            '.profile-icon',
                            '.profile-avatar',
                            'li.profile a'
                        ];
                        for (const selector of selectors) {
                            const el = document.querySelector(selector);
                            if (el && el.offsetParent !== null) {
                                el.click();
                                return true;
                            }
                        }
                        return false;
                    }
                    """
                )
                if clicked:
                    try:
                        await page.wait_for_function(
                            "document.location.pathname.toLowerCase().includes('/browse') || !document.querySelector('[data-uia=\"profile-gate\"]')",
                            timeout=5000,
                        )
                    except Exception:
                        pass
                    return True
            except Exception as eval_err:
                logging.debug(f"Profile evaluate click failed: {eval_err}")
            try:
                await page.wait_for_timeout(max(20, delay_ms))
            except Exception:
                pass
        return False

    async def _is_profile_gate_visible(self, page):
        selectors = [
            '[data-uia="profile-gate"]',
            '.profile-selection',
            '.profile-gate-container',
            'a[data-uia="profile-link"]',
            'li.profile',
        ]
        for selector in selectors:
            try:
                el = await page.query_selector(selector)
                if el and await el.is_visible():
                    return True
            except Exception:
                continue
        return False

    async def _ensure_profile_selected(self, page, attempts: int = 15, delay_ms: int = 80):
        """Try to click any visible profile immediately after browser loads."""
        try:
            clicked = await self._select_any_profile(page, attempts=attempts, delay_ms=delay_ms)
            if clicked:
                try:
                    await page.wait_for_load_state("networkidle", timeout=5000)
                except Exception:
                    pass
                return True
        except Exception as err:
            logging.debug(f"ensure_profile_selected error: {err}")
        return False

    async def _open_tv_companion_tab(self, context, existing_page=None):
        """Open TV companion tab quickly and ensure the code form is ready."""
        try:
            tv_page = existing_page or await context.new_page()
            await tv_page.goto(
                TV_COMPANION_URL,
                wait_until="domcontentloaded",
                timeout=20000,
            )
            await tv_page.wait_for_selector(
                'input[data-uia*="code"], input[maxlength="8"], input[maxlength="1"]',
                timeout=5000,
                state="visible",
            )
            return tv_page
        except Exception as tv_err:
            logging.error(f"Failed to open TV companion tab: {tv_err}")
            try:
                if existing_page:
                    await existing_page.close()
            except Exception:
                pass
            return None

    def focus_tv_code_entry(self, _event=None):
        try:
            self.tv_code_entry.focus_set()
            current = self.tv_code_entry.get()
            if current:
                # Keep existing digits so user can continue typing after switching windows
                self.tv_code_entry.select_range(tk.END, tk.END)
                self.tv_code_entry.icursor(tk.END)
            else:
                self.tv_code_entry.select_range(0, tk.END)
        except Exception:
            pass

    def _validate_tv_code_input(self, proposed: str) -> bool:
        """Allow input only if alphanumeric portion stays within 8 chars."""
        proposed = proposed or ""
        cleaned = "".join(ch for ch in proposed if ch.isalnum())
        return len(cleaned) <= 8

    def _sanitize_tv_code_var(self, *_args):
        """Keep TV code alphanumeric, uppercase, and max 8 chars."""
        if getattr(self, "_tv_code_trace_paused", False):
            return
        raw = (self.tv_code_var.get() or "").upper()
        filtered = "".join(ch for ch in raw if ch.isalnum())
        if len(filtered) > 8:
            filtered = filtered[:8]
        if filtered != raw:
            self._tv_code_trace_paused = True
            try:
                self.tv_code_var.set(filtered)
            finally:
                self._tv_code_trace_paused = False

    def confirm_tv_code(self):
        raw = (self.tv_code_var.get() or "").strip().replace(" ", "").replace("-", "")
        if len(raw) != 8 or not raw.isalnum():
            self.notify_user("Mã TV phải gồm đúng 8 ký tự (chữ hoặc số).", "error")
            return
        code = raw.upper()
        self.tv_code_queue.append(code)
        self.tv_code_expired_notified = False
        self.tv_code_invalid_notified = False
        self.tv_network_blocked = False
        self.notify_user(f"Đã thêm mã TV vào hàng đợi: {code}.", "info")

    async def _click_enter_code_button(self, tv_page):
        selectors = [
            'button[data-uia="connect-submit-button"]',
            'button[data-uia="enter-code-button"]',
            'button:has-text("Enter Code to Continue")',
            'button:has-text("Continue")',
            'button[type="submit"]',
        ]
        
        max_attempts = 5
        for attempt in range(max_attempts):
            for selector in selectors:
                try:
                    locator = tv_page.locator(selector)
                    count = await locator.count()
                    
                    for idx in range(count or 0):
                        btn = locator.nth(idx)
                        try:
                            visible = await btn.is_visible()
                        except Exception:
                            visible = False
                        
                        if not visible:
                            continue
                        
                        # Chờ nút không bị disable
                        try:
                            await tv_page.wait_for_selector(
                                selector + ":not([disabled])",
                                timeout=2000,
                                state="visible",
                            )
                        except Exception:
                            pass
                        
                        # Thử enable nút nếu bị disable
                        try:
                            is_enabled = await btn.is_enabled()
                            if not is_enabled:
                                await btn.evaluate(
                                    """
                                    el => {
                                        el.disabled = false;
                                        el.removeAttribute('disabled');
                                        el.setAttribute('aria-disabled', 'false');
                                        el.click();
                                    }
                                    """
                                )
                                return True
                        except Exception:
                            pass
                        
                        # Thử click trực tiếp
                        try:
                            await btn.scroll_into_view_if_needed()
                        except Exception:
                            pass
                        
                        # Phương pháp 1: Click bình thường
                        try:
                            await btn.click(timeout=2000, force=False)
                            return True
                        except Exception:
                            pass
                        
                        # Phương pháp 2: Click với force=True
                        try:
                            await btn.click(timeout=2000, force=True)
                            return True
                        except Exception:
                            pass
                        
                        # Phương pháp 3: Click qua evaluate
                        try:
                            await tv_page.evaluate("el => el.click()", btn)
                            return True
                        except Exception:
                            pass
                        
                        # Phương pháp 4: Trigger click event
                        try:
                            await tv_page.evaluate(
                                """
                                btn => {
                                    btn.dispatchEvent(new MouseEvent('click', {bubbles: true, cancelable: true}));
                                }
                                """,
                                btn,
                            )
                            return True
                        except Exception:
                            pass
                
                except Exception:
                    continue
            
            # Thử enter key
            try:
                await tv_page.keyboard.press("Enter")
                return True
            except Exception:
                pass
            
            # Thử tab + enter
            try:
                await tv_page.keyboard.press("Tab")
                await tv_page.wait_for_timeout(100)
                await tv_page.keyboard.press("Enter")
                return True
            except Exception:
                pass
            
            # Delay trước lần thử tiếp
            if attempt < max_attempts - 1:
                await tv_page.wait_for_timeout(500)
        
        return False

    async def _fill_tv_code_if_available(self, tv_page):
        code = (getattr(self, "tv_code_confirmed", "") or "").strip().upper()
        if not tv_page or len(code) != 8:
            return False

        try:
            await tv_page.bring_to_front()
        except Exception:
            pass

        async def _scroll_into_view():
            try:
                await tv_page.evaluate(
                    """
                    () => {
                        window.scrollTo({top: 0, behavior: 'instant'});
                        const input = document.querySelector('input[data-uia*="code"], input[maxlength="8"], input[maxlength="1"]');
                        if (input) input.scrollIntoView({block: 'center', behavior: 'instant'});
                    }
                    """
                )
            except Exception:
                pass

        async def fill_single_field():
            selectors = [
                'input[data-uia="connect-code-input"]',
                'input[data-uia="code-field"]',
                'input[name="code"]',
                'input[maxlength="8"]',
            ]
            for selector in selectors:
                try:
                    field = await tv_page.query_selector(selector)
                    if field and await field.is_visible():
                        await field.evaluate("el => el.value = ''")
                        for char in code:
                            await field.type(char, delay=40)
                        await field.evaluate(
                            """
                            el => {
                                el.dispatchEvent(new Event('input', {bubbles: true}));
                                el.dispatchEvent(new Event('change', {bubbles: true}));
                                el.dispatchEvent(new KeyboardEvent('keyup', {bubbles: true}));
                                el.blur();
                            }
                            """
                        )
                        await _scroll_into_view()
                        await tv_page.wait_for_timeout(1500)
                        return True
                except Exception:
                    continue
            return False

        async def fill_digit_fields():
            try:
                digit_inputs = await tv_page.query_selector_all(
                    'input[maxlength="1"], input[data-uia="connect-code-input-digit"]'
                )
            except Exception:
                digit_inputs = []

            if len(digit_inputs) < len(code):
                return False

            try:
                filled = await tv_page.evaluate(
                    """
                    (code) => {
                        const inputs = document.querySelectorAll('input[maxlength="1"], input[data-uia="connect-code-input-digit"]');
                        if (!inputs || inputs.length < 8) return false;
                        code.split('').forEach((char, idx) => {
                            if (inputs[idx]) {
                                inputs[idx].value = char;
                                inputs[idx].dispatchEvent(new Event('input', {bubbles: true}));
                                inputs[idx].dispatchEvent(new Event('change', {bubbles: true}));
                                inputs[idx].dispatchEvent(new KeyboardEvent('keyup', {bubbles: true}));
                                if (idx < inputs.length - 1) {
                                    inputs[idx + 1].focus();
                                }
                            }
                        });
                        if (inputs[inputs.length - 1]) {
                            inputs[inputs.length - 1].focus();
                            inputs[inputs.length - 1].blur();
                        }
                        return true;
                    }
                    """,
                    code,
                )
                if filled:
                    await _scroll_into_view()
                    await tv_page.wait_for_timeout(1500)
                return bool(filled)
            except Exception:
                for idx, ch in enumerate(code):
                    try:
                        await digit_inputs[idx].fill(ch)
                        await digit_inputs[idx].evaluate(
                            """
                            el => {
                                el.dispatchEvent(new Event("input", {bubbles: true}));
                                el.dispatchEvent(new Event("change", {bubbles: true}));
                                el.dispatchEvent(new KeyboardEvent("keyup", {bubbles: true}));
                            }
                            """
                        )
                        await tv_page.wait_for_timeout(50)
                    except Exception:
                        return False
                try:
                    await digit_inputs[-1].focus()
                    await tv_page.wait_for_timeout(300)
                except Exception:
                    pass
                return True

        async def fill_inputs():
            if await fill_digit_fields():
                return True
            return await fill_single_field()

        async def submit_code():
            await tv_page.wait_for_timeout(1000)
            button_selectors = [
                'button[data-uia="connect-submit-button"]',
                'button[data-uia="enter-code-button"]',
                'button:has-text("Enter Code to Continue")',
                'button:has-text("Continue")',
                'button[type="submit"]',
            ]
            for selector in button_selectors:
                try:
                    btn = await tv_page.query_selector(selector)
                    if btn and await btn.is_visible():
                        try:
                            await tv_page.wait_for_selector(
                                selector + ":not([disabled])",
                                timeout=8000,
                                state="visible",
                            )
                        except Exception:
                            pass
                        try:
                            await btn.click(timeout=2000, force=False)
                            return True
                        except Exception:
                            pass
                        try:
                            await btn.click(timeout=2000, force=True)
                            return True
                        except Exception:
                            pass
                        try:
                            await tv_page.evaluate("btn => btn.click()", btn)
                            return True
                        except Exception:
                            pass
                        try:
                            await tv_page.evaluate(
                                """
                                btn => {
                                    btn.disabled = false;
                                    btn.click();
                                }
                                """,
                                btn,
                            )
                            return True
                        except Exception:
                            pass
                except Exception:
                    continue
            try:
                await tv_page.wait_for_timeout(200)
                clicked = await tv_page.evaluate(
                    """
                    () => {
                        const buttons = Array.from(document.querySelectorAll('button'));
                        const targetBtn = buttons.find(btn => {
                            const text = btn.innerText.toLowerCase();
                            return text.includes('enter code') || text.includes('continue') || text.includes('submit');
                        });
                        if (targetBtn) {
                            targetBtn.disabled = false;
                            targetBtn.click();
                            return true;
                        }
                        return false;
                    }
                    """
                )
                if clicked:
                    return True
            except Exception:
                pass
            try:
                await tv_page.keyboard.press("Enter")
                return True
            except Exception:
                pass
            try:
                await tv_page.keyboard.press("Tab")
                await tv_page.wait_for_timeout(100)
                await tv_page.keyboard.press("Enter")
                return True
            except Exception:
                pass
            return False

        max_attempts = 3
        attempts_used = 0
        wait_cycles = 0

        while attempts_used < max_attempts and wait_cycles < max_attempts * 5:
            if await self._quick_check_tv_success(tv_page):
                self.tv_code_confirmed = ""
                self.notify_user("Đăng nhập TV bằng code thành công.", "info")
                return True

            filled = await fill_inputs()
            if not filled:
                wait_cycles += 1
                await tv_page.wait_for_timeout(300)
                continue

            attempts_used += 1

            await tv_page.wait_for_timeout(2000)

            if not await submit_code():
                await tv_page.wait_for_timeout(500)
                if not await submit_code():
                    continue

            try:
                await tv_page.wait_for_load_state("networkidle", timeout=3000)
            except Exception:
                pass

            await tv_page.wait_for_timeout(250)
            result = await self._await_tv_code_result(tv_page, max_wait_ms=15000)

            if result == "success":
                self.tv_code_confirmed = ""
                self.notify_user("Đăng nhập TV bằng code thành công.", "info")
                return True

            if result == "expired":
                self._notify_tv_code_expired()
                return False

            if result == "invalid":
                self._notify_tv_code_invalid()
                return False

            if result == "network":
                self._notify_tv_network_block()
                return False

            idle_checks = 0
            while idle_checks < 5 and result != "entry":
                await tv_page.wait_for_timeout(600)
                if await self._quick_check_tv_success(tv_page):
                    self.tv_code_confirmed = ""
                    self.notify_user("Đăng nhập TV bằng code thành công.", "info")
                    return True
                still_entry = await self._is_tv_code_entry_active(tv_page)
                if still_entry and await self._fill_tv_code_gaps(tv_page):
                    result = "entry"
                    break
                if await self._has_tv_network_block_message(tv_page):
                    self._notify_tv_network_block()
                    return False
                if await self._has_tv_code_error_message(tv_page):
                    self._notify_tv_code_invalid()
                    return False
                idle_checks += 1

            if self._is_tv_page_in_browse_state(tv_page):
                self._notify_tv_code_expired()
                return False

        if await self._quick_check_tv_success(tv_page):
            self.tv_code_confirmed = ""
            self.notify_user("Đăng nhập TV bằng code thành công.", "info")
            return True

        if self._is_tv_page_in_browse_state(tv_page):
            self._notify_tv_code_expired()
        elif await self._has_tv_network_block_message(tv_page):
            self._notify_tv_network_block()
        elif await self._has_tv_code_error_message(tv_page):
            self._notify_tv_code_invalid()
        else:
            self.notify_user("Đã thử nhiều lần nhưng chưa thấy trang xác nhận. Giữ cửa sổ Chrome mở để kiểm tra thủ công.", "warning")

        return False

    async def _quick_check_tv_success(self, tv_page, timeout_ms: int = 1000) -> bool:
        """Fast check to determine if the TV success confirmation is visible."""
        success_selectors = [
            'div[data-uia="connect-success"]',
            'div[data-uia="connect-success-header"]',
            'svg[data-uia*="success"]',
        ]
        for selector in success_selectors:
            try:
                el = await tv_page.query_selector(selector)
                if el and await el.is_visible():
                    return True
            except Exception:
                continue
        success_markers = [
            "now you can enjoy netflix on your tv",
            "enjoy netflix on your tv",
        ]
        try:
            body_text = await tv_page.inner_text("body", timeout=timeout_ms)
            if body_text:
                lowered = body_text.lower()
                if any(marker in lowered for marker in success_markers):
                    return True
        except Exception:
            pass
        return False

    async def _await_tv_code_result(self, tv_page, max_wait_ms: int = 20000) -> str:
        """
        Observe the TV page after submitting the code and decide whether
        it resulted in success, stayed on the entry form, or timed out.
        Returns: "success", "entry", "expired", or "unknown".
        """
        deadline = time.time() + max(1, max_wait_ms / 1000)
        while time.time() < deadline:
            if await self._wait_for_tv_success_page(tv_page, timeout_ms=800):
                return "success"
            if self._is_tv_page_in_browse_state(tv_page):
                return "expired"
            if await self._has_tv_network_block_message(tv_page):
                return "network"
            if await self._has_tv_code_error_message(tv_page):
                return "invalid"
            entry_visible = await self._is_tv_code_entry_active(tv_page)
            if entry_visible:
                return "entry"
            try:
                await tv_page.wait_for_timeout(500)
            except Exception:
                pass
        return "unknown"

    async def _wait_for_tv_success_page(self, tv_page, timeout_ms: int = 25000) -> bool:
        """
        Wait until the TV companion tab shows the success confirmation (green check screen).
        Returns True if detected, False on timeout.
        """
        success_selectors = [
            'div[data-uia="connect-success"]',
            'div[data-uia="connect-success-header"]',
            'div[data-uia="contextual-success"]',
            'div.success',
            'svg[data-uia*="success"]',
            'button:has-text("Download Now")',
        ]
        success_markers = [
            "now you can enjoy netflix on your tv",
            "enjoy netflix on your tv",
            "you can enjoy netflix on your tv",
            "download now",
            "take netflix on the road with the mobile app",
        ]
        deadline = time.time() + max(1, timeout_ms / 1000)

        while time.time() < deadline:
            for selector in success_selectors:
                try:
                    el = await tv_page.query_selector(selector)
                    if el and await el.is_visible():
                        return True
                except Exception:
                    continue
            try:
                body_text = await tv_page.inner_text("body")
                if body_text:
                    lower = body_text.lower()
                    if any(marker in lower for marker in success_markers):
                        return True
            except Exception:
                pass
            try:
                await tv_page.wait_for_timeout(400)
            except Exception:
                pass
        logging.warning("TV code submitted but success screen not detected before timeout.")
        return False

    async def _is_tv_code_entry_active(self, tv_page) -> bool:
        """Detect whether the TV code entry UI is still visible."""
        if not tv_page:
            return False
        entry_selectors = [
            'input[data-uia="connect-code-input"]',
            'input[data-uia="code-field"]',
            'input[name="code"]',
            'input[maxlength="8"]',
            'input[data-uia="connect-code-input-digit"]',
            'input[maxlength="1"]',
            '[data-uia="connect-code-entry"]',
        ]
        for selector in entry_selectors:
            try:
                el = await tv_page.query_selector(selector)
                if el and await el.is_visible():
                    return True
            except Exception:
                continue
        return False

    def _notify_tv_code_expired(self):
        if getattr(self, "tv_code_expired_notified", False):
            return
        self.tv_code_expired_notified = True

        def _alert():
            self.tv_code_confirmed = ""
            self.notify_user("Mã TV đã hết hạn hoặc đã được sử dụng.", "error")

        try:
            self.root.after(0, _alert)
        except Exception:
            # Fallback if root is unavailable
            _alert()

    def _notify_tv_code_invalid(self):
        if getattr(self, "tv_code_invalid_notified", False):
            return
        self.tv_code_invalid_notified = True

        def _alert():
            self.tv_code_confirmed = ""
            self.notify_user("Mã TV không đúng hoặc đã được sử dụng.", "error")

        try:
            self.root.after(0, _alert)
        except Exception:
            _alert()

    def _notify_tv_network_block(self):
        if getattr(self, "tv_network_blocked", False):
            return
        self.tv_network_blocked = True

        def _alert():
            self.tv_code_confirmed = ""
            self.notify_user("Netflix báo 'Something went wrong'. Hãy đổi mạng/IP rồi thử lại.", "error")

        try:
            self.root.after(0, _alert)
        except Exception:
            _alert()

    def _is_tv_page_in_browse_state(self, tv_page) -> bool:
        try:
            url = (tv_page.url or "").lower()
        except Exception:
            return False
        tokens = ["/browse", "/profiles", "/profile"]
        return any(token in url for token in tokens)

    async def _has_tv_code_error_message(self, tv_page) -> bool:
        if not tv_page:
            return False
        try:
            body = await tv_page.inner_text("body")
            if body and "that code wasn" in body.lower():
                return True
        except Exception:
            pass
        return False

    async def _has_tv_network_block_message(self, tv_page) -> bool:
        if not tv_page:
            return False
        try:
            body = await tv_page.inner_text("body")
            if body:
                lower = body.lower()
                if "something went wrong" in lower and "tv remote" in lower:
                    return True
        except Exception:
            pass
        return False

    async def _detect_payment_hold_modal(self, page):
        """Return (True, text) if Netflix shows payment-hold modal shortly after login."""
        selectors = [
            'div[data-uia="notification"]',
            'div[role="dialog"]',
            'div[data-uia="contextual-dialog"]',
            '.focus-trap-wrapper',
            '.basic-dialog',
            '.error-modal',
        ]
        keywords = [
            "account is on hold",
            "retry your payment",
            "update your payment",
            "update payment method",
            "contact your provider",
            "payment information",
        ]
        try:
            await page.wait_for_timeout(1000)
        except Exception:
            pass
        for selector in selectors:
            try:
                elements = await page.query_selector_all(selector)
            except Exception:
                continue
            for el in elements:
                try:
                    if not await el.is_visible():
                        continue
                    text = (await el.inner_text()).strip().lower()
                    if any(key in text for key in keywords):
                        return True, text
                except Exception:
                    continue
        return False, ""

    def _run_login_by_cookies_thread(self, idx, cookies_list, fast_mode: bool = False):
        try:
            row_proxy = self.cleaned.at[idx, "proxy"] if self.cleaned is not None else None
            proxy_config = self._get_proxy_config(row_proxy)
            result = asyncio.run(
                self._login_netflix_by_cookies_async(
                    cookies_list,
                    headless=False,
                    slot_index=0,
                    proxy=proxy_config,
                    fast_mode=fast_mode,
                )
            )
        except Exception as e:
            self.root.after(0, lambda err=e: self._log_exception("Playwright error in _run_login_by_cookies_thread", err))
            self.root.after(0, lambda err=e: self.notify_user(f"Lỗi! Ngừng tool. Chi tiết: {err}", "error"))
            return

        try:
            row_label = int(self.cleaned.at[idx, "row_index"])
        except Exception:
            row_label = idx + 1

        if not result or not result.get("success"):
            msg = result.get("message") if isinstance(result, dict) else "Đăng nhập bằng cookies thất bại."
            self.notify_user(f"Cookie login failed for row {row_label}: {msg}", "error")
            return

        # Cookies may have been refreshed, update them
        new_cookies = result.get("cookies") or cookies_list
        page_url = result.get("url") or ""
        try:
            cookies_json = json.dumps({"url": page_url, "cookies": new_cookies}, ensure_ascii=False)
        except Exception:
            cookies_json = json.dumps(new_cookies, ensure_ascii=False)

        def apply_updates():
            # Update DataFrame with refreshed cookies
            self.cleaned.at[idx, "cookies_raw"] = cookies_json
            self.cleaned.at[idx, "cookie_url"] = page_url
            self.refresh_table()
            # Reselect and show cookies
            try:
                self.tree.selection_set(str(idx))
            except Exception:
                pass
            # Cookies viewer removed; skip UI update.
            self.notify_user(f"Cookie login success for row {row_label}: cookies refreshed.", "info")

        self.root.after(0, apply_updates)

    def _run_tv_login_for_row(self, idx: int, code: str, slot_index: int = 0) -> dict:
        row = self.cleaned.loc[idx]
        email = str(row.get("email") or "").strip()
        cookies_raw = str(row.get("cookies_raw") or "").strip()
        row_proxy = row.get("proxy")

        if not cookies_raw:
            return {
                "row_index": row.get("row_index"),
                "email": email,
                "success": False,
                "message": "Thiếu cookies cho tài khoản này."
            }

        try:
            cookies_obj = json.loads(cookies_raw)
            cookies_list = cookies_obj.get("cookies") if isinstance(cookies_obj, dict) else cookies_obj
        except Exception:
            cookies_list = None

        if not isinstance(cookies_list, list) or not cookies_list:
            return {
                "row_index": row.get("row_index"),
                "email": email,
                "success": False,
                "message": "Cookies JSON không hợp lệ."
            }

        proxy_config = self._get_proxy_config(row_proxy)

        try:
            self.tv_code_confirmed = code
            res = asyncio.run(self._login_tv_code_async(
                cookies_list,
                headless=False,
                slot_index=slot_index,
                proxy=proxy_config,
            ))
        except Exception as e:
            self._log_exception("TV code login error", e)
            self.tv_code_confirmed = ""
            return {
                "row_index": row.get("row_index"),
                "email": email,
                "success": False,
                "message": str(e)
            }
        finally:
            self.tv_code_confirmed = ""

        if res and res.get("success"):
            cookies = res.get("cookies") or []
            page_url = res.get("url") or ""
            try:
                cookies_json = json.dumps({"url": page_url, "cookies": cookies}, ensure_ascii=False)
            except Exception:
                cookies_json = json.dumps(cookies, ensure_ascii=False)
            self.cleaned.at[idx, "cookies_raw"] = cookies_json
            self.cleaned.at[idx, "cookie_url"] = page_url
            return {
                "row_index": int(row.get("row_index")) if str(row.get("row_index")) != "nan" else None,
                "email": email,
                "success": True,
                "url": page_url,
                "tv_success": bool(res.get("tv_success")),
            }

        return {
            "row_index": row.get("row_index"),
            "email": email,
            "success": False,
            "message": (res or {}).get("message", "TV login thất bại.")
        }

    async def _login_tv_code_async(
        self,
        cookies_list: list,
        headless: bool = False,
        slot_index: int = 0,
        proxy: dict = None,
    ):
        try:
            async with async_playwright() as p:
                w = max(100, int(self.win_w_var.get() or 320))
                h = max(100, int(self.win_h_var.get() or 200))
                x, y = self._compute_window_position(slot_index, w, h)
                if headless:
                    launch_args = [
                        "--disable-blink-features=AutomationControlled",
                        "--disable-dev-shm-usage",
                        "--no-sandbox",
                        "--disable-setuid-sandbox",
                        "--mute-audio",
                    ]
                else:
                    launch_args = [
                        f"--window-size={w},{h}",
                        f"--window-position={x},{y}",
                        "--mute-audio",
                    ]
                browser = await p.chromium.launch(headless=headless, args=launch_args)

                context_options = {"viewport": {"width": w, "height": h}}
                if proxy:
                    context_options["proxy"] = proxy

                context = await browser.new_context(**context_options)
                if proxy:
                    self.notify_user(f"Đã kết nối proxy {self._format_proxy(proxy)}", "info")

                try:
                    await context.add_cookies(cookies_list)
                except Exception as e:
                    await browser.close()
                    return {"success": False, "message": f"Không thể thêm cookies: {e}"}

                try:
                    tv_page = await context.new_page()
                    await tv_page.goto(TV_COMPANION_URL, wait_until="domcontentloaded", timeout=20000)
                except Exception as tv_err:
                    await browser.close()
                    return {"success": False, "message": f"Không mở được trang TV2: {tv_err}"}

                if not tv_page:
                    await browser.close()
                    return {"success": False, "message": "Không mở được trang TV2."}

                try:
                    await tv_page.bring_to_front()
                except Exception:
                    pass

                filled_tv = await self._fill_tv_code_if_available(tv_page)
                cookies = await context.cookies()
                await browser.close()
                return {
                    "success": True,
                    "cookies": cookies,
                    "url": TV_COMPANION_URL,
                    "tv_success": bool(filled_tv),
                }
        except Exception as ex:
            return {"success": False, "message": str(ex)}

    async def _login_netflix_async(
        self,
        email: str,
        password: str,
        headless: bool = False,
        slot_index: int = 0,
        proxy: dict = None,
        fast_mode: bool = False,
    ):
        """Attempt Netflix login using Playwright. Returns dict with success, cookies, url, message."""
        try:
            async with async_playwright() as p:
                w = max(100, int(self.win_w_var.get() or 360))
                h = max(100, int(self.win_h_var.get() or 240))
                x, y = self._compute_window_position(slot_index, w, h)
                launch_args = [] if headless else [f"--window-size={w},{h}", f"--window-position={x},{y}"]
                browser = await p.chromium.launch(headless=headless, args=launch_args)
                
                # Configure context with proxy if provided
                context_options = {"viewport": {"width": w, "height": h}}
                if proxy:
                    context_options["proxy"] = proxy
                
                context = await browser.new_context(**context_options)
                if proxy:
                    self.notify_user(f"Đã kết nối proxy {self._format_proxy(proxy)}", "info")
                tv_page = None
                page = await context.new_page()
                if not fast_mode:
                    try:
                        tv_page = await self._open_tv_companion_tab(context)
                        if tv_page:
                            await page.bring_to_front()
                    except Exception as tv_err:
                        logging.error(f"Failed to open TV companion tab early: {tv_err}")
                try:
                    await page.goto("https://www.netflix.com/vn", timeout=30000)
                except PWTimeoutError:
                    await browser.close()
                    return {"success": False, "message": "Không thể mở trang Netflix (timeout)."}
                await self._ensure_profile_selected(page)

                # Try to reveal login form and fill email
                try:
                    await page.fill('input[name="email"]', email, timeout=10000)
                except PWTimeoutError:
                    await browser.close()
                    return {"success": False, "message": "Không tìm thấy ô nhập email."}

                # Continue into password step / start
                try:
                    await page.click('button[data-uia="nmhp-card-cta+hero_card"]', timeout=10000)
                except PWTimeoutError:
                    try:
                        await page.click('button[type="submit"]', timeout=5000)
                    except Exception:
                        await browser.close()
                        return {"success": False, "message": "Không bấm được nút bắt đầu/tiếp tục."}

                # Fill password
                try:
                    await page.wait_for_selector('input[name="password"]', timeout=10000)
                    await page.fill('input[name="password"]', password, timeout=10000)
                except PWTimeoutError:
                    await page.screenshot(path="netflix_no_password_visible.png", full_page=True)
                    await browser.close()
                    return {"success": False, "message": "Không thấy ô mật khẩu. Có thể trang thay đổi hoặc tài khoản lỗi."}

                # Click sign in
                try:
                    await page.click('button[data-uia="sign-in-button"]', timeout=10000)
                except PWTimeoutError:
                    try:
                        await page.click('button[type="submit"]', timeout=5000)
                    except Exception:
                        await browser.close()
                        return {"success": False, "message": "Không bấm được nút Đăng nhập."}

                # Check result
                try:
                    await page.wait_for_timeout(3000)
                    alert_el = await page.query_selector('div[role="alert"], span[data-uia="alert-message-header"]')
                    if alert_el:
                        text = (await alert_el.inner_text()).strip()
                        await page.screenshot(path="netflix_login_error.png", full_page=True)
                        await browser.close()
                        return {"success": False, "message": f"Login lỗi: {text}"}

                    current_url = page.url
                    if "/browse" in current_url or "profile" in current_url or "/profiles" in current_url:
                        hold_detected, hold_text = await self._detect_payment_hold_modal(page)
                        if hold_detected:
                            await page.screenshot(path="netflix_payment_hold.png", full_page=True)
                            await browser.close()
                            return {"success": False, "message": f"Tài khoản bị giữ: {hold_text[:180]}..."}
                        cookies = await context.cookies()
                        if fast_mode:
                            await browser.close()
                            return {"success": True, "cookies": cookies, "url": current_url, "tv_success": False}
                        try:
                            if not tv_page:
                                tv_page = await self._open_tv_companion_tab(context)
                            if tv_page:
                                filled_tv = await self._fill_tv_code_if_available(tv_page)
                                if filled_tv:
                                    await browser.close()
                                    return {"success": True, "cookies": cookies, "url": current_url, "tv_success": True}
                                if self.tv_code_expired_notified:
                                    await browser.close()
                                    return {"success": False, "message": "Mã TV đã hết hạn. Tool đã dừng."}
                                if self.tv_code_invalid_notified:
                                    await browser.close()
                                    return {"success": False, "message": "Mã TV không đúng hoặc đã được sử dụng. Tool đã dừng."}
                                if self.tv_network_blocked:
                                    await browser.close()
                                    return {"success": False, "message": "IP/mạng đã bị Netflix phát hiện. Tool đã dừng."}
                                await page.bring_to_front()
                        except Exception as tv_err:
                            logging.error(f"Failed to open TV companion tab: {tv_err}")
                        try:
                            await page.wait_for_timeout(KEEP_BROWSER_MS)
                        except Exception:
                            pass
                        await browser.close()
                        return {"success": True, "cookies": cookies, "url": current_url, "tv_success": False}

                    await page.screenshot(path="netflix_unknown_result.png", full_page=True)
                    await browser.close()
                    return {"success": False, "message": "Không chắc kết quả login — xem netflix_unknown_result.png"}
                except Exception as ex:
                    await page.screenshot(path="netflix_exception.png", full_page=True)
                    await browser.close()
                    return {"success": False, "message": f"Lỗi khi kiểm tra kết quả: {ex}"}
        except Exception as ex:
            return {"success": False, "message": f"Playwright lỗi: {ex}"}

    async def _login_netflix_by_cookies_async(
        self,
        cookies_list: list,
        headless: bool = False,
        slot_index: int = 0,
        proxy: dict = None,
        fast_mode: bool = False,
    ):
        """Login to Netflix using existing cookies. Returns dict with success, cookies, url, message."""
        try:
            async with async_playwright() as p:
                w = max(100, int(self.win_w_var.get() or 360))
                h = max(100, int(self.win_h_var.get() or 240))
                x, y = self._compute_window_position(slot_index, w, h)
                launch_args = [] if headless else [f"--window-size={w},{h}", f"--window-position={x},{y}"]
                browser = await p.chromium.launch(headless=headless, args=launch_args)
                
                # Configure context with proxy if provided
                context_options = {"viewport": {"width": w, "height": h}}
                if proxy:
                    context_options["proxy"] = proxy
                
                context = await browser.new_context(**context_options)
                page = await context.new_page()
                if proxy:
                    self.notify_user(f"Đã kết nối proxy {self._format_proxy(proxy)}", "info")
                tv_page = None

                # Add cookies to context
                try:
                    # Ensure cookies have required fields
                    allowed_keys = {"name","value","url","domain","path","expires","httpOnly","secure","sameSite"}
                    for cookie in cookies_list:
                        if "domain" not in cookie:
                            cookie["domain"] = ".netflix.com"
                        if "path" not in cookie:
                            cookie["path"] = "/"

                        # Normalise sameSite value if provided; Playwright expects Strict/Lax/None
                        if "same_site" in cookie and "sameSite" not in cookie:
                            cookie["sameSite"] = cookie.pop("same_site")
                        if "SameSite" in cookie and "sameSite" not in cookie:
                            cookie["sameSite"] = cookie.pop("SameSite")
                        if "sameSite" in cookie:
                            same_site_val = str(cookie["sameSite"]).strip().lower()
                            normalised_map = {
                                "strict": "Strict",
                                "lax": "Lax",
                                "none": "None",
                                "unspecified": "None",
                                "no_restriction": "None",
                                "no-restriction": "None",
                                "default": "Lax",
                            }
                            normalised = normalised_map.get(same_site_val)
                            if normalised:
                                cookie["sameSite"] = normalised
                            else:
                                cookie.pop("sameSite", None)

                        # Remove unsupported keys that commonly appear in exports
                        cookie.pop("same_site", None)
                        cookie.pop("SameSite", None)

                        # Playwright expects cookie names/values as strings
                        if "name" in cookie:
                            cookie["name"] = str(cookie["name"])
                        if "value" in cookie:
                            cookie["value"] = str(cookie["value"])

                        # Strip keys Playwright does not recognise
                        for key in list(cookie.keys()):
                            if key not in allowed_keys:
                                cookie.pop(key, None)

                    await context.add_cookies(cookies_list)
                except Exception as e:
                    await browser.close()
                    return {"success": False, "message": f"Không thể thêm cookies: {e}"}
                if not fast_mode:
                    try:
                        tv_page = await self._open_tv_companion_tab(context)
                        if tv_page:
                            await page.bring_to_front()
                    except Exception as tv_err:
                        logging.error(f"Failed to open TV companion tab early: {tv_err}")
                try:
                    # Go to Netflix homepage
                    await page.goto("https://www.netflix.com/vn", timeout=30000)
                except PWTimeoutError:
                    await browser.close()
                    return {"success": False, "message": "Không thể mở trang Netflix (timeout)."}
                selected_on_load = await self._ensure_profile_selected(page)

                # Early detection: if Sign In elements appear at any time during initial load, stop immediately
                try:
                    for _ in range(10):  # ~1s max
                        if await self._is_signin_page(page):
                            await page.screenshot(path="netflix_signin_prompt.png", full_page=True)
                            await browser.close()
                            return {"success": False, "message": "Cookies lỗi: bị chuyển về trang Sign In."}
                        await page.wait_for_timeout(100)
                except Exception:
                    pass
                
                # Check if logged in
                current_url = page.url or ""
                lowered_url = current_url.lower()

                # Handle profile selection with minimal delay
                profile_gate_keywords = ["/profiles", "profilegate", "switchprofiles", "manageprofiles"]
                gate_visible = False
                try:
                    gate_visible = await self._is_profile_gate_visible(page)
                except Exception:
                    gate_visible = False
                profile_gate_hit = gate_visible or any(key in lowered_url for key in profile_gate_keywords)
                if profile_gate_hit:
                    try:
                        clicked = await self._select_any_profile(page, attempts=15, delay_ms=80)
                        if clicked:
                            try:
                                await page.wait_for_load_state("networkidle", timeout=8000)
                            except Exception:
                                pass
                            current_url = page.url or current_url
                            lowered_url = current_url.lower()
                    except Exception as prof_err:
                        logging.error(f"Failed to select Netflix profile: {prof_err}")
                elif not selected_on_load:
                    await self._ensure_profile_selected(page)

                # If we land back on the sign-in page, cookies are invalid -> stop immediately
                try:
                    signin_detected = await self._is_signin_page(page)
                except Exception:
                    signin_detected = False
                if signin_detected and not ("/browse" in lowered_url or "/profiles" in lowered_url or "/profile" in lowered_url):
                    await page.screenshot(path="netflix_signin_prompt.png", full_page=True)
                    await browser.close()
                    return {"success": False, "message": "Cookies lỗi: bị chuyển về trang Sign In."}

                if "/browse" in lowered_url or "/profiles" in lowered_url or "/profile" in lowered_url:
                    hold_detected, hold_text = await self._detect_payment_hold_modal(page)
                    if hold_detected:
                        await page.screenshot(path="netflix_payment_hold.png", full_page=True)
                        await browser.close()
                        return {"success": False, "message": f"Tài khoản bị giữ: {hold_text[:180]}..."}
                    cookies = await context.cookies()
                    if fast_mode:
                        await browser.close()
                        return {"success": True, "cookies": cookies, "url": current_url, "tv_success": False}
                    # Successfully logged in with cookies -> ensure single TV tab is ready
                    try:
                        if not tv_page:
                            tv_page = await self._open_tv_companion_tab(context)
                        if tv_page:
                            filled_tv = await self._fill_tv_code_if_available(tv_page)
                            if filled_tv:
                                cookies = await context.cookies()
                                await browser.close()
                                return {"success": True, "cookies": cookies, "url": current_url, "tv_success": True}
                            if self.tv_code_expired_notified:
                                await browser.close()
                                return {"success": False, "message": "Mã TV đã hết hạn. Tool đã dừng."}
                            if self.tv_code_invalid_notified:
                                await browser.close()
                                return {"success": False, "message": "Mã TV không đúng hoặc đã được sử dụng. Tool đã dừng."}
                            if self.tv_network_blocked:
                                await browser.close()
                                return {"success": False, "message": "IP/mạng đã bị Netflix phát hiện. Tool đã dừng."}
                            await page.bring_to_front()
                    except Exception as tv_err:
                        logging.error(f"Failed to open TV companion tab: {tv_err}")
                    try:
                        await page.wait_for_timeout(KEEP_BROWSER_MS)
                    except Exception:
                        pass
                    await browser.close()
                    return {"success": True, "cookies": cookies, "url": current_url, "tv_success": False}
                
                # Check for login page or error
                if "/login" in lowered_url or "signin" in lowered_url:
                    await page.screenshot(path="netflix_cookies_expired.png", full_page=True)
                    await browser.close()
                    return {"success": False, "message": "Cookies đã hết hạn hoặc không hợp lệ. Cần đăng nhập lại bằng email/password."}
                
                # Unknown state
                await page.screenshot(path="netflix_cookies_unknown.png", full_page=True)
                await browser.close()
                return {"success": False, "message": "Đăng nhập bằng cookies thất bại (kiểm tra netflix_cookies_unknown.png)."}
        except Exception as ex:
            return {"success": False, "message": f"Playwright lỗi: {ex}"}

if __name__ == "__main__":
    root = tk.Tk()
    app = App(root)
    root.mainloop()
 
