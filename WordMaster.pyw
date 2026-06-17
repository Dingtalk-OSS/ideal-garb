#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
WordMaster - 桌面背单词助手
功能：开机推送单词、点击显示释义、发音、已背标记、速览模式、收藏导出
"""

import tkinter as tk
from tkinter import ttk, messagebox, simpledialog
import sqlite3
import random
import subprocess
import json
import os
import sys
import time
import threading
import socket
from datetime import datetime, date, timedelta
from pathlib import Path
from collections import deque
try:
    import pystray
    from PIL import Image, ImageDraw
    HAS_TRAY = True
except ImportError:
    HAS_TRAY = False




# ─── 数据库管理 ───
class Database:
    def __init__(self, db_path=None):
        if db_path is None:
            db_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "words.db")
        self.db_path = db_path
        self.conn = sqlite3.connect(db_path, check_same_thread=False)
        self.lock = threading.Lock()
        self._init_db()
        self._seed_words()

    def _init_db(self):
        with self.lock:
            c = self.conn.cursor()
            c.executescript("""
                CREATE TABLE IF NOT EXISTS words (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    word TEXT UNIQUE NOT NULL,
                    phonetic TEXT DEFAULT '',
                    meaning TEXT DEFAULT '',
                    example TEXT DEFAULT ''
                );
                CREATE TABLE IF NOT EXISTS user_words (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    word_id INTEGER NOT NULL,
                    status TEXT DEFAULT 'new',
                    learned_count INTEGER DEFAULT 0,
                    last_seen DATE,
                    first_seen DATE DEFAULT (date('now')),
                    FOREIGN KEY (word_id) REFERENCES words(id)
                );
                CREATE TABLE IF NOT EXISTS favorites (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    word_id INTEGER NOT NULL,
                    added_date DATE DEFAULT (date('now')),
                    FOREIGN KEY (word_id) REFERENCES words(id)
                );
                CREATE TABLE IF NOT EXISTS settings (
                    key TEXT PRIMARY KEY,
                    value TEXT
                );
                CREATE INDEX IF NOT EXISTS idx_user_words_status ON user_words(status);
                CREATE INDEX IF NOT EXISTS idx_favorites_word_id ON favorites(word_id);
                CREATE UNIQUE INDEX IF NOT EXISTS idx_favorites_unique ON favorites(word_id);
            """)
            self.conn.commit()

    def _seed_words(self):
        """数据库预装词库，无需做任何事"""
        pass

    def get_unlearned_words(self, limit=50):
        """获取未背过的单词（优先从未背或间隔最久的开始）"""
        with self.lock:
            c = self.conn.cursor()
            rows = c.execute("""
                SELECT w.id, w.word, w.phonetic, w.meaning, w.example, uw.status
                FROM words w
                LEFT JOIN user_words uw ON w.id = uw.word_id
                WHERE uw.status != 'learned'
                ORDER BY uw.last_seen ASC NULLS FIRST, RANDOM()
                LIMIT ?
            """, (limit,)).fetchall()
            if not rows:
                # 所有都背过了，重置循环
                rows = c.execute("""
                    SELECT w.id, w.word, w.phonetic, w.meaning, w.example, uw.status
                    FROM words w
                    JOIN user_words uw ON w.id = uw.word_id
                    ORDER BY RANDOM() LIMIT ?
                """, (limit,)).fetchall()
            return rows

    def get_random_word(self):
        """获取一个随机单词"""
        with self.lock:
            c = self.conn.cursor()
            return c.execute("""
                SELECT w.id, w.word, w.phonetic, w.meaning, w.example, uw.status
                FROM words w LEFT JOIN user_words uw ON w.id = uw.word_id
                ORDER BY RANDOM() LIMIT 1
            """).fetchone()

    def get_all_words(self):
        with self.lock:
            c = self.conn.cursor()
            return c.execute("""
                SELECT w.id, w.word, w.phonetic, w.meaning, w.example, uw.status
                FROM words w
                LEFT JOIN user_words uw ON w.id = uw.word_id
                ORDER BY w.word
            """).fetchall()

    def mark_learned(self, word_id):
        with self.lock:
            c = self.conn.cursor()
            existing = c.execute("SELECT id FROM user_words WHERE word_id = ?", (word_id,)).fetchone()
            if existing:
                c.execute("""
                    UPDATE user_words SET status = 'learned', learned_count = learned_count + 1, last_seen = date('now')
                    WHERE word_id = ?
                """, (word_id,))
            else:
                c.execute("INSERT INTO user_words (word_id, status, learned_count, last_seen) VALUES (?, 'learned', 1, date('now'))", (word_id,))
            self.conn.commit()

    def add_favorite(self, word_id):
        with self.lock:
            c = self.conn.cursor()
            try:
                c.execute("INSERT INTO favorites (word_id) VALUES (?)", (word_id,))
                self.conn.commit()
                return True
            except sqlite3.IntegrityError:
                return False

    def remove_favorite(self, word_id):
        with self.lock:
            c = self.conn.cursor()
            c.execute("DELETE FROM favorites WHERE word_id = ?", (word_id,))
            self.conn.commit()

    def is_favorite(self, word_id):
        with self.lock:
            c = self.conn.cursor()
            return c.execute("SELECT 1 FROM favorites WHERE word_id = ?", (word_id,)).fetchone() is not None

    def get_favorites(self):
        with self.lock:
            c = self.conn.cursor()
            return c.execute("""
                SELECT w.id, w.word, w.phonetic, w.meaning, w.example, f.added_date
                FROM favorites f
                JOIN words w ON f.word_id = w.id
                ORDER BY f.added_date DESC
            """).fetchall()

    def export_favorites_to_excel(self):
        """导出收藏到 Excel"""
        favorites = self.get_favorites()
        if not favorites:
            return None

        export_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "导出")
        os.makedirs(export_dir, exist_ok=True)
        filename = f"收藏单词_{date.today().isoformat()}.xlsx"
        filepath = os.path.join(export_dir, filename)

        try:
            from openpyxl import Workbook
            wb = Workbook()
            ws = wb.active
            ws.title = "收藏单词"
            ws.append(["ID", "单词", "音标", "释义", "例句", "收藏日期"])
            for row in favorites:
                ws.append(row)
            # 调整列宽
            for col in ['A', 'B', 'C', 'D', 'E', 'F']:
                ws.column_dimensions[col].width = 20
            wb.save(filepath)
            return filepath
        except ImportError:
            # 无 openpyxl 时导出 CSV
            csv_path = filepath.replace('.xlsx', '.csv')
            import csv
            with open(csv_path, 'w', encoding='utf-8-sig', newline='') as f:
                writer = csv.writer(f)
                writer.writerow(["ID", "单词", "音标", "释义", "例句", "收藏日期"])
                writer.writerows(favorites)
            return csv_path

    def get_setting(self, key, default=None):
        with self.lock:
            c = self.conn.cursor()
            row = c.execute("SELECT value FROM settings WHERE key = ?", (key,)).fetchone()
            return row[0] if row else default

    def set_setting(self, key, value):
        with self.lock:
            c = self.conn.cursor()
            c.execute("INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)", (key, str(value)))
            self.conn.commit()

    def get_stats(self):
        with self.lock:
            c = self.conn.cursor()
            total = c.execute("SELECT COUNT(*) FROM words").fetchone()[0]
            learned = c.execute("SELECT COUNT(*) FROM user_words WHERE status = 'learned'").fetchone()[0]
            fav_count = c.execute("SELECT COUNT(*) FROM favorites").fetchone()[0]
            new_today = c.execute("SELECT COUNT(*) FROM user_words WHERE last_seen = date('now')").fetchone()[0]
            return total, learned, fav_count, new_today

    def close(self):
        self.conn.close()


# ─── 发音功能 ───
def speak_word(word):
    """用 Windows SAPI 朗读单词"""
    try:
        subprocess.Popen(
            ['powershell', '-NoProfile', '-Command',
             f'Add-Type -AssemblyName System.Speech; '
             f'$s=New-Object System.Speech.Synthesis.SpeechSynthesizer; '
             f'$s.Speak("{word}")'],
            creationflags=subprocess.CREATE_NO_WINDOW,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL
        )
    except Exception:
        pass


# ─── 推送窗口 ───
class PushWindow:
    def __init__(self, db, on_browse=None):
        self.db = db
        self.on_browse = on_browse
        self.window = None
        self.word_data = None
        self.meaning_shown = False
        self.auto_close_id = None

    def show(self):
        word_list = self.db.get_unlearned_words(limit=1)
        if not word_list:
            return
        self.word_data = word_list[0]
        word_id, word, phonetic, meaning, example, status = self.word_data

        self.window = tk.Toplevel()
        self.window.title("📖 今日单词")
        self.window.geometry("420x420+%d+%d" % (
            self.window.winfo_screenwidth() - 460,
            self.window.winfo_screenheight() - 460
        ))
        self.window.attributes('-topmost', True)
        self.window.resizable(False, False)
        self.window.protocol("WM_DELETE_WINDOW", self.close)

        # 主框架
        main_frame = ttk.Frame(self.window, padding="15")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # ─── 顶部区域（固定） ───
        ttk.Button(main_frame, text="[朗读]", command=lambda: speak_word(word)).pack(anchor=tk.W)
        ttk.Label(main_frame, text=phonetic, font=("微软雅黑", 10), foreground="gray").pack(anchor=tk.W, pady=(2, 0))
        ttk.Label(main_frame, text=word, font=("微软雅黑", 28, "bold"),
                  foreground="#2B5797").pack(pady=(6, 6), anchor=tk.CENTER)

        # ─── 中间区域（可扩展） ───
        self.content_frame = ttk.Frame(main_frame)
        self.content_frame.pack(fill=tk.BOTH, expand=True)

        self.reveal_btn = ttk.Button(
            self.content_frame, text="显示释义",
            command=self._toggle_meaning, style="Accent.TButton"
        )
        self.reveal_btn.pack(pady=(6, 6))

        # 释义和例句（使用 grid 布局，初始隐藏）
        self.detail_frame = ttk.Frame(self.content_frame)
        self.detail_frame.pack(fill=tk.BOTH, expand=True)

        self.meaning_str = tk.StringVar()
        tk.Label(self.detail_frame, textvariable=self.meaning_str,
                 font=("Arial", 12), wraplength=370, justify=tk.LEFT).pack(fill=tk.X, pady=(0, 6))

        self.example_str = tk.StringVar()
        tk.Label(self.detail_frame, textvariable=self.example_str,
                 font=("Arial", 10, "italic"), wraplength=370, justify=tk.LEFT,
                 fg="#555555").pack(fill=tk.X)

        # 默认隐藏细节区域
        self.detail_frame.pack_forget()

        # ─── 底部按钮（紧贴下边框） ───
        sep = ttk.Separator(main_frame, orient='horizontal')
        sep.pack(fill=tk.X, pady=(8, 0))

        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=(8, 0))

        ttk.Button(btn_frame, text="已背会",
                   command=self._mark_learned,
                   style="Success.TButton").pack(side=tk.LEFT, padx=(0, 4))

        ttk.Button(btn_frame, text="收藏",
                   command=self._toggle_favorite).pack(side=tk.LEFT, padx=4)

        ttk.Button(btn_frame, text="速览模式",
                   command=self._open_browse).pack(side=tk.RIGHT, padx=(4, 0))

        self.countdown = 60
        self.countdown_label = ttk.Label(main_frame, text=f"⏱ {self.countdown}s后自动关闭",
                                          font=("微软雅黑", 8), foreground="gray")
        self.countdown_label.pack(pady=(4, 0))
        self._start_auto_close()

        self.window.bind('<KeyPress>', lambda e: self._on_key(e))

    def _toggle_meaning(self):
        if not self.word_data:
            return
        _, word, _, meaning, example, _ = self.word_data
        if self.meaning_shown:
            self.detail_frame.pack_forget()
            self.reveal_btn.config(text="显示释义")
            self.meaning_shown = False
        else:
            self.meaning_str.set(meaning)
            self.example_str.set(example if example else "(无例句)")
            self.detail_frame.pack(fill=tk.BOTH, expand=True, before=self.reveal_btn)
            self.reveal_btn.config(text="隐藏释义")
            self.meaning_shown = True

    def _mark_learned(self):
        if not self.word_data:
            return
        word_id = self.word_data[0]
        word = self.word_data[1]
        self.db.mark_learned(word_id)
        self.close()
        if messagebox.askyesno("继续背单词？",
                               f"「{word}」已标记为已背会！\n要继续背下一个单词吗？",
                               icon='question'):
            PushWindow(self.db, self.on_browse).show()

    def _toggle_favorite(self):
        if not self.word_data:
            return
        word_id = self.word_data[0]
        word = self.word_data[1]
        if self.db.is_favorite(word_id):
            self.db.remove_favorite(word_id)
            messagebox.showinfo("收藏", f"已取消收藏「{word}」")
        else:
            self.db.add_favorite(word_id)
            messagebox.showinfo("收藏", f"已收藏「{word}」✅")

    def _open_browse(self):
        self.close()
        if self.on_browse:
            self.on_browse()

    def _start_auto_close(self):
        def countdown():
            if not self.window or not self.window.winfo_exists():
                return
            self.countdown -= 1
            if self.countdown <= 0:
                self.close()
            else:
                try:
                    self.countdown_label.config(text=f"⏱ {self.countdown}s后自动关闭")
                    self.auto_close_id = self.window.after(1000, countdown)
                except tk.TclError:
                    pass
        self.auto_close_id = self.window.after(1000, countdown)

    def _on_key(self, event):
        if event.keysym == 'space':
            if self.word_data:
                speak_word(self.word_data[1])
        elif event.keysym == 'Return':
            self._toggle_meaning()
        elif event.keysym == 'Escape':
            self.close()

    def close(self):
        if self.auto_close_id:
            try:
                self.window.after_cancel(self.auto_close_id)
            except (tk.TclError, AttributeError):
                pass
        try:
            self.window.destroy()
        except (tk.TclError, AttributeError):
            pass


# ─── 速览窗口 ───
class BrowseWindow:
    def __init__(self, db, parent=None):
        self.db = db
        self.parent = parent
        self.window = None
        self.current_word = None

    def show(self):
        self.window = tk.Toplevel(self.parent)
        self.window.title("单词速览模式")
        self.window.geometry("560x480+%d+%d" % (
            (self.window.winfo_screenwidth() - 560) // 2,
            (self.window.winfo_screenheight() - 480) // 2
        ))
        self.window.minsize(500, 400)
        self.window.attributes('-topmost', False)
        self.window.protocol("WM_DELETE_WINDOW", self.close)

        self._build_ui()
        self._show_current()
        self.window.bind('<Left>', lambda e: self._prev())
        self.window.bind('<Right>', lambda e: self._next())
        self.window.bind('<space>', lambda e: self._speak_current())
        self.window.bind('<Escape>', lambda e: self.close())

    def _build_ui(self):
        main = ttk.Frame(self.window, padding="20")
        main.pack(fill=tk.BOTH, expand=True)

        # 顶部导航
        nav = ttk.Frame(main)
        nav.pack(fill=tk.X, pady=(0, 15))

        self.prev_btn = ttk.Button(nav, text="上一个", command=self._prev, width=10)
        self.prev_btn.pack(side=tk.LEFT)

        ttk.Button(nav, text="[朗读]", command=self._speak_current, width=8).pack(side=tk.LEFT, padx=10)

        self.next_btn = ttk.Button(nav, text="下一个", command=self._next, width=10)
        self.next_btn.pack(side=tk.LEFT)

        self.fav_btn = ttk.Button(nav, text="☆ 收藏", command=self._toggle_favorite, width=8)
        self.fav_btn.pack(side=tk.RIGHT)

        # 进度
        self.progress_label = ttk.Label(main, text="", font=("微软雅黑", 9), foreground="gray")
        self.progress_label.pack(fill=tk.X)

        # 单词（大号）
        self.word_label = ttk.Label(main, text="", font=("微软雅黑", 30, "bold"),
                                     foreground="#2B5797")
        self.word_label.pack(pady=(15, 5))

        # 音标
        self.phonetic_label = ttk.Label(main, text="", font=("微软雅黑", 12), foreground="gray")
        self.phonetic_label.pack()

        # 分隔线
        ttk.Separator(main, orient='horizontal').pack(fill=tk.X, pady=15)

        # 释义（始终可见）
        self.meaning_str = tk.StringVar()
        tk.Label(main, textvariable=self.meaning_str, font=("Arial", 13),
                 wraplength=500, justify=tk.LEFT, anchor=tk.W).pack(fill=tk.X, pady=(0, 8))

        # 例句
        self.example_str = tk.StringVar()
        tk.Label(main, textvariable=self.example_str, font=("Arial", 10, "italic"),
                 wraplength=500, justify=tk.LEFT, anchor=tk.W,
                 fg="#555555").pack(fill=tk.X)

        # 底部按钮
        bottom = ttk.Frame(main)
        bottom.pack(fill=tk.X, pady=(15, 0))

        ttk.Button(bottom, text="标记已背",
                   command=self._mark_current_learned,
                   style="Success.TButton").pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(bottom, text="打开收藏夹",
                   command=self._open_favorites).pack(side=tk.RIGHT)

    def _fetch_random(self):
        """从数据库获取一个随机单词"""
        w = self.db.get_random_word()
        if not w:
            w = self.db.get_unlearned_words(1)
            w = w[0] if w else None
        return w

    def _show_current(self):
        if not self.current_word:
            self.current_word = self._fetch_random()
            if not self.current_word:
                return
        w = self.current_word
        word_id, word, phonetic, meaning, example = w[0], w[1], w[2], w[3], w[4]

        self.word_label.config(text=word)
        self.phonetic_label.config(text=phonetic)
        self.meaning_str.set(meaning)
        self.example_str.set(example)
        self.progress_label.config(text="随机浏览中...")

        if self.db.is_favorite(word_id):
            self.fav_btn.config(text="★ 已收藏")
        else:
            self.fav_btn.config(text="☆ 收藏")

    def _speak_current(self):
        if self.current_word:
            speak_word(self.current_word[1])

    def _prev(self):
        self.current_word = self._fetch_random()
        self._show_current()

    def _next(self):
        self.current_word = self._fetch_random()
        self._show_current()

    def _toggle_favorite(self):
        if not self.current_word:
            return
        word_id, word = self.current_word[0], self.current_word[1]
        if self.db.is_favorite(word_id):
            self.db.remove_favorite(word_id)
            self.fav_btn.config(text="☆ 收藏")
        else:
            self.db.add_favorite(word_id)
            self.fav_btn.config(text="★ 已收藏")

    def _mark_current_learned(self):
        if not self.current_word:
            return
        self.db.mark_learned(self.current_word[0])
        self.current_word = self._fetch_random()
        self._show_current()

    def _open_favorites(self):
        FavoritesWindow(self.db, self.window).show()

    def close(self):
        try:
            self.window.destroy()
        except (tk.TclError, AttributeError):
            pass


# ─── 收藏夹窗口 ───
class FavoritesWindow:
    def __init__(self, db, parent=None):
        self.db = db
        self.parent = parent
        self.window = None

    def show(self):
        favorites = self.db.get_favorites()
        if not favorites:
            messagebox.showinfo("收藏夹", "暂无收藏的单词", parent=self.parent)
            return

        self.window = tk.Toplevel(self.parent)
        self.window.title("收藏单词")
        self.window.geometry("700x500+%d+%d" % (
            (self.window.winfo_screenwidth() - 700) // 2,
            (self.window.winfo_screenheight() - 500) // 2
        ))

        main = ttk.Frame(self.window, padding="15")
        main.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main, text=f"共 {len(favorites)} 个收藏单词",
                  font=("微软雅黑", 12, "bold")).pack(anchor=tk.W, pady=(0, 10))

        # 表格
        cols = ("单词", "音标", "释义", "例句", "收藏日期")
        tree = ttk.Treeview(main, columns=cols, show='headings', height=15)
        for col in cols:
            tree.heading(col, text=col)
            tree.column(col, width=120 if col != "释义" else 200)

        scrollbar = ttk.Scrollbar(main, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscrollcommand=scrollbar.set)

        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        for row in favorites:
            tree.insert("", tk.END, values=(row[1], row[2], row[3], row[4][:50] + "..." if len(row[4]) > 50 else row[4], row[5]))

        # 底部按钮
        btn_frame = ttk.Frame(main)
        btn_frame.pack(fill=tk.X, pady=(15, 0))

        ttk.Button(btn_frame, text="📤 导出到 Excel",
                   command=self._export).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(btn_frame, text="📂 打开导出文件夹",
                   command=self._open_export_dir).pack(side=tk.LEFT)

        def remove_selected():
            selected = tree.selection()
            if not selected:
                return
            item = tree.item(selected[0])
            word = item['values'][0]
            # 查找 word_id
            for row in favorites:
                if row[1] == word:
                    self.db.remove_favorite(row[0])
                    break
            self.window.destroy()
            self.show()

        ttk.Button(btn_frame, text="🗑 移出收藏",
                   command=remove_selected).pack(side=tk.RIGHT)

    def _export(self):
        path = self.db.export_favorites_to_excel()
        if path:
            if messagebox.askyesno("导出成功", f"已导出到：\n{path}\n\n要现在打开吗？", parent=self.window):
                os.startfile(path)
        else:
            messagebox.showinfo("导出", "没有可导出的收藏", parent=self.window)

    def _open_export_dir(self):
        export_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "导出")
        os.makedirs(export_dir, exist_ok=True)
        os.startfile(export_dir)


# ─── 主应用 ───
class WordMasterApp:
    def __init__(self):
        self.db = Database()
        self.root = tk.Tk()
        self.root.withdraw()
        self.root.title("WordMaster - 背单词助手")
        self.push_interval = int(self.db.get_setting("push_interval", "60"))
        self.push_timer = None
        self.running = True
        self.tray_icon = None

        self._setup_styles()
        self.root.protocol("WM_DELETE_WINDOW", self._hide_window)
        self.root.after(3000, self._first_push)
        self.root.after(500, self._setup_tray)

    def _setup_styles(self):
        style = ttk.Style()
        try:
            style.theme_use('vista')
        except tk.TclError:
            pass
        style.configure("Accent.TButton", font=("微软雅黑", 10))
        style.configure("Success.TButton", font=("微软雅黑", 10), foreground="#2E7D32")
        style.configure("TButton", font=("微软雅黑", 10))
        style.configure("TLabel", font=("微软雅黑", 10))
        style.configure("Header.TLabel", font=("微软雅黑", 16, "bold"))
        style.configure("Treeview", font=("微软雅黑", 10), rowheight=28)
        style.configure("Treeview.Heading", font=("微软雅黑", 10, "bold"))

    def _setup_tray(self):
        if not HAS_TRAY:
            return
        try:
            img = Image.new('RGBA', (64, 64), (0, 0, 0, 0))
            draw = ImageDraw.Draw(img)
            draw.rounded_rectangle([4, 4, 60, 60], radius=10, fill='#2B5797')
            try:
                from PIL import ImageFont
                font = ImageFont.truetype("arial.ttf", 32)
                draw.text((14, 10), "W", fill='white', font=font)
            except:
                draw.text((20, 12), "W", fill='white')
            menu = (
                pystray.MenuItem("显示窗口", lambda: self.root.after(0, self.show_main_window)),
                pystray.MenuItem("速览模式", lambda: self.root.after(0, self._open_browse)),
                pystray.MenuItem("收藏夹", lambda: self.root.after(0, lambda: FavoritesWindow(self.db, self.root).show())),
                pystray.Menu.SEPARATOR,
                pystray.MenuItem("退出", self._quit_app),
            )
            self.tray_icon = pystray.Icon("WordMaster", img, "WordMaster - 背单词助手", menu)
            threading.Thread(target=self.tray_icon.run, daemon=True).start()
        except Exception as e:
            print(f"Tray init failed: {e}")

    def _quit_app(self, icon=None, item=None):
        self.running = False
        if self.tray_icon:
            self.tray_icon.stop()
        self.root.after(0, self.root.quit)
        self.root.after(100, self.root.destroy)

    def _first_push(self):
        PushWindow(self.db, on_browse=self._open_browse).show()
        self._schedule_next_push()

    def _schedule_next_push(self):
        if self.push_timer:
            try:
                self.root.after_cancel(self.push_timer)
            except (tk.TclError, AttributeError):
                pass
        interval_ms = self.push_interval * 60 * 1000
        self.push_timer = self.root.after(interval_ms, self._do_push)

    def _do_push(self):
        if not self.running:
            return
        PushWindow(self.db, on_browse=self._open_browse).show()
        self._schedule_next_push()

    def _open_browse(self):
        if not self.running:
            return
        BrowseWindow(self.db, self.root).show()

    def show_main_window(self):
        """显示控制面板"""
        self.root.deiconify()
        self.root.geometry("500x420+%d+%d" % (
            (self.root.winfo_screenwidth() - 500) // 2,
            (self.root.winfo_screenheight() - 420) // 2
        ))
        self.root.resizable(False, False)

        # 清空并重建 UI
        for w in self.root.winfo_children():
            w.destroy()

        main = ttk.Frame(self.root, padding="20")
        main.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main, text="📖 WordMaster", style="Header.TLabel").pack(pady=(0, 20))

        # 统计信息
        stats_frame = ttk.LabelFrame(main, text="学习统计", padding="10")
        stats_frame.pack(fill=tk.X, pady=(0, 15))

        total, learned, fav_count, new_today = self.db.get_stats()
        inner = ttk.Frame(stats_frame)
        inner.pack(fill=tk.X)
        ttk.Label(inner, text=f"📚 总词库：{total} 词").grid(row=0, column=0, padx=10, pady=3, sticky=tk.W)
        ttk.Label(inner, text=f"✅ 已背：{learned} 词").grid(row=0, column=1, padx=10, pady=3, sticky=tk.W)
        ttk.Label(inner, text=f"⭐ 收藏：{fav_count} 词").grid(row=1, column=0, padx=10, pady=3, sticky=tk.W)
        ttk.Label(inner, text=f"📅 今日新学：{new_today} 词").grid(row=1, column=1, padx=10, pady=3, sticky=tk.W)

        # 操作按钮
        btn_frame = ttk.Frame(main)
        btn_frame.pack(fill=tk.X, pady=10)

        ttk.Button(btn_frame, text="速览模式",
                   command=self._open_browse).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(btn_frame, text="⭐ 收藏夹",
                   command=lambda: FavoritesWindow(self.db, self.root).show()).pack(side=tk.LEFT, padx=5)

        # 设置区域
        settings_frame = ttk.LabelFrame(main, text="设置", padding="10")
        settings_frame.pack(fill=tk.X, pady=(0, 10))

        s_inner = ttk.Frame(settings_frame)
        s_inner.pack(fill=tk.X)

        ttk.Label(s_inner, text="推送间隔（分钟）：").pack(side=tk.LEFT)
        self.interval_var = tk.StringVar(value=str(self.push_interval))
        interval_spin = ttk.Spinbox(s_inner, from_=5, to=480, width=6,
                                     textvariable=self.interval_var)
        interval_spin.pack(side=tk.LEFT, padx=5)

        ttk.Button(s_inner, text="应用",
                   command=self._update_interval).pack(side=tk.LEFT, padx=5)

        ttk.Button(s_inner, text="🔌 开机自启",
                   command=self._toggle_startup).pack(side=tk.RIGHT)

        # 底部
        bottom = ttk.Frame(main)
        bottom.pack(fill=tk.X)
        ttk.Label(bottom, text="程序在系统托盘中运行，右键图标可打开菜单",
                  font=("微软雅黑", 8), foreground="gray").pack(side=tk.LEFT)
        ttk.Button(bottom, text="隐藏到托盘",
                   command=self._hide_window).pack(side=tk.RIGHT)

    def _update_interval(self):
        try:
            val = int(self.interval_var.get())
            if val < 5:
                val = 5
            self.push_interval = val
            self.db.set_setting("push_interval", str(val))
            self._schedule_next_push()
            messagebox.showinfo("设置", f"推送间隔已更新为 {val} 分钟", parent=self.root)
        except ValueError:
            messagebox.showerror("错误", "请输入有效数字", parent=self.root)

    def _toggle_startup(self):
        """添加/移除开机自启（通过 PowerShell 创建快捷方式）"""
        startup_dir = os.path.join(os.environ.get('APPDATA', ''),
                                    r'Microsoft\Windows\Start Menu\Programs\Startup')
        shortcut_name = "WordMaster.lnk"
        shortcut_path = os.path.join(startup_dir, shortcut_name)

        if os.path.exists(shortcut_path):
            os.remove(shortcut_path)
            messagebox.showinfo("开机自启", "已关闭开机自启", parent=self.root)
        else:
            script_path = r"F:\ClaudeWorkspace\WordMaster\WordMaster.pyw"
            ps_cmd = (
                '$ws = New-Object -ComObject WScript.Shell; '
                '$sc = $ws.CreateShortcut(' + repr(shortcut_path) + '); '
                '$sc.TargetPath = "py"; '
                '$sc.Arguments = ' + repr(f'"{script_path}"') + '; '
                '$sc.WorkingDirectory = "F:\\ClaudeWorkspace\\WordMaster"; '
                '$sc.WindowStyle = 7; '
                '$sc.Save()'
            )
            try:
                subprocess.run(
                    ['powershell', '-NoProfile', '-Command', ps_cmd],
                    capture_output=True, timeout=10,
                    creationflags=subprocess.CREATE_NO_WINDOW
                )
                if os.path.exists(shortcut_path):
                    messagebox.showinfo("开机自启", "已添加到开机启动！\n下次开机自动运行。", parent=self.root)
                else:
                    messagebox.showerror("开机自启", "创建失败，请以管理员身份运行。", parent=self.root)
            except Exception as e:
                messagebox.showerror("开机自启", f"创建失败：{e}", parent=self.root)

    def _hide_window(self):
        self.root.withdraw()

    def _on_close(self):
        """点击关闭按钮时隐藏到后台"""
        self._hide_window()

    def run(self):
        """运行应用"""
        # 启动后立即显示控制面板
        self.show_main_window()
        self.root.mainloop()


# ─── 入口 ───
if __name__ == "__main__":
    # 单实例检查：防止重复启动
    try:
        lock_sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        lock_sock.bind(('127.0.0.1', 25931))
        lock_sock.listen(1)
    except (OSError, socket.error):
        messagebox.showerror("已在运行", "WordMaster 已经在运行中！\n请检查系统托盘或任务栏。")
        sys.exit(0)

    # 解析命令行参数
    if len(sys.argv) > 1 and sys.argv[1] == "--browse":
        # 直接打开速览模式
        db = Database()
        root = tk.Tk()
        root.withdraw()
        BrowseWindow(db, root).show()
        root.mainloop()
    elif len(sys.argv) > 1 and sys.argv[1] == "--push":
        # 只推送一个单词然后退出
        db = Database()
        root = tk.Tk()
        root.withdraw()
        # 创建并显示推送窗口
        pw = PushWindow(db)
        pw.window = tk.Toplevel(root)
        pw.show()
        root.mainloop()
    else:
        try:
            app = WordMasterApp()
            app.run()
        except Exception as e:
            messagebox.showerror("启动失败", f"WordMaster 启动时遇到错误：\n{e}\n\n请尝试删除 words.db 后重新启动。")
            raise
