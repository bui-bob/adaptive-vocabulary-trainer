import json
import os
import random
import re
import sys
from datetime import datetime, timedelta
import tkinter as tk
from tkinter import messagebox

try:
    import customtkinter as ctk
except ImportError:
    ctk = None


APP_TITLE = "Quiz Từ Vựng Tiếng Anh"
EXCEL_FILE_NAME = "tu_vung_theo_bai_da_dien.xlsx"
SETTINGS_FILE = "settings.json"
PROGRESS_FILE = "progress.json"
REVIEW_AFTER_HOURS = 5

DEFAULT_SETTINGS = {
    "theme": "dark",
    "new_words_per_day": 20,
    "questions_per_session": 20,
    "enable_typing": True,
    "enable_quiz": True,
    "review_show_all_learned": False,
}

THEMES = {
    "dark": {
        "mode": "Dark",
        "background": "#1E1E1E",
        "card": "#252526",
        "card_alt": "#2D2D2D",
        "text": "#F5F7FA",
        "muted": "#A0A0A0",
        "border": "#3F3F46",
        "button": "#2563EB",
        "button_hover": "#1D4ED8",
        "input": "#2D2D2D",
        "answer": "#2D2D2D",
        "answer_hover": "#383838",
    },
    "light": {
        "mode": "Light",
        "background": "#F5F7FA",
        "card": "#FFFFFF",
        "card_alt": "#F9FAFB",
        "text": "#111827",
        "muted": "#4B5563",
        "border": "#D1D5DB",
        "button": "#2563EB",
        "button_hover": "#1D4ED8",
        "input": "#FFFFFF",
        "answer": "#FFFFFF",
        "answer_hover": "#F3F4F6",
    },
}

CORRECT_STYLE = {
    "fg_color": "#14532D",
    "border_color": "#22C55E",
    "text_color": "#4ADE80",
}

WRONG_STYLE = {
    "fg_color": "#7F1D1D",
    "border_color": "#EF4444",
    "text_color": "#F87171",
}


def resource_path(relative_path):
    if hasattr(sys, "_MEIPASS"):
        return os.path.join(sys._MEIPASS, relative_path)
    return os.path.join(os.path.abspath("."), relative_path)


def local_path(file_name):
    return os.path.join(os.path.abspath("."), file_name)


def read_json(file_name, default):
    path = local_path(file_name)
    if not os.path.exists(path):
        write_json(file_name, default)
        return default.copy() if isinstance(default, dict) else default

    try:
        with open(path, "r", encoding="utf-8") as file:
            data = json.load(file)
    except (OSError, json.JSONDecodeError):
        data = default.copy() if isinstance(default, dict) else default
        write_json(file_name, data)

    if isinstance(default, dict):
        merged = default.copy()
        merged.update(data)
        return merged
    return data


def write_json(file_name, data):
    with open(local_path(file_name), "w", encoding="utf-8") as file:
        json.dump(data, file, ensure_ascii=False, indent=2)


def normalize_answer(value):
    return re.sub(r"\s+", " ", str(value or "").strip().lower())


def parse_pos_and_meaning(value):
    text = str(value or "").strip()
    if not text:
        return "", ""

    parts = re.split(r"\s+[-–—]\s+", text, maxsplit=1)
    if len(parts) == 2:
        return parts[0].strip(), parts[1].strip()
    return "", text


def vocab_id(item):
    return f"{item['lesson']}::{item['word']}".lower()


def calculate_priority(record):
    wrong_count = int(record.get("wrong_count", 0))
    memory_level = record.get("memory_level", "unknown")
    is_mastered = bool(record.get("is_mastered", False))

    hard_bonus = 0
    if memory_level == "hard":
        hard_bonus = 5
    elif memory_level == "medium":
        hard_bonus = 2

    mastered_bonus = 12 if is_mastered else 0
    return max(0.1, 1 + wrong_count * 3 + hard_bonus - mastered_bonus)


def load_data_from_excel(file_name=EXCEL_FILE_NAME):
    excel_path = resource_path(file_name)
    if not os.path.exists(excel_path):
        return None, (
            f"Không tìm thấy file dữ liệu '{file_name}'.\n"
            "Vui lòng đặt file Excel cùng thư mục với chương trình."
        )

    try:
        from openpyxl import load_workbook
    except ImportError:
        return None, "Thiếu thư viện openpyxl. Hãy cài bằng: pip install openpyxl"

    try:
        workbook = load_workbook(excel_path, read_only=True, data_only=True)
        worksheet = workbook.active
        rows = list(worksheet.iter_rows(values_only=True))
    except Exception as exc:
        return None, f"Lỗi khi đọc file Excel: {exc}"

    if not rows:
        return None, "File Excel đang trống."

    headers = [str(cell or "").strip().lower() for cell in rows[0]]
    lesson_columns = []
    for col_index, header in enumerate(headers):
        match = re.fullmatch(r"bài\s*(\d+)", header)
        if match:
            lesson_columns.append((col_index, f"Bài {match.group(1)}"))

    if not lesson_columns:
        return None, "Không tìm thấy cột bài học. Header cần có dạng: bài 1, bài 2, ..."

    data_pool = []
    for row in rows[1:]:
        for word_col, lesson_name in lesson_columns:
            info_col = word_col + 1
            if word_col >= len(row):
                continue

            word = str(row[word_col] or "").strip()
            raw_info = str(row[info_col] or "").strip() if info_col < len(row) else ""
            pos, meaning = parse_pos_and_meaning(raw_info)

            if not word or not meaning:
                continue

            data_pool.append(
                {
                    "lesson": lesson_name,
                    "word": word,
                    "pos": pos,
                    "meaning": meaning,
                    "type": pos,
                    "info": f"{pos} — {meaning}" if pos else meaning,
                }
            )

    if not data_pool:
        return None, "Không đọc được từ vựng nào từ file Excel."
    return data_pool, None


class ProgressStore:
    def __init__(self, data):
        self.data = data
        self.records = read_json(PROGRESS_FILE, {})
        self.ensure_records()

    def ensure_records(self):
        changed = False
        for item in self.data:
            key = vocab_id(item)
            if key not in self.records:
                self.records[key] = self.default_record(item)
                changed = True
            else:
                record = self.records[key]
                for field, value in self.default_record(item).items():
                    if field not in record:
                        record[field] = value
                        changed = True
                record["word"] = item["word"]
                record["meaning"] = item["meaning"]
                record["lesson"] = item["lesson"]
                record["type"] = item["type"]
                record["priority_score"] = calculate_priority(record)
        if changed:
            self.save()

    @staticmethod
    def default_record(item):
        return {
            "word": item["word"],
            "meaning": item["meaning"],
            "lesson": item["lesson"],
            "type": item["type"],
            "seen_count": 0,
            "correct_count": 0,
            "wrong_count": 0,
            "last_seen": "",
            "memory_level": "unknown",
            "is_mastered": False,
            "priority_score": 1,
        }

    def get(self, item):
        return self.records[vocab_id(item)]

    def save(self):
        write_json(PROGRESS_FILE, self.records)

    def update_answer(self, item, is_correct):
        record = self.get(item)
        record["seen_count"] = int(record.get("seen_count", 0)) + 1
        record["last_seen"] = datetime.now().isoformat(timespec="seconds")
        if is_correct:
            record["correct_count"] = int(record.get("correct_count", 0)) + 1
        else:
            record["wrong_count"] = int(record.get("wrong_count", 0)) + 1
            record["is_mastered"] = False
            if record.get("memory_level") == "easy":
                record["memory_level"] = "medium"
        record["priority_score"] = calculate_priority(record)
        self.save()

    def update_seen(self, item):
        record = self.get(item)
        record["seen_count"] = int(record.get("seen_count", 0)) + 1
        record["last_seen"] = datetime.now().isoformat(timespec="seconds")
        record["priority_score"] = calculate_priority(record)
        self.save()

    def update_memory(self, item, level):
        record = self.get(item)
        record["memory_level"] = level
        record["last_seen"] = datetime.now().isoformat(timespec="seconds")
        if level == "easy":
            record["is_mastered"] = True
        elif level in {"medium", "hard", "unknown"}:
            record["is_mastered"] = False
        record["priority_score"] = calculate_priority(record)
        self.save()

    @staticmethod
    def last_seen_at(record):
        value = record.get("last_seen", "")
        if not value:
            return None
        try:
            return datetime.fromisoformat(value)
        except ValueError:
            return None

    def needs_review(self, record):
        if record.get("is_mastered"):
            return False

        if int(record.get("wrong_count", 0)) > 0:
            return True

        if record.get("memory_level") in {"medium", "hard"}:
            return True

        if int(record.get("seen_count", 0)) <= 0:
            return False

        last_seen = self.last_seen_at(record)
        if last_seen is None:
            return True

        return datetime.now() - last_seen >= timedelta(hours=REVIEW_AFTER_HOURS)

    def stats_for_items(self, items):
        records = [self.get(item) for item in items]
        return {
            "total": len(items),
            "seen": sum(1 for record in records if int(record.get("seen_count", 0)) > 0),
            "mastered": sum(1 for record in records if record.get("is_mastered")),
            "review": sum(1 for record in records if self.needs_review(record)),
        }

    def review_items(self, items):
        return [item for item in items if self.needs_review(self.get(item))]

    def stats(self):
        records = list(self.records.values())
        total = len(records)
        seen = sum(1 for item in records if int(item.get("seen_count", 0)) > 0)
        mastered = sum(1 for item in records if item.get("is_mastered"))
        wrong = sum(int(item.get("wrong_count", 0)) for item in records)
        correct = sum(int(item.get("correct_count", 0)) for item in records)
        hard = sum(1 for item in records if item.get("memory_level") == "hard")
        return {
            "total": total,
            "seen": seen,
            "mastered": mastered,
            "wrong": wrong,
            "correct": correct,
            "hard": hard,
        }


class QuizApp(ctk.CTk):
    def __init__(self, data):
        super().__init__()
        self.data = data
        self.settings = read_json(SETTINGS_FILE, DEFAULT_SETTINGS)
        self.progress = ProgressStore(data)
        self.theme_name = self.settings.get("theme", "dark")
        self.theme = THEMES[self.theme_name]

        ctk.set_appearance_mode(self.theme["mode"])
        ctk.set_default_color_theme("blue")

        self.title(APP_TITLE)
        self.geometry("900x680")
        self.minsize(760, 600)
        self.configure(fg_color=self.theme["background"])
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self.lessons = sorted({item["lesson"] for item in self.data}, key=self.lesson_sort_key)
        self.lesson_var = ctk.StringVar(value="Tất cả bài")
        self.session_items = []
        self.session_questions = []
        self.current_index = 0
        self.score = 0
        self.current_question = None
        self.activity_page = None
        self.answer_buttons = []
        self.typing_entry = None
        self.active_mode = "study"

        # Infinite review loop state
        self.review_loop_items = []
        self.review_known_keys = set()
        self.review_mode_infinite = False

        self.root_frame = ctk.CTkFrame(self, fg_color="transparent")
        self.root_frame.grid(row=0, column=0, padx=22, pady=20, sticky="nsew")
        self.root_frame.grid_columnconfigure(0, weight=1)
        self.root_frame.grid_rowconfigure(0, weight=1)

        self.show_home()

    @staticmethod
    def lesson_sort_key(lesson):
        match = re.search(r"\d+", lesson)
        return int(match.group()) if match else lesson

    def font(self, size=14, weight="normal"):
        family = "Segoe UI Semibold" if weight == "bold" else "Segoe UI"
        return ctk.CTkFont(family=family, size=size, weight=weight)

    def clear(self):
        for widget in self.root_frame.winfo_children():
            widget.destroy()

    def card(self, parent=None, **kwargs):
        return ctk.CTkFrame(
            parent or self.root_frame,
            fg_color=self.theme["card"],
            border_width=1,
            border_color=self.theme["border"],
            corner_radius=10,
            **kwargs,
        )

    def label(self, parent, text, size=14, weight="normal", color=None, **kwargs):
        return ctk.CTkLabel(
            parent,
            text=text,
            text_color=color or self.theme["text"],
            font=self.font(size, weight),
            **kwargs,
        )

    def button(self, parent, text, command, fg_color=None, hover_color=None, **kwargs):
        return ctk.CTkButton(
            parent,
            text=text,
            command=command,
            fg_color=fg_color or self.theme["button"],
            hover_color=hover_color or self.theme["button_hover"],
            text_color="#FFFFFF",
            font=self.font(15, "bold"),
            corner_radius=8,
            **kwargs,
        )

    def ghost_button(self, parent, text, command, **kwargs):
        return ctk.CTkButton(
            parent,
            text=text,
            command=command,
            fg_color=self.theme["card_alt"],
            hover_color=self.theme["answer_hover"],
            text_color=self.theme["text"],
            border_width=1,
            border_color=self.theme["border"],
            font=self.font(14, "bold"),
            corner_radius=8,
            **kwargs,
        )

    def save_settings(self):
        self.settings["theme"] = self.theme_name
        write_json(SETTINGS_FILE, self.settings)

    def switch_theme(self):
        self.theme_name = "light" if self.theme_name == "dark" else "dark"
        self.theme = THEMES[self.theme_name]
        ctk.set_appearance_mode(self.theme["mode"])
        self.configure(fg_color=self.theme["background"])
        self.save_settings()
        self.show_home()

    def selected_pool(self):
        lesson = self.lesson_var.get()
        if lesson == "Tất cả bài":
            return list(self.data)
        return [item for item in self.data if item["lesson"] == lesson]

    def show_home(self):
        self.clear()
        page = ctk.CTkFrame(self.root_frame, fg_color="transparent")
        page.grid(row=0, column=0, sticky="nsew")
        page.grid_columnconfigure(0, weight=1)

        top = ctk.CTkFrame(page, fg_color="transparent")
        top.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        top.grid_columnconfigure(0, weight=1)

        self.label(top, APP_TITLE, size=34, weight="bold").grid(row=0, column=0, sticky="w")
        theme_text = "☀ Sáng" if self.theme_name == "dark" else "🌙 Tối"
        self.ghost_button(top, theme_text, self.switch_theme, width=110, height=38).grid(
            row=0, column=1, sticky="e"
        )
        self.label(
            page,
            f"Đã tải {len(self.data)} từ vựng từ file Excel",
            size=15,
            weight="bold",
            color=self.theme["muted"],
        ).grid(row=1, column=0, sticky="w", pady=(0, 14))

        controls = self.card(page)
        controls.grid(row=2, column=0, sticky="ew", pady=(0, 14))
        controls.grid_columnconfigure(1, weight=1)

        self.label(controls, "Bài học", size=14, weight="bold").grid(
            row=0, column=0, padx=16, pady=14, sticky="w"
        )
        lesson_options = ["Tất cả bài"] + self.lessons
        ctk.CTkOptionMenu(
            controls,
            values=lesson_options,
            variable=self.lesson_var,
            command=lambda _choice: self.show_home(),
            fg_color=self.theme["input"],
            button_color=self.theme["button"],
            button_hover_color=self.theme["button_hover"],
            text_color=self.theme["text"],
            font=self.font(14, "bold"),
            dropdown_font=self.font(14),
            width=260,
        ).grid(row=0, column=1, padx=16, pady=14, sticky="ew")

        menu = ctk.CTkFrame(page, fg_color="transparent")
        menu.grid(row=3, column=0, sticky="ew")
        for col in range(3):
            menu.grid_columnconfigure(col, weight=1)

        items = [
            ("Bắt đầu", lambda: self.start_session("study")),
            ("Ôn tập", lambda: self.start_session("review")),
            ("Từ khó", lambda: self.start_session("hard")),
            ("Thống kê", self.show_stats),
            ("Cài đặt", self.show_settings),
        ]
        for index, (text, command) in enumerate(items):
            row = index // 3
            col = index % 3
            self.button(menu, text, command, height=54).grid(
                row=row, column=col, padx=5, pady=5, sticky="ew"
            )

        stats = self.progress.stats_for_items(self.selected_pool())
        summary = self.card(page)
        summary.grid(row=4, column=0, sticky="ew", pady=(12, 0))
        for col in range(4):
            summary.grid_columnconfigure(col, weight=1)

        summary_items = [
            ("Tổng số từ", stats["total"], self.theme["text"]),
            ("Đã học", stats["seen"], self.theme["text"]),
            ("Đã nhớ", stats["mastered"], self.theme["text"]),
            ("Cần ôn tập", stats["review"], "#EF4444" if stats["review"] else self.theme["text"]),
        ]
        for col, (name, value, value_color) in enumerate(summary_items):
            box = ctk.CTkFrame(summary, fg_color="transparent")
            box.grid(row=0, column=col, padx=12, pady=14, sticky="ew")
            self.label(box, str(value), size=24, weight="bold", color=value_color).pack(anchor="w")
            self.label(box, name, size=13, color=self.theme["muted"]).pack(anchor="w")

    def show_settings(self):
        self.clear()
        page = self.card()
        self.activity_page = page
        page.grid(row=0, column=0, sticky="nsew")
        page.grid_columnconfigure(1, weight=1)

        self.label(page, "Cài đặt", size=28, weight="bold").grid(
            row=0, column=0, columnspan=2, padx=20, pady=(20, 14), sticky="w"
        )

        self.new_words_entry = self.settings_entry(page, 1, "Số từ mới mỗi ngày", "new_words_per_day")
        self.questions_entry = self.settings_entry(page, 2, "Số câu hỏi mỗi lượt", "questions_per_session")

        self.typing_switch = self.settings_switch(page, 3, "Bật chế độ nhập từ", "enable_typing")
        self.quiz_switch = self.settings_switch(page, 4, "Bật chế độ trắc nghiệm", "enable_quiz")
        self.review_show_all_switch = self.settings_switch(
            page, 5,
            "Ôn tập: hiển thị tất cả từ đã học, kể cả từ đã bỏ qua/đã biết",
            "review_show_all_learned",
        )

        action_row = ctk.CTkFrame(page, fg_color="transparent")
        action_row.grid(row=6, column=0, columnspan=2, padx=20, pady=20, sticky="ew")
        action_row.grid_columnconfigure(0, weight=1)
        self.ghost_button(action_row, "Quay lại", self.show_home, height=42).grid(
            row=0, column=0, padx=(0, 8), sticky="ew"
        )
        self.button(action_row, "Lưu cài đặt", self.apply_settings, height=42).grid(
            row=0, column=1, sticky="ew"
        )

    def settings_entry(self, parent, row, label_text, key):
        self.label(parent, label_text, weight="bold").grid(
            row=row, column=0, padx=20, pady=10, sticky="w"
        )
        entry = ctk.CTkEntry(
            parent,
            fg_color=self.theme["input"],
            text_color=self.theme["text"],
            border_color=self.theme["border"],
            font=self.font(14, "bold"),
            width=120,
        )
        entry.insert(0, str(self.settings.get(key, DEFAULT_SETTINGS[key])))
        entry.grid(row=row, column=1, padx=20, pady=10, sticky="w")
        return entry

    def settings_switch(self, parent, row, label_text, key):
        self.label(parent, label_text, weight="bold").grid(
            row=row, column=0, padx=20, pady=10, sticky="w"
        )
        var = ctk.BooleanVar(value=bool(self.settings.get(key, DEFAULT_SETTINGS[key])))
        switch = ctk.CTkSwitch(
            parent,
            text="",
            variable=var,
            progress_color=self.theme["button"],
            button_color="#FFFFFF",
        )
        switch.grid(row=row, column=1, padx=20, pady=10, sticky="w")
        switch.value_var = var
        return switch

    def apply_settings(self):
        try:
            new_words = max(1, int(self.new_words_entry.get()))
            question_count = max(1, int(self.questions_entry.get()))
        except ValueError:
            messagebox.showwarning("Cài đặt", "Số từ và số câu phải là số nguyên.")
            return

        self.settings["new_words_per_day"] = new_words
        self.settings["questions_per_session"] = question_count
        self.settings["enable_typing"] = bool(self.typing_switch.value_var.get())
        self.settings["enable_quiz"] = bool(self.quiz_switch.value_var.get())
        self.settings["review_show_all_learned"] = bool(self.review_show_all_switch.value_var.get())
        if not self.settings["enable_typing"] and not self.settings["enable_quiz"]:
            self.settings["enable_quiz"] = True
        self.save_settings()
        self.show_home()

    def start_session(self, mode):
        self.active_mode = mode
        self.review_mode_infinite = False

        if mode == "review":
            self.start_infinite_review()
            return

        pool = self.selected_pool()
        if mode == "hard":
            pool = [item for item in pool if self.progress.get(item).get("memory_level") == "hard"]

        if not pool:
            messagebox.showinfo("Thông báo", "Không có từ phù hợp cho mục này.")
            return

        question_count = int(self.settings.get("questions_per_session", 20))
        self.session_items = self.pick_weighted_items(pool, question_count)
        self.session_questions = self.build_session_activities(self.session_items)
        self.scored_total = len(self.session_items)
        self.current_index = 0
        self.score = 0
        self.show_activity()

    # ── Infinite review loop ──────────────────────────────────────────

    def start_infinite_review(self):
        pool = self.selected_pool()
        show_all = self.settings.get("review_show_all_learned", False)

        self.review_known_keys = set()

        if show_all:
            # All words ever seen, including mastered
            review_source = [
                item for item in pool
                if int(self.progress.get(item).get("seen_count", 0)) > 0
            ]
        else:
            # Only non-mastered words that have been seen at least once
            review_source = [
                item for item in pool
                if int(self.progress.get(item).get("seen_count", 0)) > 0
                and not self.progress.get(item).get("is_mastered", False)
            ]

        self.review_loop_items = list(review_source)

        if not self.review_loop_items:
            if show_all:
                messagebox.showinfo("Thông báo", "Chưa có từ đã học để ôn lại.")
            else:
                messagebox.showinfo("Thông báo", "Hiện chưa có từ cần ôn tập.")
            return

        self.review_mode_infinite = True
        self.score = 0
        self.next_review_activity()

    def next_review_activity(self):
        show_all = self.settings.get("review_show_all_learned", False)

        if show_all:
            available = [
                item for item in self.review_loop_items
                if vocab_id(item) not in self.review_known_keys
            ]
        else:
            available = [
                item for item in self.review_loop_items
                if not self.progress.get(item).get("is_mastered", False)
                and vocab_id(item) not in self.review_known_keys
            ]

        if not available:
            self.show_review_complete()
            return

        item = self.pick_review_item(available)
        # Review = test only. No preview, no flashcard.
        self.session_questions = [self.build_review_activity(item)]
        self.current_index = 0
        self.show_activity()

    def pick_review_item(self, available):
        """Weighted random pick for review. Prioritises hard/wrong words."""
        weights = []
        now = datetime.now()
        for item in available:
            record = self.progress.get(item)
            memory = record.get("memory_level", "unknown")
            wrong = int(record.get("wrong_count", 0))

            # Base multiplier by memory level
            if memory == "hard":
                w = 5.0
            elif memory == "medium":
                w = 3.0
            elif memory == "unknown":
                w = 2.0
            else:  # easy / mastered
                w = 0.2

            # Bonus for wrong answers
            w += wrong * 2.0

            # Bonus for words not seen recently
            last = ProgressStore.last_seen_at(record)
            if last is not None:
                hours_ago = (now - last).total_seconds() / 3600
                w += min(hours_ago * 0.3, 5.0)

            weights.append(max(0.05, w))

        return random.choices(available, weights=weights, k=1)[0]

    def show_review_complete(self):
        self.review_mode_infinite = False
        self.clear()
        page = self.card()
        page.grid(row=0, column=0, sticky="nsew")
        page.grid_columnconfigure(0, weight=1)
        self.label(page, "Ôn tập xoay tua", size=30, weight="bold").grid(
            row=0, column=0, padx=24, pady=(28, 8), sticky="w"
        )
        self.label(
            page,
            "Bạn đã hoàn thành tất cả từ trong vòng ôn tập! 🎉",
            size=20,
            weight="bold",
            color=self.theme["button"],
        ).grid(row=1, column=0, padx=24, pady=(0, 20), sticky="w")
        self.ghost_button(page, "Về trang chính", self.show_home, height=44).grid(
            row=2, column=0, padx=24, pady=6, sticky="ew"
        )

    def pick_weighted_items(self, pool, limit):
        new_limit = int(self.settings.get("new_words_per_day", 20))
        unseen = [item for item in pool if int(self.progress.get(item).get("seen_count", 0)) == 0]
        seen = [item for item in pool if int(self.progress.get(item).get("seen_count", 0)) > 0]
        random.shuffle(unseen)
        candidates = seen + unseen[:new_limit]
        if not candidates:
            candidates = pool

        selected = []
        last_key = None
        for _ in range(min(limit, max(limit, len(candidates)))):
            available = [item for item in candidates if vocab_id(item) != last_key]
            if not available:
                available = candidates

            weights = []
            for item in available:
                record = self.progress.get(item)
                weight = calculate_priority(record)
                if record.get("is_mastered"):
                    weight *= 0.15
                weights.append(weight)

            item = random.choices(available, weights=weights, k=1)[0]
            selected.append(item)
            last_key = vocab_id(item)
            if len(selected) >= limit:
                break
        return selected

    def enabled_modes(self):
        modes = []
        if self.settings.get("enable_quiz", True):
            modes.extend(["quiz_en_vi", "quiz_vi_en"])
        if self.settings.get("enable_typing", True):
            modes.extend(["typing", "typing"])
        if not modes:
            modes.append("typing")
        return modes

    def build_session_activities(self, items):
        activities = []
        for item in items:
            activities.append(self.build_preview_activity(item))
            activities.append(self.build_activity(item))
        return activities

    def build_preview_activity(self, item):
        return {
            "mode": "preview",
            "item": item,
            "question": item["word"],
            "subtitle": f"{item['lesson']} — xem từ trước khi luyện",
            "correct": item["word"],
            "choices": [],
            "answered": False,
        }

    def build_review_activity(self, item):
        """Build a single activity for review. No preview, no flashcard."""
        enable_typing = self.settings.get("enable_typing", True)
        enable_quiz = self.settings.get("enable_quiz", True)

        if enable_typing and enable_quiz:
            modes = ["typing", "quiz_en_vi", "quiz_vi_en"]
            weights = [50, 25, 25]
        elif enable_typing:
            modes = ["typing"]
            weights = [100]
        elif enable_quiz:
            modes = ["quiz_en_vi", "quiz_vi_en"]
            weights = [50, 50]
        else:
            modes = ["typing"]
            weights = [100]

        mode = random.choices(modes, weights=weights, k=1)[0]
        return self._build_activity_for_mode(item, mode)

    def build_activity(self, item):
        modes = self.enabled_modes()
        if "typing" in modes and "quiz_en_vi" in modes:
            mode = random.choices(
                ["quiz_en_vi", "quiz_vi_en", "typing", "flashcard"],
                weights=[20, 20, 40, 20],
                k=1,
            )[0]
        else:
            mode = random.choice(modes)
        return self._build_activity_for_mode(item, mode)

    def _build_activity_for_mode(self, item, mode):
        """Create an activity dict for the given mode."""
        if mode == "quiz_en_vi":
            correct = item["info"]
            question = item["word"]
            subtitle = f"{item['lesson']} — chọn nghĩa đúng"
            choices = self.make_choices(item, "info")
        elif mode == "quiz_vi_en":
            correct = item["word"]
            question = item["meaning"]
            subtitle = f"{item['lesson']} — chọn từ tiếng Anh"
            choices = self.make_choices(item, "word")
        elif mode == "typing":
            correct = item["word"]
            question = item["meaning"]
            subtitle = f"{item['lesson']} — nhập từ tiếng Anh"
            choices = []
        else:
            correct = item["word"]
            question = item["word"]
            subtitle = f"{item['lesson']} — flashcard"
            choices = []

        return {
            "mode": mode,
            "item": item,
            "question": question,
            "subtitle": subtitle,
            "correct": correct,
            "choices": choices,
            "answered": False,
        }

    def make_choices(self, item, field):
        pool = self.selected_pool()
        correct = item[field]
        others = [row[field] for row in pool if row[field] and row[field] != correct]
        unique_others = list(dict.fromkeys(others))
        choices = random.sample(unique_others, min(3, len(unique_others))) + [correct]
        random.shuffle(choices)
        return choices

    def show_activity(self):
        self.clear()
        self.current_question = self.session_questions[self.current_index]
        question = self.current_question
        item = question["item"]

        page = self.card()
        self.activity_page = page
        page.grid(row=0, column=0, sticky="nsew")
        page.grid_columnconfigure(0, weight=1)

        header = ctk.CTkFrame(page, fg_color="transparent")
        header.grid(row=0, column=0, padx=18, pady=(16, 8), sticky="ew")
        header.grid_columnconfigure(1, weight=1)

        if self.review_mode_infinite:
            self.label(
                header,
                "Ôn tập xoay tua",
                size=15,
                weight="bold",
                color=self.theme["muted"],
            ).grid(row=0, column=0, sticky="w")
            self.label(
                header,
                f"Từ đang ôn: {len(self.review_loop_items)}",
                size=15,
                weight="bold",
                color=self.theme["muted"],
            ).grid(row=0, column=2, sticky="e")
        else:
            self.label(
                header,
                f"Câu {self.current_index + 1}/{len(self.session_questions)}",
                size=15,
                weight="bold",
                color=self.theme["muted"],
            ).grid(row=0, column=0, sticky="w")
            self.label(
                header,
                f"Đúng: {self.score}",
                size=15,
                weight="bold",
                color="#4ADE80",
            ).grid(row=0, column=2, sticky="e")

        if not self.review_mode_infinite:
            progress = ctk.CTkProgressBar(page, height=10, progress_color=self.theme["button"])
            progress.set(self.current_index / max(1, len(self.session_questions)))
            progress.grid(row=1, column=0, padx=18, pady=(0, 18), sticky="ew")

        top_action = ctk.CTkFrame(page, fg_color="transparent")
        top_action.grid(row=2, column=0, padx=24, pady=(0, 6), sticky="ew")
        top_action.grid_columnconfigure(0, weight=1)
        self.ghost_button(top_action, "Trang chính", self.show_home, width=130, height=36).grid(
            row=0, column=1, sticky="e"
        )

        self.label(page, question["subtitle"], size=15, weight="bold", color=self.theme["muted"]).grid(
            row=3, column=0, padx=24, sticky="w"
        )

        main_size = 40 if len(question["question"]) < 24 else 34
        self.label(
            page,
            question["question"],
            size=main_size,
            weight="bold",
            wraplength=780,
            justify="left",
        ).grid(row=4, column=0, padx=24, pady=(8, 6), sticky="w")

        self.label(
            page,
            item["pos"] or "không rõ loại từ",
            size=16,
            weight="bold",
            color=self.theme["muted"],
        ).grid(row=5, column=0, padx=24, pady=(0, 18), sticky="w")

        body = ctk.CTkFrame(page, fg_color="transparent")
        body.grid(row=6, column=0, padx=24, sticky="ew")
        body.grid_columnconfigure(0, weight=1)

        self.feedback_label = self.label(body, "", size=16, weight="bold")
        self.feedback_label.grid(row=99, column=0, pady=12, sticky="w")

        if question["mode"] == "preview":
            self.render_preview(body, item)
            return
        elif question["mode"] == "typing":
            self.render_typing(body)
        elif question["mode"] == "flashcard":
            self.render_flashcard(body, item)
        else:
            self.render_choices(body)

        footer = ctk.CTkFrame(page, fg_color="transparent")
        footer.grid(row=7, column=0, padx=24, pady=18, sticky="ew")
        footer.grid_columnconfigure(0, weight=1)
        self.ghost_button(footer, "Bỏ qua", self.skip_question, width=120, height=40).grid(
            row=0, column=0, sticky="w"
        )
        self.next_button = self.button(footer, "Tiếp tục", self.next_activity, width=130, height=40)
        self.next_button.grid(row=0, column=1, sticky="e")
        self.next_button.grid_remove()

    def render_preview(self, parent, item):
        preview = ctk.CTkFrame(
            parent,
            fg_color=self.theme["card_alt"],
            border_width=1,
            border_color=self.theme["border"],
            corner_radius=10,
        )
        preview.grid(row=0, column=0, sticky="ew")
        self.label(preview, item["word"], size=38, weight="bold").pack(
            anchor="w", padx=18, pady=(16, 4)
        )
        self.label(preview, item["pos"] or "không rõ loại từ", size=15, weight="bold", color=self.theme["muted"]).pack(
            anchor="w", padx=18, pady=(0, 4)
        )
        self.label(preview, item["meaning"], size=22, weight="bold", wraplength=720).pack(
            anchor="w", padx=18, pady=(0, 18)
        )

        actions = ctk.CTkFrame(parent, fg_color="transparent")
        actions.grid(row=1, column=0, pady=12, sticky="ew")
        for col in range(4):
            actions.grid_columnconfigure(col, weight=1)

        self.ghost_button(actions, "Khó", lambda: self.preview_rate_and_continue("hard"), height=42).grid(
            row=0, column=0, padx=4, sticky="ew"
        )
        self.ghost_button(actions, "Trung bình", lambda: self.preview_rate_and_continue("medium"), height=42).grid(
            row=0, column=1, padx=4, sticky="ew"
        )
        self.button(actions, "Tiếp tục", self.next_activity, height=42).grid(
            row=0, column=2, padx=4, sticky="ew"
        )
        known_label = "Đã biết / Loại khỏi ôn" if self.review_mode_infinite else "Đã biết"
        self.ghost_button(actions, known_label, self.mark_known_and_skip, height=42).grid(
            row=0, column=3, padx=4, sticky="ew"
        )

    def preview_rate_and_continue(self, level):
        item = self.current_question["item"]
        self.progress.update_seen(item)
        self.progress.update_memory(item, level)
        self.next_activity()

    def mark_known_and_skip(self):
        item = self.current_question["item"]
        self.progress.update_seen(item)
        self.progress.update_memory(item, "easy")

        if self.review_mode_infinite:
            key = vocab_id(item)
            self.review_known_keys.add(key)
            self.review_loop_items = [
                i for i in self.review_loop_items if vocab_id(i) != key
            ]
            self.next_review_activity()
            return

        self.scored_total = max(0, self.scored_total - 1)
        self.advance_past_current_word()

    def advance_past_current_word(self):
        current_key = vocab_id(self.current_question["item"])
        next_index = self.current_index + 1
        while next_index < len(self.session_questions):
            next_question = self.session_questions[next_index]
            if vocab_id(next_question["item"]) != current_key:
                break
            next_index += 1

        self.current_index = next_index
        if self.current_index >= len(self.session_questions):
            self.show_session_result()
        else:
            self.show_activity()

    def render_choices(self, parent):
        self.answer_buttons = []
        for index, choice in enumerate(self.current_question["choices"]):
            button = ctk.CTkButton(
                parent,
                text=choice,
                height=52,
                fg_color=self.theme["answer"],
                hover_color=self.theme["answer_hover"],
                text_color=self.theme["text"],
                border_width=1,
                border_color=self.theme["border"],
                font=self.font(15, "bold"),
                corner_radius=8,
                command=lambda selected=choice: self.check_choice(selected),
            )
            button.grid(row=index, column=0, pady=5, sticky="ew")
            self.answer_buttons.append(button)

    def render_typing(self, parent):
        self.typing_entry = ctk.CTkEntry(
            parent,
            height=48,
            fg_color=self.theme["input"],
            text_color=self.theme["text"],
            border_color=self.theme["border"],
            font=self.font(18, "bold"),
            placeholder_text="Nhập từ tiếng Anh",
        )
        self.typing_entry.grid(row=0, column=0, pady=(0, 10), sticky="ew")
        self.typing_entry.focus_set()
        self.typing_entry.bind("<Return>", lambda _event: self.check_typing())
        self.button(parent, "Kiểm tra", self.check_typing, height=46).grid(
            row=1, column=0, pady=4, sticky="ew"
        )

    def render_flashcard(self, parent, item):
        flashcard = ctk.CTkFrame(
            parent,
            fg_color=self.theme["card_alt"],
            border_width=1,
            border_color=self.theme["border"],
            corner_radius=10,
        )
        flashcard.grid(row=0, column=0, sticky="ew")
        self.label(flashcard, item["word"], size=36, weight="bold").pack(
            anchor="w", padx=18, pady=(16, 4)
        )
        self.label(flashcard, item["info"], size=21, weight="bold", color=self.theme["text"]).pack(
            anchor="w", padx=18, pady=(0, 16)
        )
        self.button(parent, "Đã xem", self.mark_flashcard_seen, height=46).grid(
            row=1, column=0, pady=12, sticky="ew"
        )

    def check_choice(self, selected):
        question = self.current_question
        if question["answered"]:
            return
        question["answered"] = True
        is_correct = selected == question["correct"]
        self.progress.update_answer(question["item"], is_correct)
        if is_correct:
            self.score += 1

        for button in self.answer_buttons:
            text = button.cget("text")
            button.configure(state="disabled")
            if text == question["correct"]:
                button.configure(**CORRECT_STYLE)
            elif text == selected and not is_correct:
                button.configure(**WRONG_STYLE)

        if is_correct:
            self.feedback_label.configure(text="✓ Chính xác", text_color="#4ADE80")
        else:
            self.feedback_label.configure(
                text=f"✗ Chưa chính xác. Đáp án đúng: {question['correct']}",
                text_color="#F87171",
            )
        self.show_memory_buttons()

    def check_typing(self):
        question = self.current_question
        if question["answered"]:
            return
        answer = self.typing_entry.get()
        is_correct = normalize_answer(answer) == normalize_answer(question["correct"])
        question["answered"] = True
        self.progress.update_answer(question["item"], is_correct)
        self.typing_entry.configure(state="disabled")
        if is_correct:
            self.score += 1
            self.feedback_label.configure(text="✓ Chính xác", text_color="#4ADE80")
        else:
            self.feedback_label.configure(
                text=f"✗ Chưa chính xác. Đáp án đúng: {question['correct']}",
                text_color="#F87171",
            )
        self.show_memory_buttons()

    def mark_flashcard_seen(self):
        question = self.current_question
        if question["answered"]:
            return
        question["answered"] = True
        self.progress.update_seen(question["item"])
        self.feedback_label.configure(text="Đã xem flashcard. Hãy tự đánh giá mức nhớ.", text_color=self.theme["muted"])
        self.show_memory_buttons()

    def show_memory_buttons(self):
        self.memory_frame = ctk.CTkFrame(self.activity_page, fg_color="transparent")
        self.memory_frame.grid(row=8, column=0, padx=24, pady=(0, 18), sticky="ew")
        for col in range(4):
            self.memory_frame.grid_columnconfigure(col, weight=1)

        mastered_label = (
            "Đã nhớ / Loại khỏi ôn" if self.review_mode_infinite else "Đã nhớ / Bỏ qua"
        )
        options = [
            ("Dễ", "easy"),
            ("Trung bình", "medium"),
            ("Khó", "hard"),
            (mastered_label, "mastered"),
        ]
        for col, (text, level) in enumerate(options):
            self.ghost_button(
                self.memory_frame,
                text,
                lambda selected=level: self.rate_memory(selected),
                height=40,
            ).grid(row=0, column=col, padx=4, sticky="ew")
        self.next_button.grid()

    def rate_memory(self, level):
        item = self.current_question["item"]

        if level == "mastered":
            # "Đã nhớ / Loại khỏi ôn" – always treat as easy + remove from loop
            self.progress.update_memory(item, "easy")
            if self.review_mode_infinite:
                key = vocab_id(item)
                self.review_known_keys.add(key)
                self.review_loop_items = [
                    i for i in self.review_loop_items if vocab_id(i) != key
                ]
                self.next_review_activity()
                return
        else:
            self.progress.update_memory(item, level)
            if self.review_mode_infinite and level == "easy":
                key = vocab_id(item)
                self.review_known_keys.add(key)
                self.review_loop_items = [
                    i for i in self.review_loop_items if vocab_id(i) != key
                ]
                self.next_review_activity()
                return

        self.next_activity()

    def skip_question(self):
        item = self.current_question["item"]
        self.progress.update_memory(item, "unknown")
        # "unknown" keeps the word in the loop – just advance
        self.next_activity()

    def next_activity(self):
        self.current_index += 1
        if self.current_index >= len(self.session_questions):
            if self.review_mode_infinite:
                self.next_review_activity()
            else:
                self.show_session_result()
        else:
            self.show_activity()

    def show_session_result(self):
        self.clear()
        page = self.card()
        page.grid(row=0, column=0, sticky="nsew")
        page.grid_columnconfigure(0, weight=1)
        self.label(page, "Kết quả luyện tập", size=30, weight="bold").grid(
            row=0, column=0, padx=24, pady=(28, 8), sticky="w"
        )
        self.label(
            page,
            f"Bạn trả lời đúng {self.score} / {self.scored_total} câu",
            size=20,
            weight="bold",
            color=self.theme["button"],
        ).grid(row=1, column=0, padx=24, pady=(0, 20), sticky="w")

        self.button(page, "Học tiếp", lambda: self.start_session(self.active_mode), height=44).grid(
            row=2, column=0, padx=24, pady=6, sticky="ew"
        )
        self.ghost_button(page, "Về trang chính", self.show_home, height=44).grid(
            row=3, column=0, padx=24, pady=6, sticky="ew"
        )

    def show_stats(self):
        self.clear()
        stats = self.progress.stats_for_items(self.selected_pool())
        page = self.card()
        page.grid(row=0, column=0, sticky="nsew")
        page.grid_columnconfigure(0, weight=1)

        self.label(page, "Thống kê", size=30, weight="bold").grid(
            row=0, column=0, padx=24, pady=(24, 12), sticky="w"
        )
        lines = [
            f"Tổng số từ: {stats['total']}",
            f"Đã học: {stats['seen']}",
            f"Đã nhớ: {stats['mastered']}",
            f"Cần ôn tập: {stats['review']}",
            f"Mốc tự quay lại ôn: {REVIEW_AFTER_HOURS} tiếng sau khi học nếu chưa chọn Đã nhớ / Bỏ qua",
        ]
        for row, line in enumerate(lines, 1):
            self.label(page, line, size=17, weight="bold").grid(
                row=row, column=0, padx=24, pady=5, sticky="w"
            )
        self.ghost_button(page, "Quay lại", self.show_home, height=42).grid(
            row=8, column=0, padx=24, pady=24, sticky="ew"
        )


def show_startup_error(title, message):
    root = tk.Tk()
    root.withdraw()
    messagebox.showerror(title, message)
    root.destroy()


if __name__ == "__main__":
    if ctk is None:
        show_startup_error(
            "Thiếu thư viện",
            "Thiếu thư viện customtkinter để chạy giao diện.\n"
            "Hãy cài bằng lệnh: pip install customtkinter openpyxl",
        )
    else:
        loaded_data, error_message = load_data_from_excel()
        if error_message:
            show_startup_error("Lỗi dữ liệu", error_message)
        else:
            app = QuizApp(loaded_data)
            app.mainloop()
