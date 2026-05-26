import ctypes
import json
import os
import re
import subprocess
import sys
import tkinter as tk
from tkinter import ttk, messagebox, filedialog


EXPLORER_CLASSES = {"CabinetWClass", "ExploreWClass"}

PERSISTED_KEYS = (
    "target_dir", "use_current_dir",
    "include_subdirs", "include_extension", "dry_run",
    "mode", "find_text", "replace_text", "use_regex", "case_sensitive",
    "prefix_text", "suffix_text",
    "number_start", "number_digits", "number_template", "case_choice",
)


def get_base_dir() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def _settings_path() -> str:
    appdata = os.environ.get("APPDATA")
    base = os.path.join(appdata, "filename_renamer") if appdata \
        else os.path.join(get_base_dir(), ".filename_renamer")
    try:
        os.makedirs(base, exist_ok=True)
    except OSError:
        pass
    return os.path.join(base, "settings.json")


def _win_class_name(hwnd: int) -> str:
    buf = ctypes.create_unicode_buffer(256)
    ctypes.windll.user32.GetClassNameW(hwnd, buf, 256)
    return buf.value


def _resolve_explorer_path(hwnd: int | None) -> str | None:
    if hwnd:
        ps = (
            "$ErrorActionPreference='SilentlyContinue';"
            "$shell = New-Object -ComObject Shell.Application;"
            "foreach ($w in $shell.Windows()) {"
            f"  try {{ if ([Int64]$w.HWND -eq {int(hwnd)}) {{ "
            "    $w.Document.Folder.Self.Path; exit 0 } } catch {}"
            "} exit 1"
        )
    else:
        ps = (
            "$ErrorActionPreference='SilentlyContinue';"
            "$shell = New-Object -ComObject Shell.Application;"
            "foreach ($w in $shell.Windows()) {"
            "  try { $p = $w.Document.Folder.Self.Path;"
            "        if ($p) { $p; exit 0 } } catch {}"
            "} exit 1"
        )
    try:
        result = subprocess.run(
            ["powershell", "-NoProfile", "-NonInteractive", "-Command", ps],
            capture_output=True, text=True, timeout=5,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except (OSError, subprocess.SubprocessError):
        return None
    if result.returncode != 0:
        return None
    path = result.stdout.strip()
    if path and os.path.isdir(path):
        return path
    return None


class RenamerApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Filename Renamer")
        self.root.geometry("900x650")

        self.target_dir = tk.StringVar(value="")
        self.use_current_dir = tk.BooleanVar(value=False)
        self._last_explorer_hwnd: int | None = None
        self.include_subdirs = tk.BooleanVar(value=False)
        self.include_extension = tk.BooleanVar(value=False)
        self.dry_run = tk.BooleanVar(value=True)

        self.mode = tk.StringVar(value="trim")
        self.find_text = tk.StringVar()
        self.replace_text = tk.StringVar()
        self.use_regex = tk.BooleanVar(value=False)
        self.case_sensitive = tk.BooleanVar(value=True)

        self.prefix_text = tk.StringVar()
        self.suffix_text = tk.StringVar()

        self.number_start = tk.IntVar(value=1)
        self.number_digits = tk.IntVar(value=3)
        self.number_template = tk.StringVar(value="{n}_{name}")

        self.case_choice = tk.StringVar(value="lower")

        self._build_ui()
        self._load_settings()
        self._sync_tab_to_mode()
        self._update_dir_controls(silent=True)
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.root.after(500, self._poll_foreground_explorer)

    def _vars_map(self) -> dict:
        return {
            "target_dir": self.target_dir,
            "use_current_dir": self.use_current_dir,
            "include_subdirs": self.include_subdirs,
            "include_extension": self.include_extension,
            "dry_run": self.dry_run,
            "mode": self.mode,
            "find_text": self.find_text,
            "replace_text": self.replace_text,
            "use_regex": self.use_regex,
            "case_sensitive": self.case_sensitive,
            "prefix_text": self.prefix_text,
            "suffix_text": self.suffix_text,
            "number_start": self.number_start,
            "number_digits": self.number_digits,
            "number_template": self.number_template,
            "case_choice": self.case_choice,
        }

    def _load_settings(self) -> None:
        try:
            with open(_settings_path(), "r", encoding="utf-8") as f:
                data = json.load(f)
        except (OSError, ValueError):
            return
        if not isinstance(data, dict):
            return
        for key, var in self._vars_map().items():
            if key not in data:
                continue
            try:
                var.set(data[key])
            except tk.TclError:
                pass

    def _save_settings(self) -> None:
        data = {key: var.get() for key, var in self._vars_map().items()
                if key in PERSISTED_KEYS}
        try:
            with open(_settings_path(), "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
        except OSError:
            pass

    def _sync_tab_to_mode(self) -> None:
        target = self.mode.get()
        for idx, mode in self.mode_tabs.items():
            if mode == target:
                try:
                    self._notebook.select(idx)
                except tk.TclError:
                    pass
                return

    def _on_close(self) -> None:
        self._save_settings()
        self.root.destroy()

    def _build_ui(self) -> None:
        top = ttk.Frame(self.root, padding=8)
        top.pack(fill=tk.X)

        ttk.Label(top, text="대상 폴더:").pack(side=tk.LEFT)
        self.dir_entry = ttk.Entry(top, textvariable=self.target_dir)
        self.dir_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=4)
        self.browse_btn = ttk.Button(top, text="찾아보기", command=self._browse)
        self.browse_btn.pack(side=tk.LEFT)
        ttk.Button(top, text="새로고침", command=self._refresh_preview).pack(
            side=tk.LEFT, padx=(4, 0)
        )

        opt = ttk.Frame(self.root, padding=(8, 0))
        opt.pack(fill=tk.X)
        ttk.Checkbutton(
            opt, text="현재 열린 탐색기 폴더 사용",
            variable=self.use_current_dir, command=self._update_dir_controls,
        ).pack(side=tk.LEFT)
        ttk.Checkbutton(
            opt, text="하위 폴더 포함", variable=self.include_subdirs,
            command=self._refresh_preview,
        ).pack(side=tk.LEFT, padx=8)
        ttk.Checkbutton(
            opt, text="확장자 포함해서 변경", variable=self.include_extension,
            command=self._refresh_preview,
        ).pack(side=tk.LEFT, padx=8)
        ttk.Checkbutton(
            opt, text="미리보기만 (실제 변경 안 함)", variable=self.dry_run,
        ).pack(side=tk.LEFT, padx=8)

        nb = ttk.Notebook(self.root)
        nb.pack(fill=tk.X, padx=8, pady=8)

        f_trim = ttk.Frame(nb, padding=8)
        nb.add(f_trim, text="공백 이후 삭제")
        ttk.Label(
            f_trim,
            text="첫 공백을 찾아 그 뒤(공백 포함)를 모두 잘라냅니다.\n"
                 "예: 'movie 2024 director.mp4' → 'movie.mp4'",
            justify=tk.LEFT,
        ).pack(anchor=tk.W)

        f_replace = ttk.Frame(nb, padding=8)
        nb.add(f_replace, text="찾아 바꾸기")
        ttk.Label(f_replace, text="찾을 문자열:").grid(row=0, column=0, sticky=tk.W)
        ttk.Entry(f_replace, textvariable=self.find_text, width=40).grid(
            row=0, column=1, sticky=tk.EW, padx=4
        )
        ttk.Label(f_replace, text="바꿀 문자열:").grid(row=1, column=0, sticky=tk.W)
        ttk.Entry(f_replace, textvariable=self.replace_text, width=40).grid(
            row=1, column=1, sticky=tk.EW, padx=4
        )
        ttk.Checkbutton(f_replace, text="정규식 사용", variable=self.use_regex).grid(
            row=2, column=1, sticky=tk.W
        )
        ttk.Checkbutton(
            f_replace, text="대소문자 구분", variable=self.case_sensitive
        ).grid(row=3, column=1, sticky=tk.W)
        f_replace.columnconfigure(1, weight=1)

        f_clean = ttk.Frame(nb, padding=8)
        nb.add(f_clean, text="정리(자동)")
        ttk.Label(
            f_clean,
            text="[ ], ( ), { } 안의 내용과 연속 공백, 앞뒤 공백을 제거합니다.",
        ).pack(anchor=tk.W)

        f_affix = ttk.Frame(nb, padding=8)
        nb.add(f_affix, text="접두/접미사")
        ttk.Label(f_affix, text="접두사 (앞에 추가):").grid(row=0, column=0, sticky=tk.W)
        ttk.Entry(f_affix, textvariable=self.prefix_text, width=40).grid(
            row=0, column=1, sticky=tk.EW, padx=4
        )
        ttk.Label(f_affix, text="접미사 (뒤에 추가):").grid(row=1, column=0, sticky=tk.W)
        ttk.Entry(f_affix, textvariable=self.suffix_text, width=40).grid(
            row=1, column=1, sticky=tk.EW, padx=4
        )
        f_affix.columnconfigure(1, weight=1)

        f_num = ttk.Frame(nb, padding=8)
        nb.add(f_num, text="번호 매기기")
        ttk.Label(f_num, text="시작 번호:").grid(row=0, column=0, sticky=tk.W)
        ttk.Spinbox(f_num, from_=0, to=999999, textvariable=self.number_start, width=8).grid(
            row=0, column=1, sticky=tk.W, padx=4
        )
        ttk.Label(f_num, text="자릿수:").grid(row=1, column=0, sticky=tk.W)
        ttk.Spinbox(f_num, from_=1, to=10, textvariable=self.number_digits, width=8).grid(
            row=1, column=1, sticky=tk.W, padx=4
        )
        ttk.Label(f_num, text="형식 ({n}=번호, {name}=원본):").grid(
            row=2, column=0, sticky=tk.W
        )
        ttk.Entry(f_num, textvariable=self.number_template, width=40).grid(
            row=2, column=1, sticky=tk.EW, padx=4
        )
        f_num.columnconfigure(1, weight=1)

        f_case = ttk.Frame(nb, padding=8)
        nb.add(f_case, text="대소문자")
        for label, val in (
            ("소문자로", "lower"),
            ("대문자로", "upper"),
            ("단어 앞글자만 대문자", "title"),
        ):
            ttk.Radiobutton(
                f_case, text=label, value=val, variable=self.case_choice
            ).pack(anchor=tk.W)

        self.mode_tabs = {
            0: "trim",
            1: "replace",
            2: "clean",
            3: "affix",
            4: "number",
            5: "case",
        }
        nb.bind("<<NotebookTabChanged>>", self._on_tab_change)
        self._notebook = nb

        self.target_dir.trace_add("write", lambda *_: self._refresh_preview())
        for var in (
            self.find_text, self.replace_text, self.prefix_text, self.suffix_text,
            self.number_template,
        ):
            var.trace_add("write", lambda *_: self._refresh_preview())
        for var in (
            self.use_regex, self.case_sensitive, self.number_start,
            self.number_digits, self.case_choice,
        ):
            var.trace_add("write", lambda *_: self._refresh_preview())

        tree_frame = ttk.Frame(self.root, padding=(8, 0))
        tree_frame.pack(fill=tk.BOTH, expand=True)
        cols = ("old", "new", "status")
        self.tree = ttk.Treeview(tree_frame, columns=cols, show="headings")
        self.tree.heading("old", text="현재 이름")
        self.tree.heading("new", text="변경될 이름")
        self.tree.heading("status", text="상태")
        self.tree.column("old", width=380)
        self.tree.column("new", width=380)
        self.tree.column("status", width=100, anchor=tk.CENTER)
        ysb = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=ysb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        ysb.pack(side=tk.RIGHT, fill=tk.Y)

        bottom = ttk.Frame(self.root, padding=8)
        bottom.pack(fill=tk.X)
        self.status_label = ttk.Label(bottom, text="")
        self.status_label.pack(side=tk.LEFT)
        ttk.Button(bottom, text="실행", command=self._apply).pack(side=tk.RIGHT)

    def _browse(self) -> None:
        initial = self.target_dir.get() or get_base_dir()
        d = filedialog.askdirectory(initialdir=initial)
        if d:
            self.target_dir.set(d)
            self._refresh_preview()

    def _poll_foreground_explorer(self) -> None:
        try:
            hwnd = ctypes.windll.user32.GetForegroundWindow()
            if hwnd and _win_class_name(hwnd) in EXPLORER_CLASSES:
                self._last_explorer_hwnd = hwnd
        except Exception:
            pass
        self.root.after(500, self._poll_foreground_explorer)

    def _update_dir_controls(self, silent: bool = False) -> None:
        if self.use_current_dir.get():
            path = _resolve_explorer_path(self._last_explorer_hwnd)
            if not path:
                if not silent:
                    messagebox.showwarning(
                        "탐색기 폴더 없음",
                        "열려 있는 탐색기 창을 찾지 못했습니다.\n"
                        "탐색기에서 폴더를 연 뒤 다시 체크하세요.",
                    )
                self.use_current_dir.set(False)
                self.dir_entry.configure(state="normal")
                self.browse_btn.configure(state="normal")
                self._refresh_preview()
                return
            self.target_dir.set(path)
            self.dir_entry.configure(state="disabled")
            self.browse_btn.configure(state="disabled")
        else:
            self.dir_entry.configure(state="normal")
            self.browse_btn.configure(state="normal")
        self._refresh_preview()

    def _on_tab_change(self, _event) -> None:
        idx = self._notebook.index(self._notebook.select())
        self.mode.set(self.mode_tabs.get(idx, "replace"))
        self._refresh_preview()

    def _list_files(self):
        base = self.target_dir.get().strip()
        if not base or not os.path.isdir(base):
            return []
        results = []
        self_path = os.path.abspath(sys.executable if getattr(sys, "frozen", False) else __file__)
        if self.include_subdirs.get():
            for root, _, files in os.walk(base):
                for f in files:
                    p = os.path.join(root, f)
                    if os.path.abspath(p) == self_path:
                        continue
                    results.append(p)
        else:
            for f in os.listdir(base):
                p = os.path.join(base, f)
                if not os.path.isfile(p):
                    continue
                if os.path.abspath(p) == self_path:
                    continue
                results.append(p)
        results.sort()
        return results

    def _transform(self, name: str, index: int) -> str:
        if self.include_extension.get():
            stem, ext = name, ""
        else:
            stem, ext = os.path.splitext(name)

        mode = self.mode.get()
        new_stem = stem

        if mode == "replace":
            find = self.find_text.get()
            repl = self.replace_text.get()
            if find:
                if self.use_regex.get():
                    try:
                        flags = 0 if self.case_sensitive.get() else re.IGNORECASE
                        new_stem = re.sub(find, repl, stem, flags=flags)
                    except re.error:
                        new_stem = stem
                else:
                    if self.case_sensitive.get():
                        new_stem = stem.replace(find, repl)
                    else:
                        new_stem = re.sub(re.escape(find), repl, stem, flags=re.IGNORECASE)
        elif mode == "clean":
            new_stem = re.sub(r"\[[^\]]*\]", "", stem)
            new_stem = re.sub(r"\([^\)]*\)", "", new_stem)
            new_stem = re.sub(r"\{[^\}]*\}", "", new_stem)
            new_stem = re.sub(r"\s+", " ", new_stem).strip()
            new_stem = new_stem.strip("._-")
        elif mode == "affix":
            new_stem = f"{self.prefix_text.get()}{stem}{self.suffix_text.get()}"
        elif mode == "number":
            digits = max(1, int(self.number_digits.get()))
            n = int(self.number_start.get()) + index
            n_str = str(n).zfill(digits)
            tpl = self.number_template.get() or "{n}_{name}"
            new_stem = tpl.replace("{n}", n_str).replace("{name}", stem)
        elif mode == "trim":
            idx = stem.find(" ")
            if idx >= 0:
                new_stem = stem[:idx].rstrip()
        elif mode == "case":
            choice = self.case_choice.get()
            if choice == "lower":
                new_stem = stem.lower()
            elif choice == "upper":
                new_stem = stem.upper()
            elif choice == "title":
                new_stem = stem.title()

        return new_stem + ext

    def _refresh_preview(self) -> None:
        for item in self.tree.get_children():
            self.tree.delete(item)
        files = self._list_files()
        changed = 0
        conflicts = set()
        planned_targets = {}

        for i, path in enumerate(files):
            d = os.path.dirname(path)
            old_name = os.path.basename(path)
            new_name = self._transform(old_name, i)
            new_path = os.path.join(d, new_name)
            status = "변경 없음"
            if new_name != old_name:
                if not new_name.strip():
                    status = "오류: 빈 이름"
                elif new_path in planned_targets or (
                    os.path.exists(new_path) and os.path.abspath(new_path) != os.path.abspath(path)
                ):
                    status = "충돌"
                    conflicts.add(new_path)
                else:
                    status = "변경"
                    changed += 1
                planned_targets[new_path] = path
            self.tree.insert("", tk.END, values=(old_name, new_name, status))

        self.status_label.config(
            text=f"총 {len(files)}개 / 변경 {changed}개 / 충돌 {len(conflicts)}개"
        )

    def _apply(self) -> None:
        if self.dry_run.get():
            messagebox.showinfo(
                "미리보기 모드",
                "'미리보기만' 옵션을 끄면 실제로 파일 이름이 변경됩니다.",
            )
            return

        files = self._list_files()
        plan = []
        seen_targets = set()
        for i, path in enumerate(files):
            d = os.path.dirname(path)
            old_name = os.path.basename(path)
            new_name = self._transform(old_name, i)
            if new_name == old_name:
                continue
            if not new_name.strip():
                messagebox.showerror("오류", f"'{old_name}' 의 새 이름이 비어 있습니다.")
                return
            new_path = os.path.join(d, new_name)
            if new_path in seen_targets or (
                os.path.exists(new_path)
                and os.path.abspath(new_path) != os.path.abspath(path)
            ):
                messagebox.showerror(
                    "충돌", f"'{new_name}' 이름이 이미 존재하거나 중복됩니다."
                )
                return
            seen_targets.add(new_path)
            plan.append((path, new_path))

        if not plan:
            messagebox.showinfo("알림", "변경할 파일이 없습니다.")
            return

        if not messagebox.askyesno(
            "확인", f"{len(plan)}개 파일의 이름을 변경합니다. 진행할까요?"
        ):
            return

        success = 0
        errors = []
        for old, new in plan:
            try:
                os.rename(old, new)
                success += 1
            except OSError as e:
                errors.append(f"{os.path.basename(old)}: {e}")

        msg = f"{success}개 변경 완료."
        if errors:
            msg += f"\n실패 {len(errors)}개:\n" + "\n".join(errors[:10])
        messagebox.showinfo("결과", msg)
        self._save_settings()
        self._refresh_preview()


def main() -> None:
    root = tk.Tk()
    try:
        ttk.Style().theme_use("vista")
    except tk.TclError:
        pass
    RenamerApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
