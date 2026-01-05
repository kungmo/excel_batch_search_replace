import sys
import os
import re
import shutil
import threading
from datetime import datetime
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext

# --- [디자인 라이브러리 설정] ---
try:
    import ttkbootstrap as ttk
    from ttkbootstrap.constants import *
    
    # ttkbootstrap에서는 'Labelframe' (소문자 f)을 사용하는 경우가 있음
    # 버전 호환성을 위해 속성 확인 후 연결
    if hasattr(ttk, 'Labelframe'):
        CustomLabelFrame = ttk.Labelframe
    else:
        CustomLabelFrame = ttk.LabelFrame
        
    # 메인 윈도우 부모 클래스 설정
    AppParent = ttk.Window

except ImportError:
    # 라이브러리가 없으면 기본 tkinter 사용 (폴백)
    import tkinter.ttk as ttk
    print("ttkbootstrap이 설치되지 않아 기본 디자인으로 실행됩니다.")
    CustomLabelFrame = ttk.LabelFrame
    AppParent = tk.Tk

# 엑셀 라이브러리
try:
    from openpyxl import load_workbook
except ImportError:
    messagebox.showerror("오류", "openpyxl 라이브러리가 필요합니다.\npip install openpyxl 명령어로 설치해주세요.")
    sys.exit()

# --- [기존 기능 유지] PlaceholderEntry ---
class PlaceholderEntry(ttk.Entry):
    def __init__(self, master=None, placeholder="", color='grey', *args, **kwargs):
        super().__init__(master, *args, **kwargs)
        self.placeholder = placeholder
        self.placeholder_color = color
        
        self.bind("<FocusIn>", self._on_focus_in)
        self.bind("<FocusOut>", self._on_focus_out)
        
        self._is_placeholder = True
        self._show_placeholder()

    def _show_placeholder(self):
        self.delete(0, tk.END)
        self.insert(0, self.placeholder)
        try:
            self.configure(foreground=self.placeholder_color)
        except: pass
        self._is_placeholder = True

    def _on_focus_in(self, event):
        if self._is_placeholder:
            self.delete(0, tk.END)
            try:
                self.configure(foreground='') # 테마 기본색 복귀
            except: pass
            self._is_placeholder = False

    def _on_focus_out(self, event):
        if not self.get():
            self._show_placeholder()

    def get_valid_text(self):
        if self._is_placeholder:
            return ""
        return self.get()

# --- [기존 로직 유지] ExcelLogic ---
class ExcelLogic:
    def __init__(self, log_callback, progress_callback, finish_callback):
        self.log = log_callback
        self.update_progress = progress_callback
        self.finish = finish_callback

    def search(self, folder_path, search_text, words_before, words_after, file_pattern):
        try:
            all_files = os.listdir(folder_path)
            xlsx_files = [f for f in all_files if f.endswith('.xlsx') and not f.startswith('~$')]
            
            if file_pattern:
                xlsx_files = [f for f in xlsx_files if file_pattern in f]
            
            if not xlsx_files:
                self.finish("❌ 처리할 xlsx 파일이 없습니다.")
                return

            self.log(f"🔍 '{search_text}' 검색 시작 (파일 {len(xlsx_files)}개)\n" + "="*60 + "\n")
            
            total_found = 0
            for i, file_name in enumerate(xlsx_files, 1):
                file_path = os.path.join(folder_path, file_name)
                self.log(f"[{i}/{len(xlsx_files)}] {file_name}...\n")
                self.update_progress((i / len(xlsx_files)) * 100)
                
                results = self._find_context(file_path, search_text, words_before, words_after)
                if results:
                    for res in results:
                        self.log(f"   📍 {res['sheet']} / {res['cell']}: ...{res['before']} [{res['text']}] {res['after']}...\n")
                    total_found += len(results)
            
            self.log("="*60)
            self.finish(f"검색 완료! 총 {total_found}개 발견")

        except Exception as e:
            self.finish(f"❌ 오류 발생: {str(e)}")

    def _find_context(self, file_path, search_text, words_before, words_after):
        try:
            wb = load_workbook(file_path, data_only=True)
            found_list = []
            for sheet in wb.worksheets:
                for row in sheet.iter_rows():
                    for cell in row:
                        if cell.value and isinstance(cell.value, str):
                            if search_text in cell.value:
                                text = cell.value
                                idx = text.find(search_text)
                                before_text = text[:idx]
                                after_text = text[idx + len(search_text):]
                                b_words = re.findall(r'\S+', before_text)
                                a_words = re.findall(r'\S+', after_text)
                                found_list.append({
                                    'sheet': sheet.title,
                                    'cell': f"{cell.column_letter}{cell.row}",
                                    'before': ' '.join(b_words[-words_before:]),
                                    'text': search_text,
                                    'after': ' '.join(a_words[:words_after])
                                })
            wb.close()
            return found_list
        except: return []

    def replace(self, folder_path, search_text, replace_text, file_pattern):
        try:
            all_files = os.listdir(folder_path)
            xlsx_files = [f for f in all_files if f.endswith('.xlsx') and not f.startswith('~$')]
            if file_pattern:
                xlsx_files = [f for f in xlsx_files if file_pattern in f]
            
            if not xlsx_files:
                self.finish("❌ 대상 파일이 없습니다.")
                return

            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            backup_folder = f"backup_{timestamp}"
            backup_path = os.path.join(folder_path, backup_folder)
            os.makedirs(backup_path, exist_ok=True)
            
            for f_name in xlsx_files:
                shutil.copy2(os.path.join(folder_path, f_name), os.path.join(backup_path, f_name))
            
            self.log(f"✅ 백업 완료: {backup_folder}\n🔄 교체 진행 중...\n")

            total_changes = 0
            for i, file_name in enumerate(xlsx_files, 1):
                file_path = os.path.join(folder_path, file_name)
                self.update_progress((i / len(xlsx_files)) * 100)

                try:
                    wb = load_workbook(file_path)
                    file_changed = False
                    for sheet in wb.worksheets:
                        for row in sheet.iter_rows():
                            for cell in row:
                                if cell.value and isinstance(cell.value, str) and search_text in cell.value:
                                    cell.value = cell.value.replace(search_text, replace_text)
                                    total_changes += 1
                                    file_changed = True
                    if file_changed: wb.save(file_path)
                    wb.close()
                except Exception as e:
                    self.log(f"⚠️ {file_name} 오류: {str(e)}\n")

            self.finish(f"교체 완료! 총 {total_changes}개 수정됨\n백업 폴더: {backup_folder}")

        except Exception as e:
            self.finish(f"❌ 오류 발생: {str(e)}")


# --- [UI 변경] App 클래스 ---
class App(AppParent):
    def __init__(self):
        # 디자인 테마 설정 (themename 사용 가능 여부 확인)
        if hasattr(super(), '__init__') and 'themename' in getattr(AppParent, '__init__', {}).__code__.co_varnames:
            super().__init__(themename="cosmo")
        else:
            super().__init__()
            
        self.title("Excel 텍스트 검색/교체 도구 (Modern)")
        self.geometry("950x850")
        self.folder_path = ""
        self.setup_ui()
        
    def setup_ui(self):
        main_frame = ttk.Frame(self, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 1. 폴더 선택 영역
        # [수정] 호환성 문제 해결된 CustomLabelFrame 사용
        folder_group = CustomLabelFrame(main_frame, text=" 📁 1단계: 작업 폴더 설정 ", padding="10")
        folder_group.pack(fill=tk.X, pady=10)
        
        f_inner = ttk.Frame(folder_group)
        f_inner.pack(fill=tk.X)
        
        self.folder_entry = ttk.Entry(f_inner)
        self.folder_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        self.folder_entry.insert(0, "먼저 [폴더 선택] 버튼을 눌러 파일들이 있는 폴더를 지정하세요.")
        self.folder_entry.config(state='readonly')
        
        # bootstyle 옵션은 ttkbootstrap이 있을 때만 적용됨 (오류 방지 위해 try-except 안해도 됨, 무시됨)
        try:
            btn_folder = ttk.Button(f_inner, text="폴더 선택", command=self.select_folder, bootstyle="primary")
        except:
            btn_folder = ttk.Button(f_inner, text="폴더 선택", command=self.select_folder)
        btn_folder.pack(side=tk.RIGHT)

        # 2. 탭 영역
        self.notebook = ttk.Notebook(main_frame)
        self.notebook.pack(fill=tk.X, pady=10)
        
        tab_search = ttk.Frame(self.notebook, padding=15)
        self.notebook.add(tab_search, text="  🔍 검색  ")
        self._init_search_tab(tab_search)

        tab_replace = ttk.Frame(self.notebook, padding=15)
        self.notebook.add(tab_replace, text="  🔄 검색 및 교체  ")
        self._init_replace_tab(tab_replace)

        # 3. 로그 영역
        log_label = ttk.Label(main_frame, text="📋 3단계: 작업 로그", font=("맑은 고딕", 10, "bold"))
        log_label.pack(anchor="w", pady=(10, 5))
        
        self.log_text = scrolledtext.ScrolledText(main_frame, state='disabled', height=12)
        self.log_text.pack(fill=tk.BOTH, expand=True, pady=5)
        if sys.platform == "win32":
            self.log_text.configure(font=("Consolas", 9))
        
        self.progress_var = tk.DoubleVar()
        try:
            self.progress_bar = ttk.Progressbar(main_frame, variable=self.progress_var, maximum=100, bootstyle="success-striped")
        except:
            self.progress_bar = ttk.Progressbar(main_frame, variable=self.progress_var, maximum=100)
        self.progress_bar.pack(fill=tk.X, pady=5)

        # 4. 하단 버튼
        bottom_frame = ttk.Frame(main_frame)
        bottom_frame.pack(fill=tk.X, pady=5)
        
        try:
            btn_usage = ttk.Button(bottom_frame, text="📖 사용법", command=self.show_usage_dialog, bootstyle="info-outline")
            btn_info = ttk.Button(bottom_frame, text="ℹ️ 제작자 정보", command=self.show_info_dialog, bootstyle="secondary-outline")
        except:
            btn_usage = ttk.Button(bottom_frame, text="📖 사용법", command=self.show_usage_dialog)
            btn_info = ttk.Button(bottom_frame, text="ℹ️ 제작자 정보", command=self.show_info_dialog)
            
        btn_usage.pack(side=tk.RIGHT)
        btn_info.pack(side=tk.RIGHT, padx=5)

    def _init_search_tab(self, parent):
        ttk.Label(parent, text="2단계: 검색 옵션 입력", font=("맑은 고딕", 10, "bold")).pack(anchor="w", pady=(0, 10))
        
        f1 = ttk.Frame(parent); f1.pack(fill=tk.X, pady=5)
        self.entry_search_text = PlaceholderEntry(f1, placeholder="검색할 단어나 문장을 입력하세요. (예: 이해함.)")
        self.entry_search_text.pack(fill=tk.X, expand=True)
        self.entry_search_text.bind('<Return>', lambda e: self.start_search())

        f2 = ttk.Frame(parent); f2.pack(fill=tk.X, pady=5)
        self.entry_search_pattern = PlaceholderEntry(f2, placeholder="파일명에 특정 단어가 포함된 파일만 보려면 입력 (예: 과학탐구실험)")
        self.entry_search_pattern.pack(fill=tk.X, expand=True)
        self.entry_search_pattern.bind('<Return>', lambda e: self.start_search())

        f3 = ttk.Frame(parent); f3.pack(fill=tk.X, pady=10)
        ttk.Label(f3, text="앞 단어 수:").pack(side=tk.LEFT)
        self.spin_before = ttk.Spinbox(f3, from_=0, to=20, width=5); self.spin_before.set(5)
        self.spin_before.pack(side=tk.LEFT, padx=5)
        
        ttk.Label(f3, text="뒤 단어 수:").pack(side=tk.LEFT, padx=(10, 0))
        self.spin_after = ttk.Spinbox(f3, from_=0, to=20, width=5); self.spin_after.set(5)
        self.spin_after.pack(side=tk.LEFT, padx=5)

        try:
            btn = ttk.Button(parent, text="🔍 검색 시작 (Enter)", command=self.start_search, bootstyle="success")
        except:
            btn = ttk.Button(parent, text="🔍 검색 시작 (Enter)", command=self.start_search)
        btn.pack(fill=tk.X, pady=15)

    def _init_replace_tab(self, parent):
        ttk.Label(parent, text="2단계: 교체 옵션 입력", font=("맑은 고딕", 10, "bold")).pack(anchor="w", pady=(0, 10))

        f1 = ttk.Frame(parent); f1.pack(fill=tk.X, pady=5)
        self.entry_rep_search = PlaceholderEntry(f1, placeholder="바꾸고 싶은 기존 텍스트 (예: 이해함.)")
        self.entry_rep_search.pack(fill=tk.X, expand=True)
        self.entry_rep_search.bind('<Return>', lambda e: self.start_replace())

        f2 = ttk.Frame(parent); f2.pack(fill=tk.X, pady=5)
        self.entry_rep_replace = PlaceholderEntry(f2, placeholder="새로 바뀔 텍스트 (예: 이해한 바를 서술함.)")
        self.entry_rep_replace.pack(fill=tk.X, expand=True)
        self.entry_rep_replace.bind('<Return>', lambda e: self.start_replace())

        f3 = ttk.Frame(parent); f3.pack(fill=tk.X, pady=5)
        self.entry_rep_pattern = PlaceholderEntry(f3, placeholder="특정 과목 파일만 수정하려면 입력 (예: 과학탐구실험)")
        self.entry_rep_pattern.pack(fill=tk.X, expand=True)
        self.entry_rep_pattern.bind('<Return>', lambda e: self.start_replace())

        try:
            btn = ttk.Button(parent, text="🔄 일괄 교체 시작 (Enter)", command=self.start_replace, bootstyle="warning")
        except:
            btn = ttk.Button(parent, text="🔄 일괄 교체 시작 (Enter)", command=self.start_replace)
        btn.pack(fill=tk.X, pady=15)

    # --- 기능 함수들 ---
    def select_folder(self):
        path = filedialog.askdirectory(title="작업 폴더 선택")
        if path:
            self.folder_path = path
            self.folder_entry.config(state='normal')
            self.folder_entry.delete(0, tk.END)
            self.folder_entry.insert(0, path)
            self.folder_entry.config(state='readonly')

    def log_message(self, msg):
        self.log_text.after(0, self._append_log, msg)

    def _append_log(self, msg):
        self.log_text.config(state='normal')
        self.log_text.insert(tk.END, msg)
        self.log_text.see(tk.END)
        self.log_text.config(state='disabled')

    def update_progress(self, val):
        self.progress_bar.after(0, lambda: self.progress_var.set(val))

    def on_finished(self, msg):
        self.log_message("\n" + msg + "\n")
        self.log_message("=" * 70 + "\n")
        messagebox.showinfo("알림", msg)

    def show_usage_dialog(self):
        title = "사용법 및 제작 의도"
        content = """[🛠 제작 의도]
학교생활기록부 점검 과정에서 여러 학급의 공통 수정 사항을 일일이 작업해야 하는 번거로움을 해결하고자 제작했습니다.
여러 개의 엑셀 파일을 일일이 열지 않아도 한 번에 검색하고 일괄 수정할 수 있습니다. 수정된 파일을 나이스(NEIS)에 바로 업로드하는 것만으로 업무를 빠르게 마칠 수 있도록 돕습니다.

[📖 사용법]
1. NEIS: 성적처리 메뉴에서 [엑셀내려받기]를 통해 작업할 파일들을 준비합니다.
2. 준비된 여러 파일을 하나의 폴더에 모두 모아 넣습니다.
3. 본 프로그램에서 [폴더 선택]을 눌러 해당 폴더를 지정합니다.
4. 검색어 또는 교체 문구를 입력한 후 엔터(Enter)를 누릅니다.
5. 작업 완료 후, 폴더 내의 수정된 파일들을 나이스에 다시 업로드합니다.

--------------------------------------------------------------
Windows 경고 발생 시: '추가 정보' 클릭 후 '실행' 버튼을 선택하세요."""
        self._show_scrollable_message(title, content)

    def show_info_dialog(self):
        title = "제작자 정보"
        content = """제작자: 민경모 (kungmo@snu.ac.kr)

[관련 업무 지원 도구]
http://kungmo2.mooo.com:8501 (생기부 점검 프로그램)
http://kungmo2.mooo.com:8000 (지필평가 원안지 점검 프로그램)

* 본 프로그램은 엑셀 설치 없이도 작동합니다."""
        messagebox.showinfo(title, content)

    def _show_scrollable_message(self, title, content):
        top = tk.Toplevel(self)
        top.title(title)
        top.geometry("600x400")
        txt = scrolledtext.ScrolledText(top, wrap=tk.WORD, font=("Malgun Gothic", 10))
        txt.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        txt.insert(tk.END, content)
        txt.config(state='disabled')
        
        try:
            btn = ttk.Button(top, text="닫기", command=top.destroy, bootstyle="secondary")
        except:
            btn = ttk.Button(top, text="닫기", command=top.destroy)
        btn.pack(pady=5)

    def start_search(self):
        if not self.folder_path: return
        text = self.entry_search_text.get_valid_text().strip()
        pattern = self.entry_search_pattern.get_valid_text().strip()
        if not text: return
        self.log_text.config(state='normal'); self.log_text.delete(1.0, tk.END); self.log_text.config(state='disabled')
        logic = ExcelLogic(self.log_message, self.update_progress, self.on_finished)
        t = threading.Thread(target=logic.search, args=(
            self.folder_path, text, int(self.spin_before.get()), int(self.spin_after.get()), pattern
        ))
        t.daemon = True
        t.start()

    def start_replace(self):
        if not self.folder_path: return
        s_text = self.entry_rep_search.get_valid_text().strip()
        r_text = self.entry_rep_replace.get_valid_text()
        pattern = self.entry_rep_pattern.get_valid_text().strip()
        if not s_text: return
        if messagebox.askquestion("확인", "교체 작업을 진행하시겠습니까?\n원본이 자동 백업됩니다.") == 'yes':
            self.log_text.config(state='normal'); self.log_text.delete(1.0, tk.END); self.log_text.config(state='disabled')
            logic = ExcelLogic(self.log_message, self.update_progress, self.on_finished)
            t = threading.Thread(target=logic.replace, args=(self.folder_path, s_text, r_text, pattern))
            t.daemon = True
            t.start()

if __name__ == "__main__":
    app = App()
    app.mainloop()