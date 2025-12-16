"""Archive manager skeleton for design drawings.
- Back-end automation for archiving, creation, config persistence, and integrity checks.
- Tkinter GUI front-end for user interaction.
"""
from __future__ import annotations

import json
import os
import re
import shutil
from datetime import datetime
from hashlib import sha256
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pandas as pd
import tkinter as tk
from tkinter import ttk, messagebox

# Base paths
BASE_DIR = Path(__file__).resolve().parent
ARCHIVE_DIR = BASE_DIR / "01_Design_Archive"
INBOX_DIR = BASE_DIR / "02_Input_Pending"
TEMPLATE_DIR = BASE_DIR / "Templates"
INDEX_FILE = BASE_DIR / "Design_Index.xlsx"
CONFIG_FILE = BASE_DIR / "config.json"

# Excel columns
INDEX_COLUMNS = [
    "序号",
    "项目代码",
    "子项代码",
    "子项名称",
    "专业代码",
    "图纸编号",
    "版本号",
    "归档日期",
    "存放路径",
    "文件哈希",
    "备注",
]

# Filename pattern: PROJ-SUBPROJ-DISC-DWG-V1.0.ext
FILENAME_PATTERN = re.compile(
    r"^(?P<project>[A-Za-z0-9]+)-(?P<subproject>[A-Za-z0-9]+)-(?P<discipline>[A-Za-z0-9]+)-(?P<drawing>[A-Za-z0-9]+)-(?P<version>V\d+\.\d+)\.(?P<ext>[A-Za-z0-9]+)$"
)


def ensure_directories() -> None:
    """Ensure required directories exist."""
    for path in (ARCHIVE_DIR, INBOX_DIR, TEMPLATE_DIR):
        path.mkdir(parents=True, exist_ok=True)


def ensure_index() -> pd.DataFrame:
    """Load or initialize the Excel index file."""
    if INDEX_FILE.exists():
        df = pd.read_excel(INDEX_FILE)
        return df
    df = pd.DataFrame(columns=INDEX_COLUMNS)
    df.to_excel(INDEX_FILE, index=False)
    return df


def save_index(df: pd.DataFrame) -> None:
    """Persist the Excel index with hyperlinks for file paths."""
    from openpyxl import load_workbook
    from openpyxl.styles import Font
    
    df.to_excel(INDEX_FILE, index=False)
    
    # Add hyperlinks to the "存放路径" column
    try:
        wb = load_workbook(INDEX_FILE)
        ws = wb.active
        
        # Find the column index for "存放路径"
        path_col_idx = None
        for idx, cell in enumerate(ws[1], start=1):
            if cell.value == "存放路径":
                path_col_idx = idx
                break
        
        if path_col_idx:
            # Start from row 2 (skip header)
            for row_idx in range(2, ws.max_row + 1):
                cell = ws.cell(row=row_idx, column=path_col_idx)
                if cell.value:
                    file_path = ARCHIVE_DIR / cell.value
                    if file_path.exists():
                        # Link to the parent folder using Windows path format
                        folder_path = file_path.parent.resolve()
                        # Excel recognizes file:/// with forward slashes for folders
                        folder_link = "file:///" + str(folder_path).replace("\\", "/")
                        cell.hyperlink = folder_link
                        # Make it look like a hyperlink
                        cell.font = Font(color="0563C1", underline="single")
        
        wb.save(INDEX_FILE)
    except Exception as e:
        print(f"设置超链接失败: {e}")
        pass  # Fall back to regular save if hyperlink setting fails


def parse_filename(filename: str) -> Optional[Dict[str, str]]:
    """Safely parse a filename into metadata components using regex."""
    match = FILENAME_PATTERN.match(filename)
    if not match:
        return None
    return match.groupdict()


def compute_file_hash(path: Path, chunk_size: int = 8192) -> str:
    """Compute SHA-256 hash for a file."""
    hasher = sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(chunk_size), b""):
            hasher.update(chunk)
    return hasher.hexdigest()


def load_config() -> Dict[str, str]:
    """Load persisted config; return defaults if missing."""
    if CONFIG_FILE.exists():
        try:
            with CONFIG_FILE.open("r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}


def save_config(key: str, value: str) -> None:
    """Persist a single config key/value pair."""
    data = load_config()
    data[key] = value
    with CONFIG_FILE.open("w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def add_index_record(df: pd.DataFrame, meta: Dict[str, str], file_path: Path, file_hash: str, remark: str = "", archive_date: Optional[str] = None) -> pd.DataFrame:
    """Append a row to the index dataframe.
    
    Args:
        df: The index dataframe
        meta: Metadata dict with project, subproject, subproject_name, discipline, drawing, version keys
        file_path: Path to the file
        file_hash: SHA-256 hash of the file
        remark: Optional remark
        archive_date: Optional archive date string (format: YYYY-MM-DD). If None, uses today's date.
    """
    next_id = (df["序号"].max() or 0) + 1 if not df.empty else 1
    if archive_date is None:
        archive_date = datetime.now().strftime("%Y-%m-%d")
    new_row = {
        "序号": next_id,
        "项目代码": meta.get("project", ""),
        "子项代码": meta.get("subproject", ""),
        "子项名称": meta.get("subproject_name", ""),
        "专业代码": meta.get("discipline", ""),
        "图纸编号": meta.get("drawing", ""),
        "版本号": meta.get("version", ""),
        "归档日期": archive_date,
        "存放路径": str(file_path.relative_to(ARCHIVE_DIR) if file_path.is_absolute() else file_path),
        "文件哈希": file_hash,
        "备注": remark,
    }
    df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
    return df


def main_process() -> Dict[str, List[str]]:
    """Scan inbox, parse names, move files, update index. Returns report."""
    ensure_directories()
    df = ensure_index()
    successes: List[str] = []
    failures: List[str] = []

    for item in INBOX_DIR.iterdir():
        if not item.is_file():
            continue
        meta = parse_filename(item.name)
        if not meta:
            failures.append(f"命名不符合规范: {item.name}")
            continue
        project = meta["project"]
        discipline = meta["discipline"]
        subproject = meta["subproject"]
        archive_target_dir = ARCHIVE_DIR /discipline / project / subproject
        archive_target_dir.mkdir(parents=True, exist_ok=True)
        target_path = archive_target_dir / item.name
        try:
            file_hash = compute_file_hash(item)
            shutil.move(str(item), str(target_path))
            df = add_index_record(df, meta, target_path, file_hash)
            successes.append(f"归档成功: {target_path}")
        except Exception as exc:  # keep going on failures
            failures.append(f"处理失败 {item.name}: {exc}")

    save_index(df)
    return {"success": successes, "failed": failures}


def create_new_drawing(metadata: Dict[str, str], archive_date: Optional[str] = None) -> Dict[str, str]:
    """Create a new drawing from template and update index and config.
    
    Args:
        metadata: Dictionary with project, discipline, drawing, desc, ext, version keys
        archive_date: Optional archive date (format: YYYY-MM-DD). If None, uses today's date.
    """
    ensure_directories()
    df = ensure_index()

    project = metadata.get("project", "").strip()
    subproject = metadata.get("subproject", "").strip()
    discipline = metadata.get("discipline", "").strip()
    drawing_no = metadata.get("drawing", "").strip()
    ext = metadata.get("ext", "dwg").strip()
    version = metadata.get("version", "A").strip() or "A"

    normalized_filename = f"{project}-{subproject}-{discipline}-{drawing_no}-{version}.{ext}"
    archive_dir = ARCHIVE_DIR / project / discipline / version
    archive_dir.mkdir(parents=True, exist_ok=True)
    new_file_path = archive_dir / normalized_filename

    # Pick a template (first available) for now.
    template_candidates = sorted(TEMPLATE_DIR.glob("*.dwt")) or list(TEMPLATE_DIR.glob("*.dwg"))
    if not template_candidates:
        return {"status": "error", "message": "未找到模板文件"}
    template_path = template_candidates[0]

    try:
        shutil.copyfile(template_path, new_file_path)
        file_hash = compute_file_hash(new_file_path)
        df = add_index_record(df, {
            "project": project,
            "subproject": subproject,
            "subproject_name": metadata.get("subproject_name", ""),
            "discipline": discipline,
            "drawing": drawing_no,
            "version": version,
        }, new_file_path, file_hash, remark="新建", archive_date=archive_date)
        save_index(df)
        save_config("last_discipline", discipline)
        return {"status": "ok", "path": str(new_file_path), "filename": normalized_filename}
    except Exception as exc:
        return {"status": "error", "message": str(exc)}


def check_version_integrity() -> Dict[str, List[str]]:
    """Recompute file hashes and report modifications or missing files."""
    ensure_directories()
    df = ensure_index()
    modified: List[str] = []
    missing: List[str] = []

    for _, row in df.iterrows():
        rel_path = row.get("存放路径", "")
        if not rel_path:
            continue
        file_path = ARCHIVE_DIR / rel_path
        if not file_path.exists():
            missing.append(f"缺失: {rel_path}")
            continue
        try:
            new_hash = compute_file_hash(file_path)
            if str(new_hash) != str(row.get("文件哈希", "")):
                modified.append(f"哈希变更: {rel_path}")
        except Exception as exc:
            modified.append(f"校验失败 {rel_path}: {exc}")

    return {"modified": modified, "missing": missing}


def sync_index_from_archive() -> Dict[str, List[str]]:
    """Scan archive folder and sync index with actual files."""
    ensure_directories()
    df = ensure_index()
    added: List[str] = []
    skipped: List[str] = []
    
    # Get existing file paths in index
    existing_paths = set()
    if not df.empty:
        existing_paths = set(df["存放路径"].dropna().astype(str))
    
    # Scan all files in archive directory
    for file_path in ARCHIVE_DIR.rglob("*"):
        if not file_path.is_file():
            continue
        
        try:
            rel_path = file_path.relative_to(ARCHIVE_DIR)
            rel_path_str = str(rel_path)
            
            # Skip if already in index
            if rel_path_str in existing_paths:
                continue
            
            # Parse filename
            meta = parse_filename(file_path.name)
            if not meta:
                skipped.append(f"命名不符: {rel_path_str}")
                continue
            
            # Add to index
            file_hash = compute_file_hash(file_path)
            df = add_index_record(df, meta, file_path, file_hash, remark="从归档同步")
            added.append(f"已添加: {rel_path_str}")
            
        except Exception as exc:
            skipped.append(f"处理失败 {file_path.name}: {exc}")
    
    if added:
        save_index(df)
    
    return {"success": added, "failed": skipped}


def import_and_rename_file(source_path: Path, metadata: Dict[str, str], target_location: str = "inbox", archive_date: Optional[str] = None) -> Dict[str, str]:
    """Import a file, rename it according to naming rules, and move to target location.
    
    Args:
        source_path: Path to the source file to import
        metadata: Dictionary containing project, discipline, drawing, desc, version, ext
        target_location: 'inbox' (copy to inbox) or 'archive' (copy directly to archive)
        archive_date: Optional archive date (format: YYYY-MM-DD). If None, uses today's date.
    
    Returns:
        Dictionary with status and details
    """
    ensure_directories()
    
    if not source_path.exists():
        return {"status": "error", "message": "源文件不存在"}
    
    project = metadata.get("project", "").strip()
    subproject = metadata.get("subproject", "").strip()
    discipline = metadata.get("discipline", "").strip()
    drawing_no = metadata.get("drawing", "").strip()
    version = metadata.get("version", "V1.0").strip() or "V1.0"
    ext = metadata.get("ext", source_path.suffix.lstrip(".")).strip()
    
    if not all([project, subproject, discipline, drawing_no]):
        return {"status": "error", "message": "元数据不完整"}
    
    # Build normalized filename
    normalized_filename = f"{project}-{subproject}-{discipline}-{drawing_no}-{version}.{ext}"
    
    try:
        if target_location == "inbox":
            # Copy to inbox
            target_path = INBOX_DIR / normalized_filename
            shutil.copy2(source_path, target_path)
            return {"status": "ok", "path": str(target_path), "filename": normalized_filename, "location": "收件箱"}
        else:
            # Copy directly to archive
            archive_dir = ARCHIVE_DIR / project / discipline / version
            archive_dir.mkdir(parents=True, exist_ok=True)
            target_path = archive_dir / normalized_filename
            shutil.copy2(source_path, target_path)
            
            # Add to index
            df = ensure_index()
            file_hash = compute_file_hash(target_path)
            df = add_index_record(df, {
                "project": project,
                "subproject": subproject,
                "subproject_name": metadata.get("subproject_name", ""),
                "discipline": discipline,
                "drawing": drawing_no,
                "version": version,
            }, target_path, file_hash, remark="导入重命名", archive_date=archive_date)
            save_index(df)
            
            return {"status": "ok", "path": str(target_path), "filename": normalized_filename, "location": "归档库"}
    except Exception as exc:
        return {"status": "error", "message": str(exc)}


class ArchiveManagerGUI(tk.Tk):
    """Tkinter GUI skeleton for archive manager."""

    def __init__(self) -> None:
        super().__init__()
        self.title("设计图纸自动化管理系统")
        self.geometry("1100x700")
        self.config_data = load_config()
        self._build_ui()
        self._load_index_into_table()

    # ---------------- GUI Construction -----------------
    def _build_ui(self) -> None:
        notebook = ttk.Notebook(self)
        notebook.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)

        frame_new = ttk.Frame(notebook)
        frame_archive = ttk.Frame(notebook)
        frame_query = ttk.Frame(notebook)

        notebook.add(frame_new, text="新建与配置")
        notebook.add(frame_archive, text="归档与校验")
        notebook.add(frame_query, text="查询与状态")

        self._build_new_frame(frame_new)
        self._build_archive_frame(frame_archive)
        self._build_query_frame(frame_query)

    def _build_new_frame(self, parent: ttk.Frame) -> None:
        # Inputs
        lbl_opts = {"padx": 4, "pady": 4, "sticky": tk.W}
        self.project_var = tk.StringVar()
        self.subproject_var = tk.StringVar()
        self.subproject_name_var = tk.StringVar()
        self.discipline_var = tk.StringVar(value=self.config_data.get("last_discipline", ""))
        self.drawing_var = tk.StringVar()
        self.desc_var = tk.StringVar()
        self.ext_var = tk.StringVar(value="dwg")
        self.version_var = tk.StringVar(value="V1.0")

        ttk.Label(parent, text="项目代码").grid(row=0, column=0, **lbl_opts)
        ttk.Entry(parent, textvariable=self.project_var, width=30).grid(row=0, column=1, **lbl_opts)

        ttk.Label(parent, text="子项代码").grid(row=1, column=0, **lbl_opts)
        ttk.Entry(parent, textvariable=self.subproject_var, width=30).grid(row=1, column=1, **lbl_opts)

        ttk.Label(parent, text="子项名称").grid(row=2, column=0, **lbl_opts)
        ttk.Entry(parent, textvariable=self.subproject_name_var, width=40).grid(row=2, column=1, **lbl_opts)

        ttk.Label(parent, text="专业代码").grid(row=3, column=0, **lbl_opts)
        ttk.Entry(parent, textvariable=self.discipline_var, width=30).grid(row=3, column=1, **lbl_opts)

        ttk.Label(parent, text="图纸编号").grid(row=4, column=0, **lbl_opts)
        ttk.Entry(parent, textvariable=self.drawing_var, width=30).grid(row=4, column=1, **lbl_opts)

        ttk.Label(parent, text="描述").grid(row=5, column=0, **lbl_opts)
        ttk.Entry(parent, textvariable=self.desc_var, width=40).grid(row=5, column=1, **lbl_opts)

        ttk.Label(parent, text="版本号").grid(row=6, column=0, **lbl_opts)
        ttk.Entry(parent, textvariable=self.version_var, width=15).grid(row=6, column=1, **lbl_opts)

        ttk.Label(parent, text="后缀").grid(row=7, column=0, **lbl_opts)
        ttk.Entry(parent, textvariable=self.ext_var, width=15).grid(row=7, column=1, **lbl_opts)

        ttk.Label(parent, text="归档日期").grid(row=8, column=0, **lbl_opts)
        self.archive_date_var = tk.StringVar(value=datetime.now().strftime("%Y-%m-%d"))
        ttk.Entry(parent, textvariable=self.archive_date_var, width=15).grid(row=8, column=1, **lbl_opts)

        # Preview
        self.preview_var = tk.StringVar()
        ttk.Label(parent, text="文件名预览:").grid(row=9, column=0, **lbl_opts)
        ttk.Label(parent, textvariable=self.preview_var, foreground="blue").grid(row=9, column=1, **lbl_opts)

        # Update preview on change
        for var in [self.project_var, self.subproject_var, self.discipline_var, self.drawing_var, self.desc_var, self.version_var, self.ext_var]:
            var.trace_add("write", lambda *_: self._update_preview())
        self._update_preview()

        # Action buttons
        ttk.Button(parent, text="创建并打开新图纸", command=self._on_create_new).grid(row=10, column=0, columnspan=2, padx=4, pady=4, sticky=tk.EW)
        
        # Import and rename section
        ttk.Separator(parent, orient="horizontal").grid(row=11, column=0, columnspan=2, sticky=tk.EW, pady=10)
        ttk.Label(parent, text="导入并重命名现有文件", font=("Arial", 10, "bold")).grid(row=12, column=0, columnspan=2, padx=4, pady=4, sticky=tk.W)
        
        import_frame = ttk.Frame(parent)
        import_frame.grid(row=13, column=0, columnspan=2, padx=4, pady=4, sticky=tk.EW)
        
        ttk.Button(import_frame, text="选择文件并导入到收件箱", command=self._on_import_to_inbox).pack(side=tk.LEFT, padx=2)
        ttk.Button(import_frame, text="选择文件并直接归档", command=self._on_import_to_archive).pack(side=tk.LEFT, padx=2)

    def _build_archive_frame(self, parent: ttk.Frame) -> None:
        ttk.Button(parent, text="运行归档与索引", command=self._on_run_archive).pack(fill=tk.X, padx=8, pady=8)
        ttk.Button(parent, text="从归档文件夹同步索引", command=self._on_sync_index).pack(fill=tk.X, padx=8, pady=8)
        ttk.Button(parent, text="运行版本校验", command=self._on_run_check).pack(fill=tk.X, padx=8, pady=8)
        self.archive_log = tk.Text(parent, height=10)
        self.archive_log.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)

    def _build_query_frame(self, parent: ttk.Frame) -> None:
        search_frame = ttk.Frame(parent)
        search_frame.pack(fill=tk.X, padx=8, pady=4)
        ttk.Label(search_frame, text="查询").pack(side=tk.LEFT, padx=4)
        self.search_var = tk.StringVar()
        ttk.Entry(search_frame, textvariable=self.search_var, width=30).pack(side=tk.LEFT, padx=4)
        ttk.Button(search_frame, text="过滤", command=self._on_filter).pack(side=tk.LEFT, padx=4)
        ttk.Button(search_frame, text="重置", command=self._on_reset_filter).pack(side=tk.LEFT, padx=4)
        ttk.Button(search_frame, text="打开选中文件所在文件夹", command=self._on_open_folder).pack(side=tk.LEFT, padx=4)

        # Table - exclude file hash column
        display_columns = [col for col in INDEX_COLUMNS if col != "文件哈希"]
        self.tree = ttk.Treeview(parent, columns=display_columns, show="headings")
        for col in display_columns:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=120, anchor=tk.CENTER)
        self.tree.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)

        # Status/log
        self.status_text = tk.Text(parent, height=8)
        self.status_text.pack(fill=tk.BOTH, expand=False, padx=8, pady=8)

    # ---------------- Event Handlers -----------------
    def _update_preview(self) -> None:
        filename = f"{self.project_var.get()}-{self.subproject_var.get()}-{self.discipline_var.get()}-{self.drawing_var.get() or 'A'}.{self.ext_var.get() or 'dwg'}"
        self.preview_var.set(filename)

    def _on_create_new(self) -> None:
        metadata = {
            "project": self.project_var.get(),
            "subproject": self.subproject_var.get(),
            "subproject_name": self.subproject_name_var.get(),
            "discipline": self.discipline_var.get(),
            "drawing": self.drawing_var.get(),
            "desc": self.desc_var.get(),
            "version": self.version_var.get() or "V1.0",
            "ext": self.ext_var.get() or "dwg",
        }
        archive_date = self.archive_date_var.get()
        result = create_new_drawing(metadata, archive_date=archive_date)
        if result.get("status") == "ok":
            messagebox.showinfo("成功", f"已创建: {result.get('filename')}")
            self.config_data = load_config()
            self._load_index_into_table()
        else:
            messagebox.showerror("错误", result.get("message", "未知错误"))
    
    def _on_import_to_inbox(self) -> None:
        from tkinter import filedialog
        
        # Check if all required metadata is filled
        if not all([self.project_var.get().strip(), self.subproject_var.get().strip(), self.discipline_var.get().strip(), 
                   self.drawing_var.get().strip(), self.desc_var.get().strip()]):
            messagebox.showwarning("数据不完整", "请先填写项目代码、子项代码、专业代码、图纸编号和描述")
            return
        
        file_path = filedialog.askopenfilename(
            title="选择要导入的文件",
            filetypes=[("所有文件", "*.*"), ("CAD文件", "*.dwg;*.dxf"), ("图片", "*.jpg;*.png;*.pdf")]
        )
        if not file_path:
            return
        
        metadata = {
            "project": self.project_var.get(),
            "subproject": self.subproject_var.get(),
            "subproject_name": self.subproject_name_var.get(),
            "discipline": self.discipline_var.get(),
            "drawing": self.drawing_var.get(),
            "desc": self.desc_var.get(),
            "version": self.version_var.get() or "V1.0",
            "ext": Path(file_path).suffix.lstrip("."),
        }
        archive_date = self.archive_date_var.get()
        
        result = import_and_rename_file(Path(file_path), metadata, target_location="inbox", archive_date=archive_date)
        if result.get("status") == "ok":
            messagebox.showinfo("成功", f"已导入到{result.get('location')}: {result.get('filename')}")
        else:
            messagebox.showerror("错误", result.get("message", "未知错误"))
    
    def _on_import_to_archive(self) -> None:
        from tkinter import filedialog
        
        # Check if all required metadata is filled
        if not all([self.project_var.get().strip(), self.subproject_var.get().strip(), self.discipline_var.get().strip(), 
                   self.drawing_var.get().strip(), self.desc_var.get().strip()]):
            messagebox.showwarning("数据不完整", "请先填写项目代码、子项代码、专业代码、图纸编号和描述")
            return
        
        file_path = filedialog.askopenfilename(
            title="选择要导入的文件",
            filetypes=[("所有文件", "*.*"), ("CAD文件", "*.dwg;*.dxf"), ("图片", "*.jpg;*.png;*.pdf")]
        )
        if not file_path:
            return
        
        metadata = {
            "project": self.project_var.get(),
            "subproject": self.subproject_var.get(),
            "subproject_name": self.subproject_name_var.get(),
            "discipline": self.discipline_var.get(),
            "drawing": self.drawing_var.get(),
            "desc": self.desc_var.get(),
            "version": self.version_var.get() or "V1.0",
            "ext": Path(file_path).suffix.lstrip("."),
        }
        archive_date = self.archive_date_var.get()
        
        result = import_and_rename_file(Path(file_path), metadata, target_location="archive", archive_date=archive_date)
        if result.get("status") == "ok":
            messagebox.showinfo("成功", f"已导入到{result.get('location')}: {result.get('filename')}")
            self._load_index_into_table()
        else:
            messagebox.showerror("错误", result.get("message", "未知错误"))

    def _on_run_archive(self) -> None:
        report = main_process()
        self._append_log(report)
        self._load_index_into_table()

    def _on_sync_index(self) -> None:
        report = sync_index_from_archive()
        self._append_log(report)
        self._load_index_into_table()
        if not report.get("success") and not report.get("failed"):
            messagebox.showinfo("完成", "索引已是最新，无需更新。")
        else:
            messagebox.showinfo("完成", f"同步完成：新增 {len(report.get('success', []))} 条，跳过 {len(report.get('failed', []))} 条。")

    def _on_run_check(self) -> None:
        report = check_version_integrity()
        lines = []
        if report.get("modified"):
            lines.append("修改文件:\n" + "\n".join(report["modified"]))
        if report.get("missing"):
            lines.append("缺失文件:\n" + "\n".join(report["missing"]))
        if not lines:
            lines.append("校验完成，未发现异常。")
        self._append_log({"success": lines, "failed": []})

    def _on_open_folder(self) -> None:
        """Open the folder of the selected file in the treeview."""
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("提示", "请先在表格中选中一行")
            return
        
        # Get the selected item
        item = selected[0]
        values = self.tree.item(item, "values")
        
        # Find the "存放路径" column index
        try:
            path_col_idx = INDEX_COLUMNS.index("存放路径")
            rel_path = values[path_col_idx]
            
            if not rel_path:
                messagebox.showwarning("提示", "该记录没有存放路径")
                return
            
            file_path = ARCHIVE_DIR / rel_path
            
            if not file_path.exists():
                messagebox.showerror("错误", f"文件不存在: {file_path}")
                return
            
            folder_path = file_path.parent
            try:
                os.startfile(str(folder_path))  # type: ignore[attr-defined]
            except AttributeError:
                # Fallback for non-Windows systems
                import subprocess
                subprocess.Popen(["explorer", str(folder_path)])
        except Exception as e:
            messagebox.showerror("错误", f"打开文件夹失败: {e}")

    def _on_filter(self) -> None:
        keyword = self.search_var.get().strip()
        if not keyword:
            return
        df = ensure_index()
        mask = df.apply(lambda row: keyword.lower() in str(row.to_dict()).lower(), axis=1)
        filtered = df[mask]
        self._populate_tree(filtered)

    def _on_reset_filter(self) -> None:
        self.search_var.set("")
        self._load_index_into_table()

    # ---------------- Helpers -----------------
    def _append_log(self, report: Dict[str, List[str]]) -> None:
        self.archive_log.insert(tk.END, "\n".join(report.get("success", [])) + "\n")
        self.archive_log.insert(tk.END, "\n".join(report.get("failed", [])) + "\n")
        self.archive_log.see(tk.END)
        if hasattr(self, "status_text"):
            self.status_text.insert(tk.END, "\n".join(report.get("success", [])) + "\n")
            self.status_text.insert(tk.END, "\n".join(report.get("failed", [])) + "\n")
            self.status_text.see(tk.END)

    def _load_index_into_table(self) -> None:
        df = ensure_index()
        self._populate_tree(df)

    def _populate_tree(self, df: pd.DataFrame) -> None:
        for row in self.tree.get_children():
            self.tree.delete(row)
        if df.empty:
            return
        
        # Get display columns (excluding file hash)
        display_columns = [col for col in INDEX_COLUMNS if col != "文件哈希"]
        
        for _, row in df.iterrows():
            # Only include values for display columns
            values = [row.get(col, "") for col in display_columns]
            self.tree.insert("", tk.END, values=values)


def main() -> None:
    ensure_directories()
    ensure_index()
    app = ArchiveManagerGUI()
    app.mainloop()


if __name__ == "__main__":
    main()
