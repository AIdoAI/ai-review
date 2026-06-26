#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Local material resubmission workbench for AI pre-review.

Run:
  python3 app.py

The app reads the customer-call workbook, keeps state in JSON, and stores
uploaded files under this directory. It uses only Python stdlib plus openpyxl.
"""

from __future__ import annotations

import base64
import copy
import datetime as dt
import hashlib
import html
import hmac
import json
import mimetypes
import os
import re
import secrets
import socket
import sys
import threading
import urllib.parse
import zipfile
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


BASE_DIR = Path(__file__).resolve().parent
CONFIG_PATH = BASE_DIR / "config.local.json"
DEFAULT_SOURCE_WORKBOOK = BASE_DIR / "source.xlsx"
DATA_DIR = BASE_DIR / "data"
UPLOAD_DIR = BASE_DIR / "补材料上传归档"
EXPORT_DIR = BASE_DIR / "导出"
BACKUP_DIR = BASE_DIR / "备份"
STATE_PATH = DATA_DIR / "state.json"
SECRET_PATH = DATA_DIR / "session_secret.key"
HOST = os.environ.get("AI_WORKBENCH_HOST", "127.0.0.1")
DEFAULT_PORT = 8765
MAX_UPLOAD_BYTES = 120 * 1024 * 1024
SESSION_COOKIE = "ai_review_admin"
SESSION_MAX_AGE_SECONDS = 12 * 60 * 60
LOOKUP_ATTEMPTS: dict[str, list[float]] = {}

MATERIAL_ORDER = {
    "M1": 1,
    "M2": 2,
    "M3": 3,
    "M4": 4,
    "M5": 5,
    "M6": 6,
    "M7": 7,
    "M8": 8,
    "M9": 9,
    "M10": 10,
    "M11": 11,
    "M12": 12,
    "综合": 99,
}


def now_text() -> str:
    return dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def timestamp() -> str:
    return dt.datetime.now().strftime("%Y%m%d_%H%M%S")


def safe_name(value: Any, max_len: int = 80) -> str:
    text = str(value or "").strip()
    text = re.sub(r"[\\/:*?\"<>|\r\n\t]+", "_", text)
    text = re.sub(r"\s+", " ", text).strip(" .")
    return (text or "未命名")[:max_len]


def normalize_phone(value: Any) -> str:
    return re.sub(r"\D+", "", str(value or ""))


def mask_phone(value: Any) -> str:
    digits = normalize_phone(value)
    if len(digits) < 7:
        return digits
    return f"{digits[:3]}****{digits[-4:]}"


def cell_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, dt.datetime):
        return value.strftime("%Y-%m-%d")
    return str(value).strip()


def app_config() -> dict[str, Any]:
    if not CONFIG_PATH.exists():
        return {}
    try:
        with CONFIG_PATH.open("r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def source_workbook_path() -> Path:
    env_path = os.environ.get("AI_WORKBENCH_SOURCE")
    if env_path:
        return Path(env_path).expanduser().resolve()
    configured = app_config().get("source_workbook")
    if configured:
        return Path(configured).expanduser().resolve()
    return DEFAULT_SOURCE_WORKBOOK


def admin_password() -> str:
    return os.environ.get("AI_WORKBENCH_ADMIN_PASSWORD") or str(app_config().get("admin_password", ""))


def max_upload_bytes() -> int:
    configured = os.environ.get("AI_WORKBENCH_MAX_UPLOAD_MB") or app_config().get("max_upload_mb")
    try:
        mb = int(configured)
        if mb > 0:
            return mb * 1024 * 1024
    except Exception:
        pass
    return MAX_UPLOAD_BYTES


def max_upload_mb() -> int:
    return max_upload_bytes() // (1024 * 1024)


def session_secret() -> str:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    if SECRET_PATH.exists():
        return SECRET_PATH.read_text(encoding="utf-8").strip()
    secret = secrets.token_urlsafe(48)
    SECRET_PATH.write_text(secret, encoding="utf-8")
    return secret


def make_session_cookie(is_https: bool) -> str:
    ts = str(int(dt.datetime.now().timestamp()))
    sig = hmac.new(session_secret().encode("utf-8"), ts.encode("utf-8"), hashlib.sha256).hexdigest()
    value = f"{ts}:{sig}"
    attrs = [f"{SESSION_COOKIE}={value}", "Path=/", "HttpOnly", "SameSite=Lax", f"Max-Age={SESSION_MAX_AGE_SECONDS}"]
    if is_https:
        attrs.append("Secure")
    return "; ".join(attrs)


def clear_session_cookie() -> str:
    return f"{SESSION_COOKIE}=; Path=/; HttpOnly; SameSite=Lax; Max-Age=0"


def verify_session_cookie(cookie_header: str) -> bool:
    cookies = {}
    for part in (cookie_header or "").split(";"):
        if "=" in part:
            key, value = part.strip().split("=", 1)
            cookies[key] = value
    raw = cookies.get(SESSION_COOKIE, "")
    if ":" not in raw:
        return False
    ts, sig = raw.split(":", 1)
    expected = hmac.new(session_secret().encode("utf-8"), ts.encode("utf-8"), hashlib.sha256).hexdigest()
    if not hmac.compare_digest(expected, sig):
        return False
    try:
        age = int(dt.datetime.now().timestamp()) - int(ts)
    except ValueError:
        return False
    return 0 <= age <= SESSION_MAX_AGE_SECONDS


def read_sheet_records(wb, sheet_name: str) -> list[dict[str, str]]:
    ws = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []
    headers = [cell_text(v) for v in rows[0]]
    records: list[dict[str, str]] = []
    for row in rows[1:]:
        if not any(v not in (None, "") for v in row):
            continue
        record = {}
        for i, header in enumerate(headers):
            if not header:
                continue
            record[header] = cell_text(row[i] if i < len(row) else "")
        records.append(record)
    return records


def load_tasks_from_workbook() -> dict[str, dict[str, Any]]:
    source_workbook = source_workbook_path()
    if not source_workbook.exists():
        raise FileNotFoundError(f"找不到源表：{source_workbook}。请设置 AI_WORKBENCH_SOURCE，或创建 config.local.json。")

    wb = load_workbook(source_workbook, read_only=True, data_only=True)
    call_rows = read_sheet_records(wb, "传呼清单_需补")
    material_rows = read_sheet_records(wb, "按材料项拆分")

    tasks: dict[str, dict[str, Any]] = {}
    for row in call_rows:
        task_id = row.get("参赛用户编号", "")
        if not task_id:
            continue
        tasks[task_id] = {
            "id": task_id,
            "call_status": row.get("传呼状态", "待传呼") or "待传呼",
            "priority": row.get("补正优先级", ""),
            "duplicate_flag": row.get("重复项标记", ""),
            "duplicate_note": row.get("重复处理建议", ""),
            "duplicate_group": row.get("重复组编号", ""),
            "project_name": row.get("项目名称", ""),
            "company": row.get("申报单位", ""),
            "contact_name": row.get("联系人姓名", ""),
            "contact_title": row.get("联系人职务", ""),
            "contact_phone": row.get("联系人手机", ""),
            "apply_type": row.get("申报方式", ""),
            "project_stage": row.get("项目阶段", ""),
            "overall_result": row.get("总体结论", ""),
            "missing_count": row.get("需补材料项数", ""),
            "missing_summary": row.get("规范化缺失材料项", ""),
            "standard_fix": row.get("标准补正内容", ""),
            "call_script": row.get("客服传呼话术", ""),
            "review_original": row.get("审核原话归并", ""),
            "need_material_summary": row.get("需补材料汇总", ""),
            "action": row.get("处理建议", ""),
            "reviewer": row.get("审核人", ""),
            "review_date": row.get("审核日期", ""),
            "source_file": row.get("来源文件", ""),
            "source_row": row.get("原表行号", ""),
            "materials": [],
        }

    for row in material_rows:
        task_id = row.get("参赛用户编号", "")
        if task_id not in tasks:
            continue
        code = row.get("材料项代码", "") or "综合"
        name = row.get("材料项名称", "") or "综合补正"
        material = {
            "code": code,
            "name": name,
            "status": row.get("状态", ""),
            "missing_type": row.get("缺失类型", ""),
            "standard_fix": row.get("标准补正内容", ""),
            "staff_note": row.get("员工说明或需补", ""),
        }
        existing = {
            (m.get("code"), m.get("name"), m.get("standard_fix"))
            for m in tasks[task_id]["materials"]
        }
        key = (material["code"], material["name"], material["standard_fix"])
        if key not in existing:
            tasks[task_id]["materials"].append(material)

    for task in tasks.values():
        task["materials"].sort(
            key=lambda m: (MATERIAL_ORDER.get(m["code"], 98), m["name"])
        )

    return dict(sorted(tasks.items(), key=lambda kv: int(kv[0]) if kv[0].isdigit() else 99999))


def load_json(path: Path, default: Any) -> Any:
    if not path.exists():
        return copy.deepcopy(default)
    with path.open("r", encoding="utf-8") as f:
        return json.load(f)


def write_json_atomic(path: Path, value: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    with tmp.open("w", encoding="utf-8") as f:
        json.dump(value, f, ensure_ascii=False, indent=2)
    tmp.replace(path)


class Store:
    def __init__(self) -> None:
        self.lock = threading.Lock()
        self.tasks = load_tasks_from_workbook()
        self.state = load_json(STATE_PATH, {"tasks": {}})
        self._ensure_state()

    def _ensure_state(self) -> None:
        changed = False
        state_tasks = self.state.setdefault("tasks", {})
        for task_id in self.tasks:
            if task_id not in state_tasks:
                state_tasks[task_id] = {
                    "upload_token": secrets.token_urlsafe(24),
                    "notify_status": "待通知",
                    "review_status": "待上传",
                    "admin_note": "",
                    "applicant_note": "",
                    "uploads": [],
                    "history": [{"time": now_text(), "event": "创建补材料任务"}],
                }
                changed = True
            elif not state_tasks[task_id].get("upload_token"):
                state_tasks[task_id]["upload_token"] = secrets.token_urlsafe(24)
                state_tasks[task_id].setdefault("history", []).append(
                    {"time": now_text(), "event": "生成安全上传链接 token"}
                )
                changed = True
        if changed:
            write_json_atomic(STATE_PATH, self.state)

    def merged_task(self, task_id: str) -> dict[str, Any] | None:
        task = self.tasks.get(task_id)
        if not task:
            return None
        state = self.state.get("tasks", {}).get(task_id, {})
        merged = copy.deepcopy(task)
        merged.update(
            {
                "notify_status": state.get("notify_status", "待通知"),
                "review_status": state.get("review_status", "待上传"),
                "admin_note": state.get("admin_note", ""),
                "applicant_note": state.get("applicant_note", ""),
                "uploads": state.get("uploads", []),
                "history": state.get("history", []),
                "upload_token": state.get("upload_token", ""),
            }
        )
        return merged

    def all_tasks(self) -> list[dict[str, Any]]:
        return [self.merged_task(task_id) for task_id in self.tasks if self.merged_task(task_id)]

    def valid_upload_token(self, task_id: str, token: str) -> bool:
        state = self.state.get("tasks", {}).get(task_id, {})
        saved = str(state.get("upload_token", ""))
        return bool(saved and token and hmac.compare_digest(saved, token))

    def upload_url(self, task_id: str, base_url: str) -> str:
        state = self.state.get("tasks", {}).get(task_id, {})
        token = urllib.parse.quote(str(state.get("upload_token", "")))
        return f"{base_url}/task/{urllib.parse.quote(task_id)}?token={token}"

    def lookup_by_phone(self, phone: str, base_url: str) -> list[dict[str, Any]]:
        normalized = normalize_phone(phone)
        if len(normalized) < 7:
            return []
        results = []
        for task in self.all_tasks():
            if normalize_phone(task.get("contact_phone")) != normalized:
                continue
            results.append(
                {
                    "id": task["id"],
                    "project_name": task["project_name"],
                    "company": task["company"],
                    "contact_name": task["contact_name"],
                    "contact_phone_masked": mask_phone(task.get("contact_phone")),
                    "missing_summary": task["missing_summary"],
                    "review_status": task["review_status"],
                    "upload_count": len(task["uploads"]),
                    "upload_url": self.upload_url(task["id"], base_url),
                }
            )
        return results

    def update_status(self, task_id: str, updates: dict[str, Any]) -> dict[str, Any] | None:
        with self.lock:
            if task_id not in self.tasks:
                return None
            state = self.state.setdefault("tasks", {}).setdefault(task_id, {})
            changed_parts = []
            for key in ["notify_status", "review_status", "admin_note", "applicant_note"]:
                if key in updates:
                    state[key] = str(updates.get(key) or "")
                    changed_parts.append(f"{key}={state[key]}")
            if changed_parts:
                state.setdefault("history", []).append(
                    {"time": now_text(), "event": "更新状态：" + "；".join(changed_parts)}
                )
            write_json_atomic(STATE_PATH, self.state)
            return self.merged_task(task_id)

    def add_upload(self, task_id: str, material_code: str, filename: str, content_b64: str) -> dict[str, Any]:
        with self.lock:
            task = self.tasks.get(task_id)
            if not task:
                raise ValueError("任务不存在")
            raw = base64.b64decode(content_b64, validate=True)
            if len(raw) > max_upload_bytes():
                raise ValueError(f"文件过大，单个文件上限为 {max_upload_mb()} MB")

            material = next(
                (m for m in task["materials"] if m["code"] == material_code),
                {"code": material_code or "综合", "name": "综合补正"},
            )
            folder = (
                UPLOAD_DIR
                / f"参赛用户{safe_name(task_id, 20)}_{safe_name(task['project_name'], 60)}"
                / f"{safe_name(material['code'], 20)}_{safe_name(material.get('name', ''), 40)}"
            )
            folder.mkdir(parents=True, exist_ok=True)

            safe_file = safe_name(filename, 120)
            target = folder / f"{timestamp()}_{safe_file}"
            if target.exists():
                target = folder / f"{timestamp()}_{os.getpid()}_{safe_file}"
            with target.open("wb") as f:
                f.write(raw)

            rel_path = target.relative_to(BASE_DIR).as_posix()
            record = {
                "time": now_text(),
                "material_code": material["code"],
                "material_name": material.get("name", ""),
                "filename": safe_file,
                "size": len(raw),
                "path": rel_path,
            }

            state = self.state.setdefault("tasks", {}).setdefault(task_id, {})
            state.setdefault("uploads", []).append(record)
            if state.get("review_status", "待上传") == "待上传":
                state["review_status"] = "已上传待复核"
            state.setdefault("history", []).append(
                {
                    "time": now_text(),
                    "event": f"上传 {record['material_code']} {record['filename']}",
                }
            )
            write_json_atomic(STATE_PATH, self.state)
            return record

    def export_xlsx(self, base_url: str) -> Path:
        tasks = self.all_tasks()
        EXPORT_DIR.mkdir(parents=True, exist_ok=True)
        output = EXPORT_DIR / f"补材料工作台_复核导出_{dt.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

        wb = Workbook()
        ws = wb.active
        ws.title = "项目状态"
        headers = [
            "参赛用户编号",
            "补正优先级",
            "通知状态",
            "复核状态",
            "项目名称",
            "申报单位",
            "联系人姓名",
            "联系人手机",
            "申报方式",
            "缺失材料项",
            "上传文件数",
            "上传材料项",
            "后台备注",
            "申报人说明",
            "上传页面",
            "客服传呼话术",
            "审核原话",
            "来源文件",
            "原表行号",
        ]
        ws.append(headers)
        for task in tasks:
            upload_codes = sorted({u.get("material_code", "") for u in task["uploads"] if u.get("material_code")})
            ws.append(
                [
                    task["id"],
                    task["priority"],
                    task["notify_status"],
                    task["review_status"],
                    task["project_name"],
                    task["company"],
                    task["contact_name"],
                    task["contact_phone"],
                    task["apply_type"],
                    task["missing_summary"],
                    len(task["uploads"]),
                    "；".join(upload_codes),
                    task["admin_note"],
                    task["applicant_note"],
                    self.upload_url(task["id"], base_url),
                    task["call_script"],
                    task["review_original"],
                    task["source_file"],
                    task["source_row"],
                ]
            )

        ws2 = wb.create_sheet("上传明细")
        detail_headers = [
            "参赛用户编号",
            "项目名称",
            "申报单位",
            "材料项代码",
            "材料项名称",
            "文件名",
            "大小KB",
            "上传时间",
            "本地路径",
        ]
        ws2.append(detail_headers)
        for task in tasks:
            for upload in task["uploads"]:
                ws2.append(
                    [
                        task["id"],
                        task["project_name"],
                        task["company"],
                        upload.get("material_code", ""),
                        upload.get("material_name", ""),
                        upload.get("filename", ""),
                        round(int(upload.get("size", 0)) / 1024, 1),
                        upload.get("time", ""),
                        str(BASE_DIR / upload.get("path", "")),
                    ]
                )

        for sheet in [ws, ws2]:
            sheet.freeze_panes = "A2"
            for cell in sheet[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="2F5597")
                cell.alignment = Alignment(horizontal="center", vertical="center")
            for row in sheet.iter_rows():
                for cell in row:
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
            for col_idx, column_cells in enumerate(sheet.columns, 1):
                values = [str(c.value or "") for c in column_cells[:80]]
                width = min(max(max((len(v) for v in values), default=8) + 2, 10), 42)
                sheet.column_dimensions[get_column_letter(col_idx)].width = width

        wb.save(output)
        return output

    def export_sms_xlsx(self, base_url: str) -> Path:
        tasks = self.all_tasks()
        EXPORT_DIR.mkdir(parents=True, exist_ok=True)
        output = EXPORT_DIR / f"短信发送清单_{dt.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

        wb = Workbook()
        ws = wb.active
        ws.title = "短信发送清单"
        headers = [
            "参赛用户编号",
            "联系人姓名",
            "联系人手机",
            "项目名称",
            "申报单位",
            "缺失材料项",
            "专属上传链接",
            "公共入口",
            "短信内容_专属链接",
            "短信内容_公共入口",
        ]
        ws.append(headers)
        public_url = f"{base_url}/submit"
        for task in tasks:
            direct_url = self.upload_url(task["id"], base_url)
            project = task["project_name"]
            missing = task["missing_summary"]
            direct_msg = (
                f"【AI预审】您申报的《{project}》需补充材料：{missing}。"
                f"请点击链接上传：{direct_url}"
            )
            public_msg = (
                f"【AI预审】您申报的项目需补充材料，请打开链接并输入申报联系人手机号查询上传：{public_url}"
            )
            ws.append(
                [
                    task["id"],
                    task["contact_name"],
                    task["contact_phone"],
                    project,
                    task["company"],
                    missing,
                    direct_url,
                    public_url,
                    direct_msg,
                    public_msg,
                ]
            )

        ws.freeze_panes = "A2"
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="2F5597")
            cell.alignment = Alignment(horizontal="center", vertical="center")
        widths = [12, 12, 16, 34, 34, 36, 52, 32, 64, 52]
        for idx, width in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(idx)].width = width
        for row in ws.iter_rows():
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)

        wb.save(output)
        return output

    def create_backup(self) -> Path:
        BACKUP_DIR.mkdir(parents=True, exist_ok=True)
        output = BACKUP_DIR / f"补材料工作台_备份_{dt.datetime.now().strftime('%Y%m%d_%H%M%S')}.zip"
        with zipfile.ZipFile(output, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            if STATE_PATH.exists():
                zf.write(STATE_PATH, STATE_PATH.relative_to(BASE_DIR).as_posix())
            for root in [UPLOAD_DIR, EXPORT_DIR]:
                if not root.exists():
                    continue
                for file_path in root.rglob("*"):
                    if file_path.is_file():
                        zf.write(file_path, file_path.relative_to(BASE_DIR).as_posix())
        return output


STORE = Store()


STYLE = """
body{margin:0;background:#f6f7f9;color:#1d2733;font-family:-apple-system,BlinkMacSystemFont,"Segoe UI","PingFang SC","Microsoft YaHei",Arial,sans-serif}
a{color:#1f5fbf;text-decoration:none}
.top{position:sticky;top:0;z-index:2;background:#fff;border-bottom:1px solid #dde3ea;padding:14px 22px;display:flex;gap:14px;align-items:center;justify-content:space-between}
.brand{font-size:18px;font-weight:700}.nav{display:flex;gap:10px;align-items:center}
.btn{border:1px solid #b9c6d6;background:#fff;border-radius:6px;padding:8px 12px;cursor:pointer;color:#1d2733;font-size:14px}
.btn.primary{background:#1f5fbf;color:white;border-color:#1f5fbf}.btn.good{background:#16825d;color:white;border-color:#16825d}.btn.warn{background:#a05a00;color:white;border-color:#a05a00}
.wrap{max-width:1360px;margin:0 auto;padding:20px}
.grid{display:grid;grid-template-columns:repeat(5,minmax(0,1fr));gap:12px;margin-bottom:16px}
.stat{background:#fff;border:1px solid #dde3ea;border-radius:8px;padding:14px}.stat .n{font-size:26px;font-weight:800}.stat .t{color:#667789;font-size:13px;margin-top:4px}
.panel{background:#fff;border:1px solid #dde3ea;border-radius:8px;padding:14px;margin-bottom:14px}
.filters{display:grid;grid-template-columns:1.5fr repeat(3,180px);gap:10px}
input,select,textarea{border:1px solid #c6d0dc;border-radius:6px;padding:9px 10px;font-size:14px;background:#fff;box-sizing:border-box;width:100%}
textarea{min-height:76px;resize:vertical}
table{width:100%;border-collapse:collapse;background:#fff}
th,td{border-bottom:1px solid #e5eaf0;padding:10px 8px;text-align:left;vertical-align:top;font-size:13px}
th{background:#f0f4f8;color:#46596f;font-weight:700;position:sticky;top:56px;z-index:1}
.muted{color:#667789}.pill{display:inline-flex;align-items:center;border-radius:999px;padding:3px 8px;font-size:12px;background:#edf2f7;margin:0 4px 4px 0}
.pill.high{background:#ffe8e6;color:#9b1c16}.pill.mid{background:#fff4d6;color:#7b4d00}.pill.ok{background:#e1f5eb;color:#0b6b48}
.row-actions{display:flex;gap:6px;flex-wrap:wrap}.mono{font-family:ui-monospace,SFMono-Regular,Menlo,Consolas,monospace}
.task-head{display:grid;grid-template-columns:1.3fr .7fr;gap:14px}.materials{display:grid;grid-template-columns:repeat(auto-fit,minmax(320px,1fr));gap:12px}
.material{border:1px solid #dde3ea;border-radius:8px;padding:13px;background:#fff}.material h3{margin:0 0 8px;font-size:16px}
.upload-list{margin-top:8px;padding-left:18px}.small{font-size:12px}.hidden{display:none}.notice{background:#eef7ff;border:1px solid #bddcff;border-radius:8px;padding:12px}
.login{max-width:420px;margin:12vh auto;background:#fff;border:1px solid #dde3ea;border-radius:8px;padding:24px}
@media(max-width:860px){.grid{grid-template-columns:repeat(2,1fr)}.filters{grid-template-columns:1fr}.task-head{grid-template-columns:1fr}th{position:static}.top{position:static;align-items:flex-start;flex-direction:column}}
"""

LOGIN_HTML = """
<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>工作台登录</title><style>__STYLE__</style></head>
<body>
<div class="login">
  <h2 style="margin-top:0">AI预审补材料工作台</h2>
  <p class="muted">请输入后台密码。</p>
  <input id="password" type="password" placeholder="后台密码" onkeydown="if(event.key==='Enter') login()">
  <div style="margin-top:12px"><button class="btn primary" onclick="login()">登录</button></div>
  <p id="msg" class="small muted"></p>
</div>
<script>
async function login(){
  const msg=document.getElementById('msg');
  msg.textContent='正在登录...';
  const r=await fetch('/api/login',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({password:document.getElementById('password').value})});
  if(r.ok){location.href='/'; return;}
  msg.textContent='密码不正确';
}
</script>
</body></html>
"""

SUBMIT_HTML = """
<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>补充材料入口</title><style>__STYLE__</style></head>
<body>
<div class="top"><div class="brand">补充材料入口</div></div>
<div class="wrap">
  <div class="panel" style="max-width:720px;margin:0 auto 14px">
    <h2 style="margin-top:0">查询待补材料项目</h2>
    <p class="muted">请输入申报联系人手机号，系统会显示该手机号对应的待补材料项目。</p>
    <div style="display:grid;grid-template-columns:1fr 120px;gap:10px">
      <input id="phone" inputmode="tel" placeholder="联系人手机号" onkeydown="if(event.key==='Enter') lookup()">
      <button class="btn primary" onclick="lookup()">查询</button>
    </div>
    <p class="small muted">后续可在这里增加短信验证码。当前临时版请不要把入口广泛公开。</p>
  </div>
  <div id="result" style="max-width:900px;margin:0 auto"></div>
</div>
<script>
function escapeHtml(s){return String(s??'').replace(/[&<>"']/g,m=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[m]));}
async function lookup(){
  const result=document.getElementById('result');
  result.innerHTML='<div class="panel muted">正在查询...</div>';
  const r=await fetch('/api/lookup-phone',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({phone:document.getElementById('phone').value})});
  const data=await r.json().catch(()=>({error:'查询失败'}));
  if(!r.ok){result.innerHTML=`<div class="panel">${escapeHtml(data.error||'查询失败')}</div>`; return;}
  if(!data.tasks.length){result.innerHTML='<div class="panel">没有查到该手机号对应的待补材料项目。请确认手机号是否为申报联系人手机。</div>'; return;}
  result.innerHTML=data.tasks.map(t=>`<div class="panel">
    <h3 style="margin:0 0 8px">${escapeHtml(t.project_name)}</h3>
    <div class="muted">${escapeHtml(t.company)}｜编号 ${escapeHtml(t.id)}｜${escapeHtml(t.contact_phone_masked)}</div>
    <p><b>需补材料：</b>${escapeHtml(t.missing_summary)}</p>
    <p class="small muted">当前状态：${escapeHtml(t.review_status)}；已上传 ${t.upload_count} 个文件</p>
    <a class="btn primary" href="${t.upload_url}">进入上传页面</a>
  </div>`).join('');
}
</script>
</body></html>
"""


ADMIN_HTML = """
<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>AI预审补材料工作台</title><style>__STYLE__</style></head>
<body>
<div class="top"><div class="brand">AI预审补材料工作台</div><div class="nav">
<button class="btn" onclick="reload()">刷新</button>
<button class="btn primary" onclick="exportXlsx()">导出复核表</button>
<button class="btn primary" onclick="exportSms()">导出短信清单</button>
<button class="btn good" onclick="backupNow()">生成备份</button>
<button class="btn" onclick="logout()">退出</button>
</div></div>
<div class="wrap">
  <div class="grid" id="stats"></div>
  <div class="panel">
    <div class="filters">
      <input id="q" placeholder="搜索编号、项目、单位、联系人、手机" oninput="render()">
      <select id="notify" onchange="render()"><option value="">全部通知状态</option></select>
      <select id="review" onchange="render()"><option value="">全部复核状态</option></select>
      <select id="priority" onchange="render()"><option value="">全部优先级</option></select>
    </div>
  </div>
  <div class="panel small muted">当前本地版读取客服传呼工作簿中的“传呼清单_需补”和“按材料项拆分”，仅将正常传呼的需补项目纳入上传任务，多余重复项和不通过项不进入上传任务。</div>
  <table><thead><tr>
    <th style="width:70px">编号</th><th style="width:70px">优先级</th><th>项目/单位</th><th style="width:150px">联系人</th>
    <th>缺失材料</th><th style="width:170px">状态</th><th style="width:180px">操作</th>
  </tr></thead><tbody id="tbody"></tbody></table>
</div>
<script>
let TASKS=[]; const base=location.origin;
async function api(path, opts){const r=await fetch(path, opts); if(!r.ok) throw new Error(await r.text()); return await r.json();}
function uniq(arr){return [...new Set(arr.filter(Boolean))].sort();}
function fillSelect(id, values){const el=document.getElementById(id); const first=el.options[0].outerHTML; el.innerHTML=first+values.map(v=>`<option>${escapeHtml(v)}</option>`).join('');}
function escapeHtml(s){return String(s??'').replace(/[&<>"']/g,m=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[m]));}
function badge(text){let cls='pill'; if(text==='高') cls+=' high'; if(text==='中') cls+=' mid'; if(String(text).includes('通过')) cls+=' ok'; return `<span class="${cls}">${escapeHtml(text||'-')}</span>`}
async function reload(){
  const data=await api('/api/tasks'); TASKS=data.tasks;
  fillSelect('notify', uniq(TASKS.map(t=>t.notify_status)));
  fillSelect('review', uniq(TASKS.map(t=>t.review_status)));
  fillSelect('priority', uniq(TASKS.map(t=>t.priority)));
  render();
}
function render(){
  const q=document.getElementById('q').value.trim().toLowerCase();
  const nf=document.getElementById('notify').value, rf=document.getElementById('review').value, pf=document.getElementById('priority').value;
  let rows=TASKS.filter(t=>{
    const hay=[t.id,t.project_name,t.company,t.contact_name,t.contact_phone,t.missing_summary].join(' ').toLowerCase();
    return (!q||hay.includes(q)) && (!nf||t.notify_status===nf) && (!rf||t.review_status===rf) && (!pf||t.priority===pf);
  });
  const stats=[
    ['任务数', TASKS.length],
    ['待通知', TASKS.filter(t=>t.notify_status==='待通知').length],
    ['已通知', TASKS.filter(t=>t.notify_status==='已通知').length],
    ['已上传待复核', TASKS.filter(t=>t.review_status==='已上传待复核').length],
    ['复核通过', TASKS.filter(t=>t.review_status==='复核通过').length],
  ];
  document.getElementById('stats').innerHTML=stats.map(s=>`<div class="stat"><div class="n">${s[1]}</div><div class="t">${s[0]}</div></div>`).join('');
  document.getElementById('tbody').innerHTML=rows.map(t=>{
    const link=t.upload_url;
    return `<tr>
      <td class="mono">${escapeHtml(t.id)}</td>
      <td>${badge(t.priority)}</td>
      <td><b>${escapeHtml(t.project_name)}</b><br><span class="muted">${escapeHtml(t.company)}</span><br><span class="small muted">${escapeHtml(t.duplicate_flag||'')}</span></td>
      <td>${escapeHtml(t.contact_name)}<br><span class="mono">${escapeHtml(t.contact_phone)}</span></td>
      <td>${escapeHtml(t.missing_summary)}<br><span class="small muted">上传 ${t.uploads.length} 个文件</span></td>
      <td>${badge(t.notify_status)}${badge(t.review_status)}${t.admin_note?`<div class="small muted">${escapeHtml(t.admin_note)}</div>`:''}</td>
      <td><div class="row-actions">
        <button class="btn" onclick="copyText('${link}')">复制链接</button>
        <a class="btn" target="_blank" href="${link}">打开上传页</a>
        <button class="btn" onclick="setStatus('${t.id}','已通知',null)">已通知</button>
        <button class="btn good" onclick="setStatus('${t.id}',null,'复核通过')">复核通过</button>
        <button class="btn warn" onclick="setStatus('${t.id}',null,'仍需补')">仍需补</button>
      </div></td>
    </tr>`;
  }).join('');
}
async function setStatus(id, notify, review){
  await api(`/api/task/${encodeURIComponent(id)}/status`, {method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({notify_status:notify, review_status:review})});
  await reload();
}
async function copyText(text){await navigator.clipboard.writeText(text); alert('已复制链接');}
async function exportXlsx(){const r=await api('/api/export',{method:'POST'}); location.href=r.download_url;}
async function exportSms(){const r=await api('/api/export-sms',{method:'POST'}); location.href=r.download_url;}
async function backupNow(){const r=await api('/api/backup',{method:'POST'}); location.href=r.download_url;}
async function logout(){await api('/api/logout',{method:'POST'}); location.href='/login';}
reload();
</script></body></html>
"""


TASK_HTML = """
<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>补充材料提交</title><style>__STYLE__</style></head>
<body>
<div class="top"><div class="brand">补充材料提交</div><div class="nav"><a class="btn" href="/">返回工作台</a></div></div>
<div class="wrap">
  <div id="root"></div>
</div>
<script>
const TASK_ID="__TASK_ID__";
const TOKEN=new URLSearchParams(location.search).get('token') || '';
let TASK=null;
async function api(path, opts){const r=await fetch(path, opts); if(!r.ok) throw new Error(await r.text()); return await r.json();}
function escapeHtml(s){return String(s??'').replace(/[&<>"']/g,m=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[m]));}
function uploadsFor(code){return TASK.uploads.filter(u=>u.material_code===code)}
async function load(){TASK=await api(`/api/task/${encodeURIComponent(TASK_ID)}?token=${encodeURIComponent(TOKEN)}`); render();}
function render(){
  document.getElementById('root').innerHTML=`
  <div class="task-head">
    <div class="panel">
      <h2 style="margin:0 0 8px">${escapeHtml(TASK.project_name)}</h2>
      <div class="muted">${escapeHtml(TASK.company)}</div>
      <p><b>需补材料：</b>${escapeHtml(TASK.missing_summary)}</p>
      <p><b>联系人：</b>${escapeHtml(TASK.contact_name)} ${escapeHtml(TASK.contact_phone)}</p>
    </div>
    <div class="panel">
      <div><b>通知状态：</b>${escapeHtml(TASK.notify_status)}</div>
      <div><b>复核状态：</b>${escapeHtml(TASK.review_status)}</div>
      <div><b>上传文件数：</b>${TASK.uploads.length}</div>
      <label class="small muted">补充说明</label>
      <textarea id="appnote" placeholder="可填写材料说明、特殊情况">${escapeHtml(TASK.applicant_note||'')}</textarea>
      <button class="btn primary" onclick="saveNote()">保存说明</button>
    </div>
  </div>
  <div class="notice">请按下方缺失材料项分别上传。文件会自动归档到对应项目和材料项，上传后无需重复提交基础信息。</div>
  <h2>缺失材料项</h2>
  <div class="materials">${TASK.materials.map(m=>materialCard(m)).join('')}</div>
  <h2>全部已上传文件</h2>
  <div class="panel">${TASK.uploads.length?`<ul class="upload-list">${TASK.uploads.map(u=>`<li>${escapeHtml(u.time)}｜${escapeHtml(u.material_code)} ${escapeHtml(u.material_name)}｜<a href="/${encodeURI(u.path)}" target="_blank">${escapeHtml(u.filename)}</a></li>`).join('')}</ul>`:'<span class="muted">暂无上传文件</span>'}</div>
  `;
}
function materialCard(m){
  const ups=uploadsFor(m.code);
  return `<div class="material">
    <h3>${escapeHtml(m.code)} ${escapeHtml(m.name)}</h3>
    <div class="small muted">${escapeHtml(m.status)} ${escapeHtml(m.missing_type)}</div>
    <p>${escapeHtml(m.standard_fix)}</p>
    ${m.staff_note?`<p class="small"><b>审核说明：</b>${escapeHtml(m.staff_note)}</p>`:''}
    <input type="file" id="file_${escapeHtml(m.code)}" multiple>
    <button class="btn primary" onclick="uploadFiles('${escapeHtml(m.code)}')">上传到 ${escapeHtml(m.code)}</button>
    <div>${ups.length?`<ul class="upload-list">${ups.map(u=>`<li>${escapeHtml(u.time)}｜<a href="/${encodeURI(u.path)}" target="_blank">${escapeHtml(u.filename)}</a></li>`).join('')}</ul>`:'<span class="small muted">该项暂无文件</span>'}</div>
  </div>`;
}
function fileToB64(file){
  return new Promise((resolve,reject)=>{
    const reader=new FileReader();
    reader.onload=()=>resolve(String(reader.result).split(',')[1]);
    reader.onerror=reject;
    reader.readAsDataURL(file);
  });
}
async function uploadFiles(code){
  const input=document.getElementById(`file_${code}`);
  if(!input.files.length){alert('请先选择文件'); return;}
  for(const file of input.files){
    if(file.size > __MAX_UPLOAD_BYTES__){alert(`单个文件不能超过 __MAX_UPLOAD_MB__ MB：${file.name}`); return;}
    const content_base64=await fileToB64(file);
    await api('/api/upload',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({task_id:TASK_ID,token:TOKEN,material_code:code,filename:file.name,content_base64})});
  }
  alert('上传完成');
  await load();
}
async function saveNote(){
  await api(`/api/task/${encodeURIComponent(TASK_ID)}/status`,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({token:TOKEN,applicant_note:document.getElementById('appnote').value})});
  alert('已保存');
  await load();
}
load().catch(e=>document.getElementById('root').innerHTML=`<div class="panel">${escapeHtml(e.message)}</div>`);
</script></body></html>
"""


def json_bytes(value: Any) -> bytes:
    return json.dumps(value, ensure_ascii=False).encode("utf-8")


class Handler(BaseHTTPRequestHandler):
    server_version = "AIWorkbench/0.1"

    def log_message(self, fmt: str, *args: Any) -> None:
        sys.stdout.write("[%s] %s\n" % (now_text(), fmt % args))

    def send_bytes(self, content: bytes, content_type: str, status: int = 200, headers: dict[str, str] | None = None) -> None:
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(content)))
        self.send_header("Cache-Control", "no-store")
        for key, value in (headers or {}).items():
            self.send_header(key, value)
        self.end_headers()
        self.wfile.write(content)

    def send_json(self, value: Any, status: int = 200, headers: dict[str, str] | None = None) -> None:
        self.send_bytes(json_bytes(value), "application/json; charset=utf-8", status, headers)

    def redirect(self, target: str) -> None:
        self.send_response(302)
        self.send_header("Location", target)
        self.send_header("Cache-Control", "no-store")
        self.end_headers()

    def is_https(self) -> bool:
        return self.headers.get("X-Forwarded-Proto", "").lower() == "https"

    def base_url(self) -> str:
        proto = "https" if self.is_https() else "http"
        return f"{proto}://{self.headers.get('Host', f'{HOST}:{DEFAULT_PORT}')}"

    def is_admin(self) -> bool:
        return verify_session_cookie(self.headers.get("Cookie", ""))

    def require_admin(self) -> bool:
        if self.is_admin():
            return True
        self.send_json({"error": "需要后台登录"}, 401)
        return False

    def public_task(self, task: dict[str, Any]) -> dict[str, Any]:
        public = copy.deepcopy(task)
        public.pop("upload_token", None)
        return public

    def client_ip(self) -> str:
        forwarded = self.headers.get("X-Forwarded-For", "")
        if forwarded:
            return forwarded.split(",", 1)[0].strip()
        return self.client_address[0] if self.client_address else "unknown"

    def allow_lookup(self) -> bool:
        ip = self.client_ip()
        now = dt.datetime.now().timestamp()
        recent = [t for t in LOOKUP_ATTEMPTS.get(ip, []) if now - t < 300]
        if len(recent) >= 20:
            LOOKUP_ATTEMPTS[ip] = recent
            return False
        recent.append(now)
        LOOKUP_ATTEMPTS[ip] = recent
        return True

    def task_token_from_request(self, parsed) -> str:
        query = urllib.parse.parse_qs(parsed.query)
        return str((query.get("token") or [""])[0])

    def read_json_body(self) -> dict[str, Any]:
        length = int(self.headers.get("Content-Length", "0") or "0")
        if length > max_upload_bytes() * 2:
            raise ValueError("请求体过大")
        body = self.rfile.read(length)
        if not body:
            return {}
        return json.loads(body.decode("utf-8"))

    def do_GET(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        path = urllib.parse.unquote(parsed.path)
        try:
            if path == "/login":
                if self.is_admin():
                    self.redirect("/")
                    return
                page = LOGIN_HTML.replace("__STYLE__", STYLE)
                self.send_bytes(page.encode("utf-8"), "text/html; charset=utf-8")
            elif path == "/submit":
                page = SUBMIT_HTML.replace("__STYLE__", STYLE)
                self.send_bytes(page.encode("utf-8"), "text/html; charset=utf-8")
            elif path == "/":
                if not self.is_admin():
                    self.redirect("/login")
                    return
                page = ADMIN_HTML.replace("__STYLE__", STYLE)
                self.send_bytes(page.encode("utf-8"), "text/html; charset=utf-8")
            elif path.startswith("/task/"):
                task_id = path.split("/", 2)[2]
                task = STORE.merged_task(task_id)
                if not task:
                    self.send_json({"error": "任务不存在"}, 404)
                    return
                token = self.task_token_from_request(parsed)
                if not self.is_admin() and not STORE.valid_upload_token(task_id, token):
                    self.send_json({"error": "上传链接无效或已被截断，请使用客服发送的完整链接。"}, 403)
                    return
                page = (
                    TASK_HTML.replace("__STYLE__", STYLE)
                    .replace("__TASK_ID__", html.escape(task_id, quote=True))
                    .replace("__MAX_UPLOAD_BYTES__", str(max_upload_bytes()))
                    .replace("__MAX_UPLOAD_MB__", str(max_upload_mb()))
                )
                self.send_bytes(page.encode("utf-8"), "text/html; charset=utf-8")
            elif path == "/api/tasks":
                if not self.require_admin():
                    return
                tasks = STORE.all_tasks()
                for task in tasks:
                    task["upload_url"] = STORE.upload_url(task["id"], self.base_url())
                    task.pop("upload_token", None)
                self.send_json({"tasks": tasks})
            elif path.startswith("/api/task/"):
                task_id = path.split("/", 3)[3]
                task = STORE.merged_task(task_id)
                if not task:
                    self.send_json({"error": "任务不存在"}, 404)
                    return
                token = self.task_token_from_request(parsed)
                if self.is_admin():
                    self.send_json(task)
                elif STORE.valid_upload_token(task_id, token):
                    self.send_json(self.public_task(task))
                else:
                    self.send_json({"error": "上传链接无效或已被截断，请使用客服发送的完整链接。"}, 403)
            elif path.startswith("/补材料上传归档/") or path.startswith("/导出/") or path.startswith("/备份/"):
                if not self.require_admin():
                    return
                file_path = (BASE_DIR / path.lstrip("/")).resolve()
                if BASE_DIR not in file_path.parents and file_path != BASE_DIR:
                    self.send_json({"error": "非法路径"}, 403)
                    return
                if not file_path.exists() or not file_path.is_file():
                    self.send_json({"error": "文件不存在"}, 404)
                    return
                ctype = mimetypes.guess_type(file_path.name)[0] or "application/octet-stream"
                self.send_bytes(file_path.read_bytes(), ctype, headers={"Content-Disposition": f"inline; filename*=UTF-8''{urllib.parse.quote(file_path.name)}"})
            else:
                self.send_json({"error": "not found"}, 404)
        except Exception as exc:
            self.send_json({"error": str(exc)}, 500)

    def do_POST(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        path = urllib.parse.unquote(parsed.path)
        try:
            body = self.read_json_body()
            if path == "/api/login":
                configured_password = admin_password()
                if not configured_password:
                    self.send_json({"error": "未配置后台密码"}, 500)
                    return
                if hmac.compare_digest(str(body.get("password", "")), configured_password):
                    self.send_json({"ok": True}, headers={"Set-Cookie": make_session_cookie(self.is_https())})
                else:
                    self.send_json({"error": "密码不正确"}, 401)
            elif path == "/api/logout":
                self.send_json({"ok": True}, headers={"Set-Cookie": clear_session_cookie()})
            elif path == "/api/lookup-phone":
                if not self.allow_lookup():
                    self.send_json({"error": "查询过于频繁，请稍后再试。"}, 429)
                    return
                results = STORE.lookup_by_phone(str(body.get("phone", "")), self.base_url())
                self.send_json({"ok": True, "tasks": results})
            elif path == "/api/upload":
                task_id = str(body.get("task_id", ""))
                token = str(body.get("token", ""))
                if not self.is_admin() and not STORE.valid_upload_token(task_id, token):
                    self.send_json({"error": "上传链接无效或已被截断，请使用客服发送的完整链接。"}, 403)
                    return
                record = STORE.add_upload(
                    task_id,
                    str(body.get("material_code", "")),
                    str(body.get("filename", "")),
                    str(body.get("content_base64", "")),
                )
                self.send_json({"ok": True, "upload": record})
            elif path.startswith("/api/task/") and path.endswith("/status"):
                task_id = path.split("/", 3)[3].rsplit("/", 1)[0]
                if self.is_admin():
                    allowed_updates = body
                elif STORE.valid_upload_token(task_id, str(body.get("token", ""))):
                    allowed_updates = {"applicant_note": body.get("applicant_note", "")}
                else:
                    self.send_json({"error": "上传链接无效或已被截断，请使用客服发送的完整链接。"}, 403)
                    return
                task = STORE.update_status(task_id, allowed_updates)
                if not task:
                    self.send_json({"error": "任务不存在"}, 404)
                    return
                self.send_json({"ok": True, "task": task})
            elif path == "/api/export":
                if not self.require_admin():
                    return
                base_url = self.base_url()
                output = STORE.export_xlsx(base_url)
                self.send_json({"ok": True, "download_url": "/" + output.relative_to(BASE_DIR).as_posix(), "path": str(output)})
            elif path == "/api/export-sms":
                if not self.require_admin():
                    return
                output = STORE.export_sms_xlsx(self.base_url())
                self.send_json({"ok": True, "download_url": "/" + output.relative_to(BASE_DIR).as_posix(), "path": str(output)})
            elif path == "/api/backup":
                if not self.require_admin():
                    return
                output = STORE.create_backup()
                self.send_json({"ok": True, "download_url": "/" + output.relative_to(BASE_DIR).as_posix(), "path": str(output)})
            else:
                self.send_json({"error": "not found"}, 404)
        except Exception as exc:
            self.send_json({"error": str(exc)}, 500)


def find_port(start: int) -> int:
    for port in range(start, start + 100):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
            sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            try:
                sock.bind((HOST, port))
            except OSError:
                continue
            return port
    raise RuntimeError("没有找到可用端口")


def main() -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    EXPORT_DIR.mkdir(parents=True, exist_ok=True)
    port = find_port(int(os.environ.get("PORT", DEFAULT_PORT)))
    server = ThreadingHTTPServer((HOST, port), Handler)
    display_host = "127.0.0.1" if HOST in ("0.0.0.0", "") else HOST
    print(f"AI预审补材料工作台已启动： http://{display_host}:{port}")
    if HOST == "0.0.0.0":
        print("局域网模式已开启：同一Wi-Fi设备可用本机IP访问。")
    print(f"源表：{source_workbook_path()}")
    print(f"上传归档：{UPLOAD_DIR}")
    print("按 Ctrl+C 停止服务。")
    server.serve_forever()


if __name__ == "__main__":
    main()
