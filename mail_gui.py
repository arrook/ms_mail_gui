"""
Microsoft 邮箱客户端（Tkinter · Microsoft Graph）
────────────────────────────────────────────────────────────────────────────
【功能概述】
    一个轻量桌面邮件查看器：左右两栏布局——左侧账户列表（可切换 / 重命名），
    右侧内容页承载凭证、邮件列表与详情；分页拉取 /me/messages（或指定文件夹）、
    列表无限滚动、点击查看详情。
    所有文本（列表字段、详情头、正文、链接、HTML 源码）均可选中复制；
    正文三个标签页自带查找栏（⌘F / Ctrl+F）。

    启动时读取本地缓存；切换账户后自动拉取邮件，切换文件夹时先读缓存；
    也可点击「拉取邮件」手动刷新。详情优先取缓存，缓存缺失才请求。

【目录结构】
    mail_gui.py                 本程序（单文件）
    assets/icons/*.png          Lucide 图标（ISC，见 LICENSE-lucide.txt）
    requirements.txt            运行依赖
    README.md                   使用 / 打包说明

【本地数据】
    ~/.ms_mail_gui/accounts.json               账户列表（v2）
    ~/.ms_mail_gui/settings.json               当前账户与偏好设置
    ~/.ms_mail_gui/cache/<id>-<folder>.json    每个账户 / 文件夹的列表与详情缓存

【与 mail.py 的关系】
    复用 mail.py 的 OAuth / Graph 思路：
        refreshMsToken   -> GraphMailClient.ensure_access_token()
        getMailList      -> GraphMailClient.list_messages()（$top + $skip 分页）
        getMailDetail    -> GraphMailClient.get_message()
    去掉了 magic-link / Claude 相关逻辑，只保留邮箱侧查询。

【分页说明】
    Microsoft Graph 没有 page 参数：page（从 1 开始）映射为
        $skip = (page - 1) * page_size，$top = page_size
    滚动到底部时 page += 1 自动加载下一页；返回不足一页或缺少
    @odata.nextLink 时视为加载完毕。

【账户与缓存】
    * 账户 ID = md5(首次创建时的 client_id + refresh_token)（小写 32 位），
      创建后固定不变；refresh_token 轮换只更新令牌，不迁移缓存文件。
    * 支持从 txt 批量导入：email----password----client_id----refresh_token；
      同邮箱 / 同凭证按设置合并更新或跳过。
    * 支持把 .txt 账户文件直接拖入窗口导入（依赖 tkinterdnd2，缺失时自动禁用）。
    * 左侧账户栏支持 ID / 名称 / 邮箱 / Client ID / Refresh Token 搜索、
      悬浮基本信息、右键备注与 7 种颜色标记、拖拽 / Ctrl / Shift 多选与批量删除。
    * 详情请求成功后，可用 toRecipients[0].address 自动补全账户邮箱；
      默认只替换默认名，保留邮箱中的大写字母，可在「设置」中调整。
    * 首次拉取成功后自动创建账户，失败不会留下账户。
    * 启动时读取本地缓存；切换账户后自动拉取邮件，切换文件夹时先读缓存；
      详情优先读缓存，缺失才请求；也可点击「拉取邮件」手动刷新。

【分层结构（低依赖 → 高依赖）】
    ① 常量与配置        CLIENT_ID_DEFAULT / PAGE_SIZE / FOLDER_CHOICES / 配色
    ② 本地存储          AccountStore / 原子写入 / 旧文件清理
    ③ 网络层            GraphError / GraphMailClient（OAuth + Graph）
    ④ 文本处理层        format_* / html_to_text / extract_body
    ⑤ 控件辅助层        copy_text / set_text / FindBar / load_icons / 右键菜单
    ⑥ 视图层            MailApp（Tkinter 主窗口）
    ⑦ 入口              main()

【线程模型】
    网络请求全部在 daemon 线程执行，结果通过 self.after(0, ...) 回到主线程
    更新 UI；列表 / 详情各有一个 generation 计数器，用于丢弃过期响应。

【打包（后续执行）】
    macOS / Linux:
        pyinstaller --noconfirm --clean --windowed --name MSMailClient \
            --icon assets/icons/app.icns \
            --collect-all curl_cffi \
            --add-data "assets/icons:assets/icons" mail_gui.py
    Windows:
        pyinstaller --noconfirm --clean --windowed --name MSMailClient ^
            --icon assets\icons\app.ico ^
            --collect-all curl_cffi ^
            --add-data "assets\icons;assets\icons" mail_gui.py
    * curl_cffi 内含 libcurl 二进制，必须 --collect-all curl_cffi；
    * 图标目录必须随包携带（--add-data），代码按 sys._MEIPASS 解析；
    * tkinter / bs4 为纯 Python 依赖，一般无需额外参数。
────────────────────────────────────────────────────────────────────────────
"""

from __future__ import annotations

import hashlib
import json
import os
import platform
import re
import subprocess
import sys
import threading
import tkinter as tk
from datetime import datetime, timedelta, timezone
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk
from typing import Any, Callable
from urllib.parse import quote

from bs4 import BeautifulSoup
from curl_cffi import Response, requests

# 可选依赖：文件拖入导入需要 tkinterdnd2；缺失时静默退化，不影响其他功能
try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except Exception:
    DND_FILES = None
    TkinterDnD = None

# ================================================================
# ① 常量与配置
# ================================================================

CLIENT_ID_DEFAULT = f"9e5f94bc-e8a4-4e73-b8be-63364c29d753"
TOKEN_ENDPOINT = f"https://login.microsoftonline.com/common/oauth2/v2.0/token"
GRAPH_ROOT = f"https://graph.microsoft.com/v1.0"

REQUEST_TIMEOUT = 30
TOKEN_REFRESH_MARGIN = timedelta(seconds=120)

PAGE_SIZE_CHOICES = (1, 2, 5, 10, 20, 50, 100)
DEFAULT_PAGE_SIZE = 5

# 文件夹名（展示） -> Graph well-known name；None 表示 /me/messages 全邮箱
FOLDER_CHOICES: tuple[tuple[str, str | None], ...] = (
    ("全部邮件", None),
    ("收件箱", "inbox"),
    ("垃圾邮件", "junkemail"),
    ("已删除", "deleteditems"),
    ("已发送", "sentitems"),
)
FOLDER_LOOKUP: dict[str, str | None] = {label: folder for label, folder in FOLDER_CHOICES}

ACCOUNT_EMPTY_HINT = f"暂无账户\n填写凭证后点击「拉取邮件」\n或将 .txt 账户文件拖入窗口"

# ---- 本地数据（测试版：旧配置直接删除，不做迁移）----
DATA_DIR = Path.home() / f".ms_mail_gui"
ACCOUNTS_PATH = DATA_DIR / f"accounts.json"
SETTINGS_PATH = DATA_DIR / f"settings.json"
CACHE_DIR = DATA_DIR / f"cache"

EMAIL_PATTERN = re.compile(rf"^[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{{2,}}$")
CLIENT_ID_PATTERN = re.compile(
    rf"^[0-9a-fA-F]{{8}}-(?:[0-9a-fA-F]{{4}}-){{3}}[0-9a-fA-F]{{12}}$")

COLOR_CHOICES: tuple[tuple[str, str, str], ...] = (
    (f"red", f"红色", f"#d64545"),
    (f"orange", f"橙色", f"#e08a1e"),
    (f"yellow", f"黄色", f"#c9a227"),
    (f"green", f"绿色", f"#3a9d5d"),
    (f"blue", f"蓝色", f"#1d5bd8"),
    (f"purple", f"紫色", f"#7c4dbe"),
    (f"gray", f"灰色", f"#6b7280"),
)
COLOR_LOOKUP: dict[str, tuple[str, str]] = {
    key: (label, hex_value) for key, label, hex_value in COLOR_CHOICES
}

DEFAULT_PREFS: dict[str, Any] = {
    "auto_name": f"default_only",       # default_only | never
    "preserve_email_case": True,
    "import_conflicts": f"merge",       # merge | skip
    "page_size": DEFAULT_PAGE_SIZE,
    "show_token": False,
}


LIST_SELECT = f"id,subject,sender,receivedDateTime,bodyPreview,isRead,parentFolderId,hasAttachments"
DETAIL_SELECT = (
    f"id,subject,sender,from,toRecipients,ccRecipients,receivedDateTime,body,bodyPreview,"
    f"isRead,parentFolderId,internetMessageId,hasAttachments,webLink"
)

# ---- 外观 ----
IS_DARWIN = platform.system() == f"Darwin"
UI_FONT = f"Helvetica Neue" if IS_DARWIN else f"Segoe UI"
MONO_FONT = f"Menlo" if IS_DARWIN else f"Consolas"
BASE_FONT_SIZE = 12

BG = f"#e7eaef"
SURFACE = f"#ffffff"
SURFACE_ALT = f"#eff2f6"
BORDER = f"#ccd3dd"
TEXT = f"#161a20"
MUTED = f"#4d5663"
ACCENT = f"#1d5bd8"
ACCENT_ACTIVE = f"#1749b0"
ACCENT_SOFT = f"#dbe7ff"
DANGER = f"#a61b12"
FIND_HIT = f"#fff0a8"
FIND_ACTIVE = f"#ffcc4d"

# 打包资源（PyInstaller 由 --add-data 放入 sys._MEIPASS/assets/icons）
APP_DIR = Path(__file__).resolve().parent
ICON_NAMES = (
    f"refresh", f"search", f"search-muted", f"copy", f"code",
    f"mail", f"up", f"down", f"close", f"app",
)


# ================================================================
# ② 本地存储（账户 / 邮件缓存）
# ================================================================

def now_iso() -> str:
    return datetime.now(timezone.utc).isoformat(timespec=f"seconds")


def account_md5(client_id: str, refresh_token: str) -> str:
    """账户占位 ID：md5(client_id + refresh_token)，小写 32 位十六进制。"""
    return hashlib.md5(f"{client_id}{refresh_token}".encode(f"utf-8")).hexdigest()


def is_email(value: str | None) -> bool:
    return bool(value and EMAIL_PATTERN.fullmatch(value.strip()))


def prefer_email_case(
    existing: str, incoming: str, *, preserve: bool = True
) -> str:
    """同一邮箱忽略大小写相同时，优先保留含大写字母的写法。"""
    existing = existing.strip()
    incoming = incoming.strip()
    if not existing:
        return incoming
    if not incoming:
        return existing
    if existing.casefold() != incoming.casefold():
        return existing
    if not preserve:
        return incoming
    if any(ch.isupper() for ch in existing):
        return existing
    if any(ch.isupper() for ch in incoming):
        return incoming
    return existing


def read_text_file(path: Path) -> str:
    """导入文件解码：优先 UTF-8 BOM，其次 GBK，最后宽松 UTF-8。"""
    for encoding in (f"utf-8-sig", f"gbk", f"utf-8"):
        try:
            return path.read_text(encoding=encoding)
        except UnicodeDecodeError:
            continue
        except OSError:
            return f""
    try:
        return path.read_text(encoding=f"utf-8", errors=f"replace")
    except OSError:
        return f""


def read_json_file(path: Path) -> Any:
    try:
        return json.loads(path.read_text(encoding=f"utf-8"))
    except (OSError, ValueError):
        return None


def write_json_file(path: Path, payload: Any) -> bool:
    """原子写入 JSON：目录 0700、文件 0600。"""
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        try:
            os.chmod(path.parent, 0o700)
        except OSError:
            pass
        temp = path.with_name(f"{path.name}.tmp")
        temp.write_text(
            json.dumps(payload, ensure_ascii=False, indent=2), encoding=f"utf-8")
        try:
            os.chmod(temp, 0o600)
        except OSError:
            pass
        temp.replace(path)
        return True
    except OSError:
        return False


class AccountStore:
    """账户、偏好与邮件缓存的本地存储（version 2）。

    accounts.json:
        {"version": 2, "accounts": [
            {"id", "name", "email", "client_id", "refresh_token", "password",
             "note", "color", "source", "created_at", "updated_at"}]}
    settings.json:
        {"version": 1, "current": "<id>", "prefs": {...}}
    cache/<id>-<folder>.json:
        {"version": 1, "updated_at", "mails": [...], "details": {...}}
    """

    def __init__(
        self,
        accounts_path: Path | None = None,
        settings_path: Path | None = None,
        cache_dir: Path | None = None,
    ) -> None:
        self.accounts_path = accounts_path or ACCOUNTS_PATH
        self.settings_path = settings_path or SETTINGS_PATH
        self.cache_dir = cache_dir or CACHE_DIR
        self.data = {"version": 2, "accounts": self._load_accounts()}
        self.settings = self._load_settings()
        self._ensure_current()

    def _load_accounts(self) -> list[dict[str, Any]]:
        payload = read_json_file(self.accounts_path)
        if not isinstance(payload, dict) or payload.get("version") != 2:
            return []
        raw_accounts = payload.get("accounts")
        if not isinstance(raw_accounts, list):
            return []
        accounts: list[dict[str, Any]] = []
        seen: set[str] = set()
        for item in raw_accounts:
            if not isinstance(item, dict):
                continue
            account_id = str(item.get("id") or f"").strip()
            client_id = str(item.get("client_id") or f"").strip()
            refresh_token = str(item.get("refresh_token") or f"").strip()
            if not account_id or account_id in seen or not client_id or not refresh_token:
                continue
            seen.add(account_id)
            email = str(item.get("email") or f"").strip()
            name = str(item.get("name") or f"").strip() or email or account_id[:8]
            color = str(item.get("color") or f"")
            source = str(item.get("source") or f"manual")
            accounts.append({
                "id": account_id,
                "name": name,
                "email": email,
                "client_id": client_id,
                "refresh_token": refresh_token,
                "password": str(item.get("password") or f""),
                "note": str(item.get("note") or f""),
                "color": color if color in COLOR_LOOKUP else f"",
                "source": source if source in ("manual", "import") else f"manual",
                "created_at": str(item.get("created_at") or f""),
                "updated_at": str(item.get("updated_at") or f""),
            })
        return accounts

    def _load_settings(self) -> dict[str, Any]:
        payload = read_json_file(self.settings_path)
        prefs = dict(DEFAULT_PREFS)
        current = None
        if isinstance(payload, dict):
            if isinstance(payload.get("current"), str):
                current = payload["current"]
            raw_prefs = payload.get("prefs")
            if isinstance(raw_prefs, dict):
                if raw_prefs.get("auto_name") in ("default_only", "never"):
                    prefs["auto_name"] = raw_prefs["auto_name"]
                if isinstance(raw_prefs.get("preserve_email_case"), bool):
                    prefs["preserve_email_case"] = raw_prefs["preserve_email_case"]
                if isinstance(raw_prefs.get("show_token"), bool):
                    prefs["show_token"] = raw_prefs["show_token"]
                if raw_prefs.get("import_conflicts") in ("merge", "skip"):
                    prefs["import_conflicts"] = raw_prefs["import_conflicts"]
                page_size = raw_prefs.get("page_size")
                if isinstance(page_size, int) and not isinstance(page_size, bool):
                    if page_size in PAGE_SIZE_CHOICES:
                        prefs["page_size"] = page_size
        return {"version": 1, "current": current, "prefs": prefs}

    def _ensure_current(self) -> None:
        account_ids = {account["id"] for account in self.accounts}
        if self.settings.get("current") not in account_ids:
            self.settings["current"] = self.accounts[0]["id"] if self.accounts else None

    # ---- 基础属性 / 保存 ----

    @property
    def accounts(self) -> list[dict[str, Any]]:
        return self.data["accounts"]

    @property
    def prefs(self) -> dict[str, Any]:
        return self.settings["prefs"]

    def save_accounts(self) -> bool:
        return write_json_file(self.accounts_path, self.data)

    def save_settings(self) -> bool:
        return write_json_file(self.settings_path, self.settings)

    def save_all(self) -> bool:
        return self.save_accounts() and self.save_settings()

    def update_pref(self, key: str, value: Any) -> None:
        if key not in DEFAULT_PREFS:
            return
        self.prefs[key] = value
        self.save_settings()

    def get(self, account_id: str | None) -> dict[str, Any] | None:
        if not account_id:
            return None
        for account in self.accounts:
            if account["id"] == account_id:
                return account
        return None

    def current(self) -> dict[str, Any] | None:
        return self.get(self.settings.get("current"))

    def set_current(self, account_id: str | None) -> None:
        self.settings["current"] = account_id
        self.save_settings()

    def find_by_email(self, email: str) -> dict[str, Any] | None:
        target = email.strip().casefold()
        if not target:
            return None
        for account in self.accounts:
            candidate = str(account.get("email") or f"").strip()
            if not candidate and is_email(account.get("name")):
                candidate = str(account.get("name") or f"")
            if candidate and candidate.casefold() == target:
                return account
        return None

    def find_by_credentials(
        self, client_id: str, refresh_token: str
    ) -> dict[str, Any] | None:
        for account in self.accounts:
            if account["client_id"] == client_id and account["refresh_token"] == refresh_token:
                return account
        return None

    def _name_replaceable(self, account: dict[str, Any], old_email: str) -> bool:
        """名称仍是默认哈希 / 旧邮箱时，才允许被邮箱自动替换。"""
        name = str(account.get("name") or f"").strip()
        if not name or name == account["id"][:8]:
            return True
        if old_email and name.casefold() == old_email.casefold():
            return True
        if not account.get("email") and is_email(name):
            return True
        return False

    def upsert_account(
        self,
        *,
        client_id: str,
        refresh_token: str,
        email: str = f"",
        password: str = f"",
        name: str = f"",
        source: str = f"manual",
        merge: bool = True,
        persist: bool = True,
    ) -> tuple[dict[str, Any], str]:
        """按 email → client_id+token → id 顺序匹配；返回 (账户, added/updated/skipped)。"""
        client_id = client_id.strip()
        refresh_token = refresh_token.strip()
        email = email.strip()
        password = password.strip()
        name = name.strip()
        if not client_id or not refresh_token:
            raise ValueError(f"client_id / refresh_token 不能为空")

        existing = self.find_by_email(email) if email else None
        if existing is None:
            existing = self.find_by_credentials(client_id, refresh_token)
        if existing is None:
            existing = self.get(account_md5(client_id, refresh_token))

        if existing is not None:
            if not merge:
                return existing, f"skipped"
            old_email = str(existing.get("email") or f"")
            changed = False
            if existing["client_id"] != client_id:
                existing["client_id"] = client_id
                changed = True
            if existing["refresh_token"] != refresh_token:
                existing["refresh_token"] = refresh_token
                changed = True
            if password and existing.get("password") != password:
                existing["password"] = password
                changed = True
            effective_email = old_email
            if email:
                if not old_email:
                    existing["email"] = email
                    effective_email = email
                    changed = True
                elif old_email.casefold() == email.casefold():
                    preferred = prefer_email_case(
                        old_email, email,
                        preserve=bool(self.prefs["preserve_email_case"]))
                    if preferred != old_email:
                        existing["email"] = preferred
                        changed = True
                    effective_email = str(existing["email"])
            if effective_email and self._name_replaceable(existing, old_email):
                if existing["name"] != effective_email:
                    existing["name"] = effective_email
                    changed = True
            if changed:
                existing["updated_at"] = now_iso()
                if persist:
                    self.save_accounts()
            return existing, f"updated"

        new_id = account_md5(client_id, refresh_token)
        account = {
            "id": new_id,
            "name": name or email or new_id[:8],
            "email": email,
            "client_id": client_id,
            "refresh_token": refresh_token,
            "password": password,
            "note": f"",
            "color": f"",
            "source": source if source in ("manual", "import") else f"manual",
            "created_at": now_iso(),
            "updated_at": now_iso(),
        }
        self.accounts.append(account)
        if persist:
            self.save_accounts()
        return account, f"added"

    def update_token(self, account_id: str, refresh_token: str) -> dict[str, Any] | None:
        """token 轮换只更新 token，账户 ID 与缓存文件名保持不变。"""
        account = self.get(account_id)
        token = refresh_token.strip()
        if account is None or not token:
            return None
        if account["refresh_token"] != token:
            account["refresh_token"] = token
            account["updated_at"] = now_iso()
            self.save_accounts()
        return account

    def update_email_from_recipient(
        self, account_id: str, address: str
    ) -> tuple[bool, str]:
        """详情收件人地址 -> 账户 email / name；默认只替换默认名，保留大写。"""
        account = self.get(account_id)
        address = address.strip()
        if account is None or not is_email(address):
            return False, f""

        old_email = str(account.get("email") or f"").strip()
        preserve = bool(self.prefs.get("preserve_email_case", True))
        if not old_email:
            effective = address
            account["email"] = effective
        elif old_email.casefold() == address.casefold():
            effective = prefer_email_case(old_email, address, preserve=preserve)
            if effective != old_email:
                account["email"] = effective
        else:
            return False, f"详情收件人地址与账户邮箱不一致，已保留原邮箱"

        changed = effective != old_email or not old_email
        if self.prefs.get("auto_name") != "never" and self._name_replaceable(account, old_email):
            if account.get("name") != effective:
                account["name"] = effective
                changed = True
        if changed:
            account["updated_at"] = now_iso()
            self.save_accounts()
        return changed, f""

    def rename(self, account_id: str, name: str) -> bool:
        account = self.get(account_id)
        cleaned = name.strip()
        if account is None or not cleaned:
            return False
        account["name"] = cleaned[:80]
        account["updated_at"] = now_iso()
        return self.save_accounts()

    def set_note(self, account_id: str, note: str) -> bool:
        account = self.get(account_id)
        if account is None:
            return False
        account["note"] = note.strip()
        account["updated_at"] = now_iso()
        return self.save_accounts()

    def set_color(self, account_id: str, color: str) -> bool:
        account = self.get(account_id)
        if account is None or (color and color not in COLOR_LOOKUP):
            return False
        account["color"] = color
        account["updated_at"] = now_iso()
        return self.save_accounts()

    def delete_accounts(self, account_ids: set[str] | list[str]) -> list[dict[str, Any]]:
        targets = set(account_ids)
        if not targets:
            return []
        removed = [a for a in self.accounts if a["id"] in targets]
        if not removed:
            return []
        self.data["accounts"] = [a for a in self.accounts if a["id"] not in targets]
        for account in removed:
            self._delete_cache(account["id"])
        if self.settings.get("current") in targets:
            self.settings["current"] = self.accounts[0]["id"] if self.accounts else None
        self.save_all()
        return removed

    # ---- 邮件缓存 ----

    def cache_path(self, account_id: str, folder: str | None = None) -> Path:
        key = folder or f"all"
        return self.cache_dir / f"{account_id}-{key}.json"

    def load_cache(self, account_id: str, folder: str | None = None) -> dict[str, Any]:
        payload = read_json_file(self.cache_path(account_id, folder))
        if not isinstance(payload, dict):
            payload = {}
        raw_mails = payload.get("mails")
        details = payload.get("details")
        return {
            "version": 1,
            "updated_at": str(payload.get("updated_at") or f""),
            "mails": [
                item for item in raw_mails
                if isinstance(item, dict) and item.get("id")
            ] if isinstance(raw_mails, list) else [],
            "details": details if isinstance(details, dict) else {},
        }

    def save_cache(
        self,
        account_id: str,
        folder: str | None,
        mails: list[dict[str, Any]],
        details: dict[str, Any],
    ) -> bool:
        payload = {
            "version": 1,
            "account_id": account_id,
            "folder": folder or f"all",
            "updated_at": now_iso(),
            "mails": mails,
            "details": details,
        }
        return write_json_file(self.cache_path(account_id, folder), payload)

    def _delete_cache(self, account_id: str) -> None:
        try:
            paths = list(self.cache_dir.glob(f"{account_id}-*.json"))
            legacy = self.cache_dir / f"{account_id}.json"
            if legacy.exists():
                paths.append(legacy)
        except OSError:
            return
        for path in paths:
            try:
                path.unlink(missing_ok=True)
            except OSError:
                pass

    def clear_cache(self, account_id: str) -> None:
        self._delete_cache(account_id)


# ================================================================
# ③ 网络层（OAuth + Microsoft Graph）
# ================================================================

class GraphError(RuntimeError):
    """OAuth / Microsoft Graph 调用失败（消息可直接展示给用户）。"""


def _parse_response(resp: Response) -> dict[str, Any]:
    """把 Response 解析为 dict，HTTP 错误统一抛 GraphError。"""
    try:
        payload = resp.json()
    except Exception:
        snippet = (resp.text or f"")[:300]
        raise GraphError(f"HTTP {resp.status_code} 返回非 JSON 内容：{snippet}") from None

    if resp.status_code >= 400:
        if isinstance(payload, dict) and isinstance(payload.get("error"), dict):
            error = payload["error"]
            code = str(error.get("code") or f"unknown")
            message = str(error.get("message") or f"")
            raise GraphError(f"HTTP {resp.status_code} · {code}：{message}")
        detail = f""
        if isinstance(payload, dict):
            detail = str(payload.get("error_description") or payload.get("error") or f"")
        raise GraphError(f"HTTP {resp.status_code}：{detail}")

    if not isinstance(payload, dict):
        raise GraphError(f"HTTP {resp.status_code} 响应结构异常")
    return payload


class GraphMailClient:
    """Microsoft Graph 邮件客户端（同步调用；内置锁，可跨线程共用）。"""

    def __init__(self, client_id: str, refresh_token: str) -> None:
        self.client_id = client_id.strip()
        self.refresh_token = refresh_token.strip()
        self.session = requests.Session(impersonate=f"chrome120")
        self.access_token: str | None = None
        self.expires_at = datetime.min.replace(tzinfo=timezone.utc)
        self._request_lock = threading.Lock()
        self._token_lock = threading.Lock()

    # ---- OAuth ----

    def ensure_access_token(self) -> str:
        """返回可用 access token；过期（含 120s 余量）则刷新。"""
        with self._token_lock:
            now = datetime.now(timezone.utc)
            if self.access_token and now < self.expires_at - TOKEN_REFRESH_MARGIN:
                return self.access_token
            return self._refresh_access_token()

    def _refresh_access_token(self) -> str:
        headers = {
            "Content-Type": f"application/x-www-form-urlencoded",
            "Accept": f"*/*",
        }
        data = {
            "client_id": self.client_id,
            "refresh_token": self.refresh_token,
            "grant_type": f"refresh_token",
            "scope": f"https://graph.microsoft.com/.default",
        }
        payload = self._request_json(f"POST", TOKEN_ENDPOINT, headers=headers, data=data)
        if "access_token" not in payload:
            dump = json.dumps(payload, ensure_ascii=False)[:300]
            raise GraphError(f"刷新 access token 失败：{dump}")

        self.access_token = str(payload["access_token"])
        expires_in = int(payload.get("expires_in") or 3600)
        self.expires_at = datetime.now(timezone.utc) + timedelta(seconds=expires_in)

        rotated = payload.get("refresh_token")
        if isinstance(rotated, str) and rotated:
            # 微软会轮换 refresh_token，后续刷新必须用最新值
            self.refresh_token = rotated
        return self.access_token

    # ---- HTTP ----

    def _request_json(self, method: str, url: str, **kwargs: Any) -> dict[str, Any]:
        with self._request_lock:
            resp = self.session.request(method, url, timeout=REQUEST_TIMEOUT, **kwargs)
        return _parse_response(resp)

    def _auth_headers(self, prefer: str | None = None) -> dict[str, str]:
        headers = {
            "Authorization": f"Bearer {self.ensure_access_token()}",
            "Accept": f"application/json",
        }
        if prefer:
            headers["Prefer"] = prefer
        return headers

    # ---- 业务 ----

    def list_messages(
        self, *, page: int, page_size: int, folder: str | None
    ) -> dict[str, Any]:
        """按 page / page_size 拉取一页邮件（page 从 1 开始）。

        Graph 无 page 概念：$skip = (page - 1) * page_size，$top = page_size。
        """
        offset = max(page - 1, 0) * page_size
        endpoint = (
            f"{GRAPH_ROOT}/me/messages"
            if folder is None
            else f"{GRAPH_ROOT}/me/mailFolders/{quote(folder, safe='')}/messages"
        )
        headers = self._auth_headers()
        params = {
            "$select": LIST_SELECT,
            "$orderby": f"receivedDateTime desc",
            "$top": page_size,
            "$skip": offset,
        }
        return self._request_json(f"GET", endpoint, headers=headers, params=params)

    def get_message(self, mail_id: str) -> dict[str, Any]:
        """拉取单封邮件详情（正文按 HTML 返回）。"""
        headers = self._auth_headers(prefer=f'outlook.body-content-type="html"')
        params = {"$select": DETAIL_SELECT}
        endpoint = f"{GRAPH_ROOT}/me/messages/{quote(mail_id, safe='')}"
        return self._request_json(f"GET", endpoint, headers=headers, params=params)

    def get_folder_name(self, folder_id: str) -> str:
        """把 parentFolderId 解析为可读的文件夹名。"""
        headers = self._auth_headers()
        params = {"$select": f"id,displayName"}
        endpoint = f"{GRAPH_ROOT}/me/mailFolders/{quote(folder_id, safe='')}"
        payload = self._request_json(f"GET", endpoint, headers=headers, params=params)
        return str(payload.get("displayName") or f"")


# ================================================================
# ④ 文本处理层（纯函数）
# ================================================================

def _mail_time_key(item: dict[str, Any]) -> float:
    """列表排序键：receivedDateTime -> 时间戳；无效值排在最后。"""
    value = item.get("receivedDateTime")
    if not isinstance(value, str):
        return 0.0
    try:
        return datetime.fromisoformat(value).timestamp()
    except ValueError:
        return 0.0


def format_received(value: str | None) -> str:
    """ISO8601 -> 本地时间 'YYYY-MM-DD HH:MM'。"""
    if not value:
        return f"—"
    try:
        moment = datetime.fromisoformat(value)
    except ValueError:
        return value
    if moment.tzinfo is None:
        moment = moment.replace(tzinfo=timezone.utc)
    return moment.astimezone().strftime(f"%Y-%m-%d %H:%M")


def format_list_time(value: str | None) -> str:
    """列表用紧凑时间：今天只显示 HH:MM，今年显示 MM-DD HH:MM。"""
    if not value:
        return f"—"
    try:
        moment = datetime.fromisoformat(value)
    except ValueError:
        return value
    if moment.tzinfo is None:
        moment = moment.replace(tzinfo=timezone.utc)
    local = moment.astimezone()
    now = datetime.now().astimezone()
    if local.date() == now.date():
        return local.strftime(f"%H:%M")
    if local.year == now.year:
        return local.strftime(f"%m-%d %H:%M")
    return local.strftime(f"%Y-%m-%d")


def format_address(address: dict[str, Any] | None) -> str:
    """Graph 地址对象 -> 'Name <mail@example.com>'。"""
    email_address = (address or {}).get("emailAddress") or {}
    name = str(email_address.get("name") or f"")
    mail = str(email_address.get("address") or f"")
    if name and mail and name != mail:
        return f"{name} <{mail}>"
    return name or mail or f"—"


def format_address_list(recipients: list[dict[str, Any]] | None) -> str:
    parts = [format_address(item) for item in (recipients or [])]
    parts = [part for part in parts if part and part != f"—"]
    return f"; ".join(parts) if parts else f"—"


def html_to_text(content: str | None) -> tuple[str, list[str]]:
    """HTML 正文 -> (纯文本, 去重链接列表)。"""
    soup = BeautifulSoup(content or f"", f"html.parser")
    for tag in soup([f"script", f"style", f"noscript", f"head"]):
        tag.decompose()

    links: list[str] = []
    for anchor in soup.find_all(f"a", href=True):
        href = str(anchor[f"href"]).strip()
        if href and href not in links:
            links.append(href)

    raw = soup.get_text(f"\n").replace("\xa0", f" ")
    lines = [line.strip() for line in raw.splitlines()]
    text = f"\n".join(line for line in lines if line)
    text = re.sub(rf"\n{3,}", f"\n\n", text)
    return text.strip(), links


def extract_body(detail: dict[str, Any]) -> tuple[str, str, list[str]]:
    """详情 -> (纯文本正文, 原始 HTML, 链接列表)。"""
    body = detail.get("body") or {}
    content = str(body.get("content") or f"")
    content_type = str(body.get("contentType") or f"text").lower()

    if content_type == f"html":
        plain, links = html_to_text(content)
        return plain, content, links

    plain = content.strip()
    links = list(dict.fromkeys(re.findall(rf"https?://[^\s<>()\"']+", plain)))
    return plain, f"", links


def normalize_token(value: str) -> str:
    """去掉粘贴时混入的空白字符，避免 OAuth 报 invalid_grant。"""
    return re.sub(rf"\s+", f"", value)


# ================================================================
# ⑤ 控件 / 剪贴板辅助层
# ================================================================

def copy_text(widget: tk.Misc, text: str) -> None:
    widget.clipboard_clear()
    widget.clipboard_append(text)


def set_text(widget: tk.Text, content: str) -> None:
    """写入只读 Text 控件并回到顶部。"""
    widget.configure(state=f"normal")
    widget.delete(f"1.0", f"end")
    widget.insert(f"1.0", content)
    widget.configure(state=f"disabled")
    widget.yview_moveto(0)


def selected_text(widget: tk.Text) -> str:
    try:
        return widget.get(f"sel.first", f"sel.last")
    except tk.TclError:
        return f""


def select_all_text(widget: tk.Text) -> None:
    widget.tag_add(f"sel", f"1.0", f"end-1c")
    widget.mark_set(f"insert", f"1.0")
    widget.see(f"insert")


def asset_path(*parts: str) -> Path:
    """源码运行与 PyInstaller 打包（sys._MEIPASS）统一的资源路径。"""
    base = Path(getattr(sys, f"_MEIPASS", APP_DIR))
    return base.joinpath(*parts)


def load_icons(master: tk.Misc) -> dict[str, tk.PhotoImage]:
    """加载 assets/icons/*.png；缺失或损坏时跳过，界面自动退回纯文字。"""
    icons: dict[str, tk.PhotoImage] = {}
    directory = asset_path(f"assets", f"icons")
    for name in ICON_NAMES:
        path = directory / f"{name}.png"
        if not path.is_file():
            continue
        try:
            icons[name] = tk.PhotoImage(master=master, file=str(path))
        except tk.TclError:
            continue
    return icons


class FindBar(ttk.Frame):
    """详情文本的内嵌查找栏（⌘F / Ctrl+F）。

    * 输入即搜（120ms 防抖），高亮全部命中并滚动到当前项；
    * Enter / ↓ 下一个，Shift+Enter / ↑ 上一个，Esc 关闭；
    * 关闭时清除高亮，不修改正文内容。
    """

    MAX_MATCHES = 1000

    def __init__(
        self, master: tk.Misc, text: tk.Text, icons: dict[str, tk.PhotoImage]
    ) -> None:
        super().__init__(master, style=f"Find.TFrame", padding=(10, 5))
        self.text = text
        self.icons = icons

        self.query_var = tk.StringVar()
        self.case_var = tk.BooleanVar(value=False)
        self._matches: list[str] = []
        self._lengths: list[int] = []
        self._index = -1
        self._job: str | None = None
        self._truncated = False

        self.text.tag_configure(f"find_hit", background=FIND_HIT)
        self.text.tag_configure(f"find_current", background=FIND_ACTIVE)
        self.text.tag_raise(f"find_current")

        search_icon = icons.get(f"search")
        if search_icon is not None:
            ttk.Label(self, image=search_icon, style=f"Find.TLabel").pack(
                side=f"left", padx=(0, 6))

        self.entry = ttk.Entry(self, textvariable=self.query_var)
        self.entry.pack(side=f"left", fill=f"x", expand=True)
        self.entry.bind(f"<Return>", lambda _event: self.find_next())
        self.entry.bind(f"<KP_Enter>", lambda _event: self.find_next())
        self.entry.bind(f"<Shift-Return>", lambda _event: self.find_prev())
        self.entry.bind(f"<Escape>", lambda _event: self.close())

        self.count_label = ttk.Label(
            self, text=f"0/0", width=9, anchor=f"center", style=f"Find.TLabel")
        self.count_label.pack(side=f"left", padx=(8, 2))

        self.case_check = ttk.Checkbutton(
            self, text=f"Aa", variable=self.case_var,
            style=f"Find.TCheckbutton",
            command=lambda: self._run_search(reset=True))
        self.case_check.pack(side=f"left", padx=(2, 6))

        self.close_button = self._icon_button(f"close", f"✕", self.close)
        self.next_button = self._icon_button(f"down", f"↓", self.find_next)
        self.prev_button = self._icon_button(f"up", f"↑", self.find_prev)

        self.query_var.trace_add(f"write", lambda *_: self._schedule_search())

    # ---- 显示 / 关闭 ----

    def is_open(self) -> bool:
        return bool(self.winfo_manager())

    def show(self) -> None:
        self.grid()
        selection = selected_text(self.text).strip()
        if selection and "\n" not in selection and len(selection) <= 120:
            if selection != self.query_var.get():
                self.query_var.set(selection)
        self.entry.focus_set()
        self.entry.selection_range(0, f"end")
        self._run_search(reset=True)

    def close(self) -> None:
        self._cancel_job()
        self.text.tag_remove(f"find_hit", f"1.0", f"end")
        self.text.tag_remove(f"find_current", f"1.0", f"end")
        self._matches = []
        self._lengths = []
        self._index = -1
        self._truncated = False
        self._update_count()
        self.grid_remove()
        self.text.focus_set()

    # ---- 查找 ----

    def find_next(self) -> None:
        if not self.is_open():
            self.show()
            return
        if not self._matches:
            self._run_search(reset=False)
            return
        self._select(self._index + 1)

    def find_prev(self) -> None:
        if not self.is_open():
            self.show()
            return
        if not self._matches:
            self._run_search(reset=False)
            return
        self._select(self._index - 1)

    def _run_search(self, *, reset: bool) -> None:
        self._cancel_job()
        query = self.query_var.get()
        self.text.tag_remove(f"find_hit", f"1.0", f"end")
        self.text.tag_remove(f"find_current", f"1.0", f"end")
        self._matches = []
        self._lengths = []
        self._index = -1
        self._truncated = False

        if not query:
            self._update_count()
            return

        nocase = not self.case_var.get()
        count_var = tk.IntVar(master=self)
        position = f""
        start = f"1.0"
        while len(self._matches) < self.MAX_MATCHES:
            position = self.text.search(
                query, start, stopindex=f"end", nocase=nocase, exact=True,
                count=count_var)
            if not position:
                break
            length = int(count_var.get() or len(query))
            self._matches.append(position)
            self._lengths.append(length)
            self.text.tag_add(f"find_hit", position, f"{position}+{length}c")
            start = f"{position}+{length}c"
        self._truncated = bool(position)

        if not self._matches:
            self._update_count()
            return

        if reset:
            view_top = self.text.index(f"@0,0")
            start_index = 0
            for index, match in enumerate(self._matches):
                if self.text.compare(match, f">=", view_top):
                    start_index = index
                    break
            self._select(start_index)
        else:
            self._select(self._index if self._index >= 0 else 0)

    def _select(self, index: int) -> None:
        if not self._matches:
            self._index = -1
            self._update_count()
            return
        self._index = index % len(self._matches)
        position = self._matches[self._index]
        end = f"{position}+{self._lengths[self._index]}c"
        self.text.tag_remove(f"find_current", f"1.0", f"end")
        self.text.tag_add(f"find_current", position, end)
        self.text.see(position)
        self._update_count()

    def _update_count(self) -> None:
        if not self.query_var.get():
            self.count_label.configure(text=f"0/0", foreground=MUTED)
            return
        if not self._matches:
            self.count_label.configure(text=f"无结果", foreground=DANGER)
            return
        suffix = f"+" if self._truncated else f""
        self.count_label.configure(
            text=f"{self._index + 1}/{len(self._matches)}{suffix}",
            foreground=MUTED)

    def _schedule_search(self) -> None:
        self._cancel_job()
        self._job = self.after(120, lambda: self._run_search(reset=True))

    def _cancel_job(self) -> None:
        if self._job is None:
            return
        try:
            self.after_cancel(self._job)
        except tk.TclError:
            pass
        self._job = None

    # ---- 控件 ----

    def _icon_button(
        self, name: str, fallback: str, command: Callable[[], None]
    ) -> ttk.Button:
        image = self.icons.get(name)
        if image is None:
            button = ttk.Button(self, text=fallback, width=3,
                                style=f"FindLink.TButton", command=command)
        else:
            button = ttk.Button(self, image=image,
                                style=f"FindLink.TButton", command=command)
        button.pack(side=f"right", padx=(2, 0))
        return button


# ================================================================
# ⑥ 视图层 · 主窗口
# ================================================================

class MailApp(tk.Tk):
    """Microsoft 邮箱客户端主窗口。"""

    def __init__(self) -> None:
        super().__init__()
        self.title(f"Microsoft 邮箱客户端")
        self.configure(bg=BG)
        self.minsize(1080, 680)

        # ---- 运行时状态 ----
        self.client: GraphMailClient | None = None
        self.store = AccountStore()
        self.current_account_id: str | None = None
        self._cached_details: dict[str, dict[str, Any]] = {}
        self._cache_updated_at = f""
        self._refresh_context: dict[str, Any] | None = None
        self._suppress_account_select = False
        self._passive_account_selection: tuple[str, ...] | None = None
        self._deferred_menu_commands: list[Callable[[], None]] = []
        self._deferred_menu_pending = False
        self._account_visible_ids: list[str] = []
        self._account_tip: tk.Frame | None = None
        self._account_tip_job: str | None = None
        self._account_tip_row: str | None = None
        self._settings_dialog: tk.Toplevel | None = None
        self._account_drag_anchor: str | None = None
        self._account_drag_active = False
        self._closing = False
        self._find_bars: dict[tk.Text, FindBar] = {}
        self._list_generation = 0
        self._detail_generation = 0
        self._page = 0
        self._has_more = True
        self._loading_list = False
        self._bottom_check_id: str | None = None
        self._mail_rows: dict[str, dict[str, Any]] = {}
        self._mail_order: list[str] = []
        self._selected_id: str | None = None
        self._current_detail: dict[str, Any] | None = None
        self._current_body = f""
        self._current_html = f""
        self._current_links: list[str] = []
        self._drop_targets: list[tk.Misc] = []
        self._drag_hint_active = False
        self._drag_status_backup: str | None = None
        self._drag_leave_job: str | None = None

        # ---- 变量 ----
        self.client_id_var = tk.StringVar(value=CLIENT_ID_DEFAULT)
        self.refresh_token_var = tk.StringVar()
        self.show_token_var = tk.BooleanVar(value=self.store.prefs["show_token"])
        self.folder_var = tk.StringVar(value=FOLDER_CHOICES[0][0])
        self.page_size_var = tk.StringVar(value=str(self.store.prefs["page_size"]))
        self.filter_var = tk.StringVar()
        self.account_search_var = tk.StringVar()
        self.account_id_var = tk.StringVar()
        self.account_count_var = tk.StringVar(value=f"暂无")
        self.status_var = tk.StringVar(value=f"就绪：选择账户，或填写凭证后点击「拉取邮件」。")
        self.count_var = tk.StringVar(value=f"未加载")
        self.footer_var = tk.StringVar(value=f"暂无邮件")

        self.icons = load_icons(self)
        self.account_dots = self._make_color_dots()
        app_icon = self.icons.get(f"app")
        if app_icon is not None:
            try:
                self.iconphoto(True, app_icon)
            except tk.TclError:
                pass

        self._setup_style()
        self._build_ui()
        self._build_menubar()
        self.bind(f"<<DeferredMenuCommand>>", self._run_deferred_menu_commands)
        self._setup_drag_drop()
        self._bind_shortcuts()
        self._restore_session()
        self._center_window()
        self.protocol(f"WM_DELETE_WINDOW", self._on_close)

    # ------------------------------------------------------------
    # 样式
    # ------------------------------------------------------------

    def _setup_style(self) -> None:
        style = ttk.Style(self)
        style.theme_use(f"clam")

        style.configure(".", background=BG, foreground=TEXT, font=(UI_FONT, BASE_FONT_SIZE))
        style.configure("TFrame", background=BG)
        style.configure("Card.TFrame", background=SURFACE)
        style.configure("TLabel", background=BG, foreground=TEXT)
        style.configure("Muted.TLabel", background=BG, foreground=MUTED,
                        font=(UI_FONT, BASE_FONT_SIZE - 1))
        style.configure("Card.TLabel", background=SURFACE, foreground=TEXT)
        style.configure("CardMuted.TLabel", background=SURFACE, foreground=MUTED,
                        font=(UI_FONT, BASE_FONT_SIZE - 1))
        style.configure("Section.TLabel", background=SURFACE, foreground=TEXT,
                        font=(UI_FONT, BASE_FONT_SIZE + 1, f"bold"))
        style.configure("Title.TLabel", background=BG, foreground=TEXT,
                        font=(UI_FONT, BASE_FONT_SIZE + 7, f"bold"))
        style.configure("Status.TLabel", background=BG, foreground=MUTED,
                        font=(UI_FONT, BASE_FONT_SIZE - 1))

        style.configure("TButton", padding=(12, 6), relief=f"flat", borderwidth=0,
                        background=f"#e0e5ec", foreground=TEXT)
        style.map(
            "TButton",
            background=[("active", f"#cfd7e2"), ("disabled", f"#e8ebef")],
            foreground=[("disabled", f"#8b93a0")],
        )
        style.configure("Accent.TButton", padding=(18, 7), borderwidth=0,
                        background=ACCENT, foreground=f"#ffffff",
                        font=(UI_FONT, BASE_FONT_SIZE, f"bold"))
        style.map(
            "Accent.TButton",
            background=[("active", ACCENT_ACTIVE), ("disabled", f"#9db8f4")],
            foreground=[("disabled", f"#ffffff")],
        )
        style.configure("Link.TButton", padding=(8, 4), borderwidth=0,
                        background=SURFACE, foreground=ACCENT)
        style.map("Link.TButton", background=[("active", ACCENT_SOFT)])
        style.configure("Find.TFrame", background=SURFACE_ALT)
        style.configure("Find.TLabel", background=SURFACE_ALT, foreground=MUTED)
        style.configure("Find.TCheckbutton", background=SURFACE_ALT, foreground=MUTED)
        style.map("Find.TCheckbutton", background=[("active", SURFACE_ALT)])
        style.configure("FindLink.TButton", padding=(5, 3), borderwidth=0,
                        background=SURFACE_ALT, foreground=MUTED)
        style.map("FindLink.TButton", background=[("active", ACCENT_SOFT)])

        style.configure("TEntry", padding=(8, 5), fieldbackground=SURFACE,
                        bordercolor=BORDER, lightcolor=BORDER, darkcolor=BORDER,
                        insertcolor=TEXT)
        style.map(
            "TEntry",
            fieldbackground=[("readonly", SURFACE_ALT), ("disabled", SURFACE_ALT)],
            foreground=[("readonly", TEXT), ("disabled", MUTED)],
        )
        style.configure("TCombobox", padding=(8, 4))
        style.configure("TCheckbutton", background=SURFACE, foreground=TEXT)
        style.map("TCheckbutton", background=[("active", SURFACE)])

        style.configure("Treeview", background=SURFACE, fieldbackground=SURFACE,
                        foreground=TEXT, rowheight=30, borderwidth=0, relief=f"flat")
        style.map("Treeview", background=[("selected", ACCENT_SOFT)],
                  foreground=[("selected", TEXT)])
        style.configure("Treeview.Heading", background=f"#dfe5ec", foreground=MUTED,
                        relief=f"flat", padding=(10, 7),
                        font=(UI_FONT, BASE_FONT_SIZE - 1, f"bold"))
        style.map("Treeview.Heading", background=[("active", f"#d2dae4")])

        style.configure("TNotebook", background=SURFACE, borderwidth=0,
                        tabmargins=(0, 4, 0, 0))
        style.configure("TNotebook.Tab", background=SURFACE, foreground=MUTED,
                        padding=(14, 6), borderwidth=0)
        style.map("TNotebook.Tab", background=[("selected", SURFACE)],
                  foreground=[("selected", ACCENT)])

        style.configure("TScrollbar", background=f"#b7c0cd", troughcolor=SURFACE,
                        borderwidth=0, arrowsize=12)
        style.configure("TPanedwindow", background=BG)

    def _make_color_dots(self) -> dict[str, tk.PhotoImage]:
        """运行时绘制 7 个圆形色点，避免额外图片资源。"""
        dots: dict[str, tk.PhotoImage] = {}
        size = 12
        center = (size - 1) / 2
        radius = 5.0
        for key, _label, hex_value in COLOR_CHOICES:
            image = tk.PhotoImage(master=self, width=size, height=size)
            for y in range(size):
                for x in range(size):
                    if (x - center) ** 2 + (y - center) ** 2 <= radius ** 2:
                        image.put(hex_value, (x, y))
            dots[key] = image
        dots[f""] = tk.PhotoImage(master=self, width=size, height=size)
        return dots

    # ------------------------------------------------------------
    # 布局
    # ------------------------------------------------------------

    def _build_ui(self) -> None:
        # 左右两栏：账户列表与内容页之间可拖动调整宽度
        self.columnconfigure(0, weight=1)
        self.rowconfigure(0, weight=1)

        layout = ttk.Panedwindow(self, orient=f"horizontal")
        layout.grid(row=0, column=0, sticky=f"nsew")
        accounts_pane = ttk.Frame(layout)
        accounts_pane.rowconfigure(0, weight=1)
        accounts_pane.columnconfigure(0, weight=1)
        accounts_border, accounts_panel = self._make_card(accounts_pane)
        accounts_border.grid(
            row=0, column=0, sticky=f"nsew", padx=(16, 10), pady=16)
        self._build_accounts_panel(accounts_panel)

        content_pane = ttk.Frame(layout)
        content_pane.rowconfigure(0, weight=1)
        content_pane.columnconfigure(0, weight=1)
        page = ttk.Frame(content_pane)
        page.grid(row=0, column=0, sticky=f"nsew", padx=(0, 16), pady=16)
        page.columnconfigure(0, weight=1)
        page.rowconfigure(2, weight=1)
        layout.add(accounts_pane, weight=0)
        layout.add(content_pane, weight=1)
        self.after(120, lambda: self._init_sash(layout, 310))

        # ---- 页头 ----
        header = ttk.Frame(page, padding=(2, 0, 2, 10))
        header.grid(row=0, column=0, sticky=f"ew")
        ttk.Label(header, text=f"Microsoft 邮箱客户端", style=f"Title.TLabel").pack(side=f"left")
        ttk.Label(header, text=f"Microsoft Graph · 滚动加载 · 点击查看详情",
                  style=f"Muted.TLabel").pack(side=f"left", padx=(16, 0), pady=(9, 0))

        # ---- 凭证卡片 ----
        card_border, card = self._make_card(page)
        card_border.grid(row=1, column=0, sticky=f"ew", pady=(0, 10))
        card.columnconfigure(1, weight=2)
        card.columnconfigure(3, weight=5)

        ttk.Label(card, text=f"Client ID", style=f"CardMuted.TLabel").grid(
            row=0, column=0, sticky=f"w", padx=(0, 8))
        self.client_id_entry = ttk.Entry(card, textvariable=self.client_id_var)
        self.client_id_entry.grid(row=0, column=1, sticky=f"ew", padx=(0, 16))
        self._attach_entry_menu(self.client_id_entry)

        ttk.Label(card, text=f"Refresh Token", style=f"CardMuted.TLabel").grid(
            row=0, column=2, sticky=f"w", padx=(0, 8))
        self.token_entry = ttk.Entry(
            card, textvariable=self.refresh_token_var,
            show=f"" if self.show_token_var.get() else f"•")
        self.token_entry.grid(row=0, column=3, sticky=f"ew", padx=(0, 16))
        self._attach_entry_menu(self.token_entry)

        self.fetch_button = ttk.Button(
            card, text=f"拉取邮件", image=self.icons.get(f"refresh"),
            compound=f"left", style=f"Accent.TButton", command=self.refresh_list)
        self.fetch_button.grid(row=0, column=4, sticky=f"ew", padx=(4, 0))

        controls = ttk.Frame(card, style=f"Card.TFrame")
        controls.grid(row=1, column=0, columnspan=4, sticky=f"ew", pady=(10, 0))

        ttk.Label(controls, text=f"文件夹", style=f"CardMuted.TLabel").pack(side=f"left")
        self.folder_combo = ttk.Combobox(
            controls, textvariable=self.folder_var, state=f"readonly", width=10,
            values=[label for label, _ in FOLDER_CHOICES])
        self.folder_combo.pack(side=f"left", padx=(8, 20))
        self.folder_combo.bind(f"<<ComboboxSelected>>", self._on_folder_changed)

        ttk.Label(controls, text=f"每页", style=f"CardMuted.TLabel").pack(side=f"left")
        self.page_combo = ttk.Combobox(
            controls, textvariable=self.page_size_var, state=f"readonly", width=5,
            values=[str(size) for size in PAGE_SIZE_CHOICES])
        self.page_combo.pack(side=f"left", padx=(8, 20))
        self.page_combo.bind(f"<<ComboboxSelected>>", self._on_page_size_changed)

        ttk.Checkbutton(controls, text=f"显示令牌", variable=self.show_token_var,
                        command=self._toggle_token_visible).pack(side=f"left", padx=(0, 12))
        ttk.Label(controls, text=f"首次拉取成功后自动加入左侧账户列表",
                  style=f"CardMuted.TLabel").pack(side=f"left")

        # ---- 内容页主体：邮件列表 / 详情 ----
        body = ttk.Panedwindow(page, orient=f"horizontal")
        body.grid(row=2, column=0, sticky=f"nsew")
        left = ttk.Frame(body, style=f"Card.TFrame")
        right = ttk.Frame(body, style=f"Card.TFrame")
        body.add(left, weight=2)
        body.add(right, weight=3)
        self.after(120, lambda: self._init_sash(body, 400))

        self._build_list_panel(left)
        self._build_detail_panel(right)

        # ---- 状态栏 ----
        status = ttk.Frame(page, padding=(2, 8, 2, 0))
        status.grid(row=3, column=0, sticky=f"ew")
        ttk.Label(status, textvariable=self.status_var, style=f"Status.TLabel").pack(side=f"left")
        self.page_label = ttk.Label(status, text=f"", style=f"Status.TLabel")
        self.page_label.pack(side=f"right")

    # ------------------------------------------------------------
    # 菜单 / 导入 / 设置
    # ------------------------------------------------------------

    def _build_menubar(self) -> None:
        is_mac = platform.system() == f"Darwin"
        mod = f"⌘" if is_mac else f"Ctrl+"
        menubar = tk.Menu(self)

        file_menu = tk.Menu(menubar, tearoff=0)
        file_menu.add_command(
            label=f"导入账户…", accelerator=f"{mod}I",
            command=lambda: self._defer_menu_command(self._import_accounts))
        file_menu.add_separator()
        file_menu.add_command(
            label=f"打开数据目录",
            command=lambda: self._defer_menu_command(self._open_data_dir))
        file_menu.add_separator()
        file_menu.add_command(
            label=f"退出", accelerator=f"{mod}Q",
            command=lambda: self._defer_menu_command(self._on_close))
        menubar.add_cascade(label=f"文件", menu=file_menu)

        account_menu = tk.Menu(menubar, tearoff=0)
        account_menu.add_command(
            label=f"新建账户",
            command=lambda: self._defer_menu_command(self._start_new_account))
        account_menu.add_command(
            label=f"重命名…",
            command=lambda: self._defer_menu_command(self._rename_selected_account))
        account_menu.add_command(
            label=f"备注…",
            command=lambda: self._defer_menu_command(self._edit_account_note))
        color_menu = tk.Menu(account_menu, tearoff=0)
        self._fill_color_menu(color_menu)
        account_menu.add_cascade(label=f"标记颜色", menu=color_menu)
        account_menu.add_separator()
        account_menu.add_command(
            label=f"删除选中账户…",
            command=lambda: self._defer_menu_command(self._delete_selected_accounts))
        account_menu.add_command(
            label=f"复制账户信息",
            command=lambda: self._defer_menu_command(self._copy_account_info))
        menubar.add_cascade(label=f"账户", menu=account_menu)

        settings_menu = tk.Menu(menubar, tearoff=0)
        settings_menu.add_command(
            label=f"偏好设置…", accelerator=f"{mod},",
            command=lambda: self._defer_menu_command(self._open_settings))
        settings_menu.add_separator()
        settings_menu.add_command(
            label=f"清理当前账户缓存",
            command=lambda: self._defer_menu_command(self._clear_current_cache))
        menubar.add_cascade(label=f"设置", menu=settings_menu)

        help_menu = tk.Menu(menubar, tearoff=0)
        help_menu.add_command(
            label=f"关于",
            command=lambda: self._defer_menu_command(self._show_about))
        menubar.add_cascade(label=f"帮助", menu=help_menu)

        self.configure(menu=menubar)
        self._menubar = menubar

    def _defer_menu_command(
        self, callback: Callable[..., Any], *args: Any
    ) -> None:
        """把菜单命令投递到顶层事件循环执行。

        macOS Tk 在原生菜单跟踪以及 CoreAnimation 重绘
        （drawRect -> generateExposeEvents）期间会主动抽干 Tcl 的 idle/timer
        回调，此时 NSRunLoop 处于事件模式；在这些回调里进入
        wait_window/messagebox 的嵌套事件循环会收不到 NS 事件而永久卡死。
        窗口事件只在顶层 Tk 事件循环派发，因此用 when="tail" 的虚拟事件排队。
        """
        def run() -> None:
            if not self._closing:
                callback(*args)

        self._deferred_menu_commands.append(run)
        if self._deferred_menu_pending:
            return
        self._deferred_menu_pending = True
        try:
            self.event_generate(f"<<DeferredMenuCommand>>", when=f"tail")
        except tk.TclError:
            self._deferred_menu_pending = False
            self._deferred_menu_commands.clear()

    def _run_deferred_menu_commands(
        self, _event: tk.Event | None = None
    ) -> None:
        self._deferred_menu_pending = False
        while self._deferred_menu_commands:
            run = self._deferred_menu_commands.pop(0)
            if self._closing:
                self._deferred_menu_commands.clear()
                return
            run()

    def _fill_color_menu(self, color_menu: tk.Menu) -> None:
        color_menu.add_command(
            label=f"无颜色",
            command=lambda: self._defer_menu_command(
                self._set_selected_color, f""))
        color_menu.add_separator()
        for key, label, _hex_value in COLOR_CHOICES:
            color_menu.add_command(
                label=label, image=self.account_dots.get(key), compound=f"left",
                command=lambda color=key: self._defer_menu_command(
                    self._set_selected_color, color))

    # ------------------------------------------------------------
    # 文件拖入导入（需要 tkinterdnd2，缺失时自动不启用）
    # ------------------------------------------------------------

    def _setup_drag_drop(self) -> None:
        """把主窗口注册为文件拖放目标。

        * 只接受 .txt 账户文件，丢进窗口任意位置都能触发导入；
        * 只注册根窗口：tkdnd 会从光标下的控件沿父链查找最近的拖放目标，
          而在 macOS 上注册本身就会归并到顶层窗口，逐个注册子控件会让
          同一个窗口被重复注册，屏幕上冒出大量空白小窗口；
        * tkinterdnd2 不可用或 tkdnd 原生库加载失败时静默跳过。
        """
        if TkinterDnD is None or DND_FILES is None:
            return
        require = getattr(TkinterDnD, f"_require", None) or getattr(
            TkinterDnD, f"require", None)
        if require is None:
            return
        try:
            require(self)
        except Exception:
            return

        wrapper = getattr(TkinterDnD, f"DnDWrapper", None)
        register = getattr(wrapper, f"drop_target_register", None)
        dnd_bind = getattr(wrapper, f"dnd_bind", None)
        if register is None or dnd_bind is None:
            return

        # tkinterdnd2 只把辅助方法挂到 BaseWidget，Tk 根窗口需要补一份
        for name in (f"_dnd_bind", f"_substitute_dnd",
                     f"_subst_format_dnd", f"_subst_format_str_dnd"):
            if hasattr(tk.Tk, name):
                continue
            try:
                setattr(tk.Tk, name, getattr(wrapper, name))
            except (AttributeError, TypeError):
                return

        try:
            register(self, DND_FILES)
            dnd_bind(self, f"<<DropEnter>>", self._on_drag_enter)
            dnd_bind(self, f"<<DropLeave>>", self._on_drag_leave)
            dnd_bind(self, f"<<Drop>>", self._on_files_dropped)
        except (tk.TclError, AttributeError):
            return
        self._drop_targets = [self]

    def _on_drag_enter(self, _event: Any = None) -> None:
        if self._drag_leave_job is not None:
            try:
                self.after_cancel(self._drag_leave_job)
            except tk.TclError:
                pass
            self._drag_leave_job = None
        if self._drag_hint_active:
            return
        self._drag_hint_active = True
        self._drag_status_backup = self.status_var.get()
        self._set_status(f"松开鼠标即可导入拖入的 .txt 账户文件。")

    def _on_drag_leave(self, _event: Any = None) -> None:
        # 子控件之间切换会连续触发 Leave / Enter，延迟恢复避免状态栏闪烁
        if self._drag_leave_job is not None:
            return
        self._drag_leave_job = self.after(150, self._reset_drag_hint)

    def _reset_drag_hint(self) -> None:
        if self._drag_leave_job is not None:
            try:
                self.after_cancel(self._drag_leave_job)
            except tk.TclError:
                pass
            self._drag_leave_job = None
        if not self._drag_hint_active:
            return
        self._drag_hint_active = False
        if self._drag_status_backup is not None:
            self._set_status(self._drag_status_backup)
        self._drag_status_backup = None

    def _on_files_dropped(self, event: Any = None) -> None:
        self._reset_drag_hint()

        raw = str(getattr(event, f"data", f"") or f"")
        try:
            items = list(self.tk.splitlist(raw))
        except tk.TclError:
            items = raw.split()
        paths = [Path(item) for item in items if item]
        accepted = [
            path for path in paths
            if path.is_file() and path.suffix.casefold() == f".txt"
        ]
        ignored = len(paths) - len(accepted)
        if not accepted:
            self._set_status(
                f"拖入的内容里没有可导入的 .txt 账户文件（已忽略 {ignored} 项）。")
            return
        if ignored:
            self._set_status(f"已接收 {len(accepted)} 个文件，忽略 {ignored} 项。")
        # 不用 after_idle：macOS Tk 在绘制回调中会抽干 idle 队列，若其中再弹
        # messagebox 会卡死；0ms 定时器只在顶层事件循环执行。
        self.after(
            0, lambda targets=accepted: self._import_account_paths(targets))

    def _import_accounts(self) -> None:
        paths = filedialog.askopenfilenames(
            parent=self,
            title=f"导入账户（email----password----client_id----refresh_token）",
            filetypes=[(f"文本文件", f"*.txt"), (f"所有文件", f"*.*")],
        )
        if not paths:
            return
        self._import_account_paths([Path(text) for text in paths])

    def _import_account_paths(self, paths: list[Path]) -> None:
        conflict = str(self.store.prefs.get(f"import_conflicts") or f"merge")
        added = updated = skipped = duplicates = 0
        errors: list[str] = []
        seen: set[tuple[str, str]] = set()
        for path in paths:
            content = read_text_file(path)
            if not content.strip():
                errors.append(f"{path.name}: 文件为空或无法读取")
                continue
            for line_number, raw_line in enumerate(content.splitlines(), 1):
                line = raw_line.strip().lstrip(f"\ufeff")
                if not line or line.startswith(f"#"):
                    continue
                parts = [part.strip() for part in line.split(f"----")]
                if len(parts) < 4:
                    skipped += 1
                    errors.append(f"{path.name}:{line_number} 字段不足 4 段")
                    continue
                email, password, client_id, refresh_token = parts[:4]
                refresh_token = normalize_token(refresh_token)
                if not is_email(email):
                    skipped += 1
                    errors.append(f"{path.name}:{line_number} 邮箱格式无效")
                    continue
                if not password:
                    skipped += 1
                    errors.append(f"{path.name}:{line_number} 密码为空")
                    continue
                if not CLIENT_ID_PATTERN.fullmatch(client_id):
                    skipped += 1
                    errors.append(f"{path.name}:{line_number} Client ID 格式无效")
                    continue
                if not refresh_token:
                    skipped += 1
                    errors.append(f"{path.name}:{line_number} Refresh Token 为空")
                    continue
                key = (client_id.casefold(), refresh_token)
                if key in seen:
                    duplicates += 1
                    continue
                seen.add(key)
                try:
                    _account, action = self.store.upsert_account(
                        client_id=client_id,
                        refresh_token=refresh_token,
                        email=email,
                        password=password,
                        source=f"import",
                        merge=conflict == f"merge",
                        persist=False,
                    )
                except ValueError as exc:
                    skipped += 1
                    errors.append(f"{path.name}:{line_number} {exc}")
                    continue
                if action == f"added":
                    added += 1
                elif action == f"updated":
                    updated += 1
                else:
                    skipped += 1

        self.store.save_all()
        self.account_search_var.set(f"")
        current = self.store.current()
        if current is None and self.store.accounts:
            self.store.set_current(self.store.accounts[0]["id"])
            current = self.store.current()
        self._refresh_accounts(
            select=current["id"] if current is not None else None,
            preserve_selection=False)
        if current is not None:
            if self.current_account_id == current["id"]:
                # 导入可能更新了当前账户的邮箱 / 密码 / 凭证，只同步字段，不重载列表
                self.account_id_var.set(current["id"])
                self.client_id_var.set(current["client_id"])
                self.refresh_token_var.set(current["refresh_token"])
                self.client = GraphMailClient(
                    current["client_id"], current["refresh_token"])
            else:
                self._activate_account(current)

        summary = f"导入完成：新增 {added}，更新 {updated}，跳过 {skipped}"
        if duplicates:
            summary += f"，文件内重复 {duplicates}"
        self._set_status(summary + f"。")
        if not (errors or duplicates or not (added or updated)):
            return
        detail = f"\n".join(errors[:8])
        if len(errors) > 8:
            detail += f"\n… 另有 {len(errors) - 8} 条未显示"
        message = summary + (f"\n\n{detail}" if detail else f"")
        if added or updated:
            messagebox.showinfo(f"导入账户", message, parent=self)
        else:
            messagebox.showwarning(f"导入账户", message, parent=self)

    def _open_settings(self) -> None:
        if self._settings_dialog is not None:
            try:
                if self._settings_dialog.winfo_exists():
                    self._settings_dialog.lift()
                    self._settings_dialog.focus_set()
                    return
            except tk.TclError:
                pass
            self._settings_dialog = None

        dialog = tk.Toplevel(self)
        self._settings_dialog = dialog
        dialog.title(f"偏好设置")
        dialog.configure(bg=BG)
        dialog.resizable(False, False)
        frame = ttk.Frame(dialog, padding=16)
        frame.pack(fill=f"both", expand=True)

        def close() -> None:
            self._settings_dialog = None
            dialog.destroy()

        tk.Label(
            frame, text=f"名称自动填充", bg=BG, fg=TEXT,
            font=(UI_FONT, BASE_FONT_SIZE + 1, f"bold"),
        ).pack(anchor=f"w")
        auto_var = tk.StringVar(value=str(self.store.prefs.get(f"auto_name")))
        for value, text in (
            (f"default_only", f"仅默认名时自动填邮箱（推荐）"),
            (f"never", f"不自动修改账户名称"),
        ):
            tk.Radiobutton(
                frame, text=text, variable=auto_var, value=value,
                bg=BG, fg=TEXT, activebackground=BG, activeforeground=TEXT,
                selectcolor=SURFACE, highlightthickness=0, anchor=f"w",
            ).pack(anchor=f"w", padx=(12, 0))

        case_var = tk.BooleanVar(
            value=bool(self.store.prefs.get(f"preserve_email_case", True)))
        tk.Checkbutton(
            frame, text=f"邮箱地址保留大写字母（推荐）", variable=case_var,
            bg=BG, fg=TEXT, activebackground=BG, activeforeground=TEXT,
            selectcolor=SURFACE, highlightthickness=0, anchor=f"w",
        ).pack(anchor=f"w", pady=(10, 0), padx=(12, 0))

        show_token_pref_var = tk.BooleanVar(
            value=bool(self.store.prefs.get(f"show_token", False)))
        tk.Checkbutton(
            frame, text=f"显示 Refresh Token", variable=show_token_pref_var,
            bg=BG, fg=TEXT, activebackground=BG, activeforeground=TEXT,
            selectcolor=SURFACE, highlightthickness=0, anchor=f"w",
        ).pack(anchor=f"w", pady=(10, 0), padx=(12, 0))

        tk.Label(
            frame, text=f"导入冲突处理", bg=BG, fg=TEXT,
            font=(UI_FONT, BASE_FONT_SIZE + 1, f"bold"),
        ).pack(anchor=f"w", pady=(14, 0))
        conflict_var = tk.StringVar(
            value=str(self.store.prefs.get(f"import_conflicts")))
        for value, text in (
            (f"merge", f"合并更新已有账户（推荐）"),
            (f"skip", f"跳过已存在账户"),
        ):
            tk.Radiobutton(
                frame, text=text, variable=conflict_var, value=value,
                bg=BG, fg=TEXT, activebackground=BG, activeforeground=TEXT,
                selectcolor=SURFACE, highlightthickness=0, anchor=f"w",
            ).pack(anchor=f"w", padx=(12, 0))

        tk.Label(
            frame, text=f"邮件列表每页数量", bg=BG, fg=TEXT,
            font=(UI_FONT, BASE_FONT_SIZE + 1, f"bold"),
        ).pack(anchor=f"w", pady=(14, 0))
        page_size_pref_var = tk.StringVar(value=str(self.store.prefs["page_size"]))
        ttk.Combobox(
            frame, textvariable=page_size_pref_var, state=f"readonly", width=8,
            values=[str(size) for size in PAGE_SIZE_CHOICES],
        ).pack(anchor=f"w", padx=(12, 0), pady=(4, 0))

        ttk.Label(
            frame, text=f"名称策略只影响后续自动填充，不会覆盖自定义名称。",
            style=f"Muted.TLabel", wraplength=380, justify=f"left",
        ).pack(anchor=f"w", pady=(12, 0))

        buttons = ttk.Frame(frame)
        buttons.pack(fill=f"x", pady=(16, 0))

        def save() -> None:
            self.store.prefs[f"auto_name"] = auto_var.get()
            self.store.prefs[f"preserve_email_case"] = bool(case_var.get())
            show_token = bool(show_token_pref_var.get())
            self.store.prefs[f"show_token"] = show_token
            self.show_token_var.set(show_token)
            self.token_entry.configure(show=f"" if show_token else f"•")
            self.store.prefs[f"import_conflicts"] = conflict_var.get()
            page_size = int(page_size_pref_var.get())
            self.store.prefs[f"page_size"] = page_size
            self.page_size_var.set(str(page_size))
            self.store.save_settings()
            close()
            self._set_status(f"设置已保存，新的行为立即生效。")

        ttk.Button(
            buttons, text=f"保存", style=f"Accent.TButton",
            command=save).pack(side=f"right")
        ttk.Button(
            buttons, text=f"取消", command=close
        ).pack(side=f"right", padx=(0, 8))
        dialog.protocol(f"WM_DELETE_WINDOW", close)
        dialog.bind(f"<Escape>", lambda _event: close())
        dialog.update_idletasks()
        width = max(dialog.winfo_reqwidth(), 460)
        height = dialog.winfo_reqheight()
        x = self.winfo_rootx() + (self.winfo_width() - width) // 2
        y = self.winfo_rooty() + (self.winfo_height() - height) // 3
        dialog.geometry(f"{width}x{height}+{max(x, 0)}+{max(y, 0)}")
        dialog.lift()
        dialog.focus_set()

    def _open_data_dir(self) -> None:
        try:
            DATA_DIR.mkdir(parents=True, exist_ok=True)
            if platform.system() == f"Windows":
                opener = getattr(os, f"startfile", None)
                if opener is None:
                    raise OSError(f"当前系统不支持打开目录")
                opener(str(DATA_DIR))
            elif platform.system() == f"Darwin":
                subprocess.Popen([f"open", str(DATA_DIR)])
            else:
                subprocess.Popen([f"xdg-open", str(DATA_DIR)])
        except OSError as exc:
            messagebox.showerror(f"打开数据目录失败", str(exc), parent=self)

    def _clear_current_cache(self) -> None:
        if not self.current_account_id:
            self._set_status(f"请先选择账户。")
            return
        if not messagebox.askyesno(
            f"清理缓存",
            f"确认清理当前账户的本地邮件缓存？\n账户本身会保留。",
            parent=self,
        ):
            return
        self.store.clear_cache(self.current_account_id)
        self._load_account_cache(self.current_account_id)
        self._set_status(f"当前账户的本地缓存已清理，可点击「拉取邮件」重新获取。")

    def _show_about(self) -> None:
        messagebox.showinfo(
            f"关于",
            f"Microsoft 邮箱客户端\n\n"
            f"Microsoft Graph 多账户邮件查看器\n"
            f"数据目录：{DATA_DIR}",
            parent=self,
        )

    def _make_card(self, parent: tk.Misc) -> tuple[tk.Frame, ttk.Frame]:
        """1px 边框 + 白色底的内层，返回 (外框, 内层)。"""
        border = tk.Frame(parent, bg=BORDER)
        inner = ttk.Frame(border, style=f"Card.TFrame", padding=14)
        inner.pack(fill=f"both", expand=True, padx=1, pady=1)
        return border, inner

    def _init_sash(self, paned: ttk.Panedwindow, position: int = 400) -> None:
        try:
            paned.sashpos(0, position)
        except tk.TclError:
            pass

    def _build_accounts_panel(self, panel: ttk.Frame) -> None:
        top = ttk.Frame(panel, style=f"Card.TFrame")
        top.pack(fill=f"x", pady=(0, 6))
        ttk.Label(top, text=f"账户", style=f"Section.TLabel").pack(side=f"left")
        ttk.Label(top, textvariable=self.account_count_var,
                  style=f"CardMuted.TLabel").pack(side=f"right")

        search = ttk.Frame(panel, style=f"Card.TFrame")
        search.pack(fill=f"x", pady=(0, 2))
        ttk.Label(search, image=self.icons.get(f"search-muted"),
                  style=f"Card.TLabel").pack(side=f"left")
        ttk.Button(
            search, text=f"×", width=1, style=f"Link.TButton",
            command=lambda: self.account_search_var.set(f"")).pack(side=f"right")
        self.account_search_entry = ttk.Entry(
            search, textvariable=self.account_search_var)
        self.account_search_entry.pack(
            side=f"left", fill=f"x", expand=True, padx=(6, 4))
        self._attach_entry_menu(self.account_search_entry)
        self.account_search_var.trace_add(
            f"write", lambda *_: self._refresh_accounts(preserve_selection=True))

        ttk.Label(
            panel, text=f"搜索：ID · 名称 · 邮箱 · Client ID · Refresh Token",
            style=f"CardMuted.TLabel", wraplength=240, justify=f"left",
        ).pack(anchor=f"w", pady=(0, 6))

        wrap = ttk.Frame(panel, style=f"Card.TFrame")
        wrap.pack(fill=f"both", expand=True)
        wrap.rowconfigure(0, weight=1)
        wrap.columnconfigure(0, weight=1)

        self.account_tree = ttk.Treeview(wrap, show=f"tree", selectmode=f"extended")
        self.account_tree.column(f"#0", width=190, minwidth=120, stretch=True)
        self.account_tree.grid(row=0, column=0, sticky=f"nsew")
        scroll = ttk.Scrollbar(wrap, orient=f"vertical", command=self.account_tree.yview)
        self.account_tree.configure(yscrollcommand=scroll.set)
        scroll.grid(row=0, column=1, sticky=f"ns")
        self.account_tree.bind(f"<<TreeviewSelect>>", self._on_account_selected)
        self.account_tree.bind(f"<Double-1>", lambda _event: self._rename_selected_account())
        self.account_tree.bind(f"<ButtonPress-1>", self._on_account_press)
        self.account_tree.bind(f"<B1-Motion>", self._on_account_drag)
        self.account_tree.bind(f"<ButtonRelease-1>", self._on_account_release)
        self.account_tree.bind(f"<Motion>", self._on_account_motion)
        self.account_tree.bind(f"<Leave>", lambda _event: self._hide_account_tip())
        self.account_tree.bind(f"<MouseWheel>", lambda _event: self._hide_account_tip(), add=f"+")
        self.account_tree.bind(f"<Button-4>", lambda _event: self._hide_account_tip(), add=f"+")
        self.account_tree.bind(f"<Button-5>", lambda _event: self._hide_account_tip(), add=f"+")
        self._build_account_menu()

        self.account_empty_label = ttk.Label(
            wrap, text=ACCOUNT_EMPTY_HINT,
            style=f"CardMuted.TLabel", anchor=f"center", justify=f"center",
            wraplength=200)
        self.account_empty_label.place(relx=0.5, rely=0.35, anchor=f"center")

        footer = ttk.Frame(panel, style=f"Card.TFrame")
        footer.pack(fill=f"x", pady=(8, 0))
        ttk.Label(footer, text=f"账户 ID（md5）", style=f"CardMuted.TLabel").pack(anchor=f"w")
        self.account_id_entry = ttk.Entry(
            footer, textvariable=self.account_id_var, state=f"readonly",
            font=(MONO_FONT, 9))
        self.account_id_entry.pack(fill=f"x", pady=(3, 6))
        self._attach_entry_menu(self.account_id_entry)

        actions = ttk.Frame(footer, style=f"Card.TFrame")
        actions.pack(fill=f"x")
        ttk.Button(actions, text=f"新建账户", style=f"Link.TButton",
                   command=self._start_new_account).pack(side=f"left", padx=(0, 4))
        ttk.Button(actions, text=f"重命名", style=f"Link.TButton",
                   command=self._rename_selected_account).pack(side=f"left")

    def _build_list_panel(self, panel: ttk.Frame) -> None:
        top = ttk.Frame(panel, style=f"Card.TFrame", padding=(14, 12, 14, 8))
        top.pack(fill=f"x")
        ttk.Label(top, text=f"邮件列表", style=f"Section.TLabel").pack(side=f"left")
        ttk.Label(top, textvariable=self.count_var, style=f"CardMuted.TLabel").pack(side=f"right")

        search = ttk.Frame(panel, style=f"Card.TFrame", padding=(14, 0, 14, 8))
        search.pack(fill=f"x")
        ttk.Label(
            search, text=f"筛选", image=self.icons.get(f"search-muted"),
            compound=f"left", style=f"CardMuted.TLabel",
        ).pack(side=f"left")
        self.filter_entry = ttk.Entry(search, textvariable=self.filter_var)
        self.filter_entry.pack(side=f"left", fill=f"x", expand=True, padx=(8, 0))
        self._attach_entry_menu(self.filter_entry)
        self.filter_var.trace_add(f"write", lambda *_: self._rebuild_tree())

        tree_wrap = ttk.Frame(panel, style=f"Card.TFrame")
        tree_wrap.pack(fill=f"both", expand=True)
        tree_wrap.rowconfigure(0, weight=1)
        tree_wrap.columnconfigure(0, weight=1)

        self.tree = ttk.Treeview(
            tree_wrap, columns=("time", "sender", "subject"), show=f"headings",
            selectmode=f"browse")
        self.tree.heading("time", text=f"时间")
        self.tree.heading("sender", text=f"发件人")
        self.tree.heading("subject", text=f"主题")
        self.tree.column("time", width=100, minwidth=90, stretch=False, anchor=f"w")
        self.tree.column("sender", width=150, minwidth=110, stretch=False, anchor=f"w")
        self.tree.column("subject", width=360, minwidth=180, stretch=True, anchor=f"w")
        self.tree.tag_configure(f"odd", background=SURFACE_ALT)
        self.tree.tag_configure(f"even", background=SURFACE)
        self.tree.tag_configure(f"unread", font=(UI_FONT, BASE_FONT_SIZE, f"bold"))

        vsb = ttk.Scrollbar(tree_wrap, orient=f"vertical", command=self._on_tree_scroll)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.grid(row=0, column=0, sticky=f"nsew")
        vsb.grid(row=0, column=1, sticky=f"ns")

        self.empty_label = ttk.Label(
            tree_wrap,
            text=f"暂无邮件\n填写凭证后点击「拉取邮件」",
            style=f"CardMuted.TLabel",
            anchor=f"center",
            justify=f"center",
            wraplength=380,
        )
        self.empty_label.place(relx=0.5, rely=0.38, anchor=f"center")

        self.tree.bind(f"<<TreeviewSelect>>", self._on_tree_select)
        for sequence in (f"<MouseWheel>", f"<Button-4>", f"<Button-5>", f"<KeyRelease>"):
            self.tree.bind(sequence, lambda _event: self._schedule_bottom_check(), add=f"+")
        self._build_tree_menu()

        footer = ttk.Frame(panel, style=f"Card.TFrame", padding=(14, 6, 14, 10))
        footer.pack(fill=f"x")
        ttk.Label(footer, textvariable=self.footer_var, style=f"CardMuted.TLabel").pack(side=f"left")
        self.load_more_button = ttk.Button(
            footer, text=f"加载更多", image=self.icons.get(f"down"),
            compound=f"left", style=f"Link.TButton",
            command=self._load_next_page)
        self.load_more_button.pack(side=f"right")

    def _build_detail_panel(self, panel: ttk.Frame) -> None:
        top = ttk.Frame(panel, style=f"Card.TFrame", padding=(14, 12, 14, 8))
        top.pack(fill=f"x")
        ttk.Label(top, text=f"邮件详情", style=f"Section.TLabel").pack(side=f"left")

        def toolbar_button(
            text: str, icon_name: str, command: Callable[[], None]
        ) -> ttk.Button:
            button = ttk.Button(
                top, text=text, image=self.icons.get(icon_name),
                compound=f"left", style=f"Link.TButton", command=command)
            button.pack(side=f"right")
            return button

        self.copy_all_button = toolbar_button(f"复制整封", f"mail", self._copy_whole_mail)
        self.copy_html_button = toolbar_button(f"复制 HTML", f"code", self._copy_html)
        self.copy_body_button = toolbar_button(f"复制正文", f"copy", self._copy_body)
        self.find_button = toolbar_button(f"查找", f"search", self._open_find_for_active_tab)

        meta = ttk.Frame(panel, style=f"Card.TFrame", padding=(14, 0, 14, 6))
        meta.pack(fill=f"x")
        meta.columnconfigure(1, weight=1)

        self.meta_vars: dict[str, tk.StringVar] = {}
        fields = (
            ("subject", f"主题"),
            ("from", f"发件人"),
            ("to", f"收件人"),
            ("cc", f"抄送"),
            ("received", f"时间"),
            ("folder", f"文件夹"),
            ("message_id", f"Message-ID"),
        )
        for row_index, (key, label) in enumerate(fields):
            ttk.Label(meta, text=label, style=f"CardMuted.TLabel", width=10,
                      anchor=f"w").grid(row=row_index, column=0, sticky=f"w", pady=1)
            var = tk.StringVar(value=f"")
            entry = ttk.Entry(meta, textvariable=var, state=f"readonly")
            entry.grid(row=row_index, column=1, sticky=f"ew", pady=1)
            self._attach_entry_menu(entry)
            self.meta_vars[key] = var

        ttk.Separator(panel, orient=f"horizontal").pack(fill=f"x", padx=14, pady=(6, 0))

        self.notebook = ttk.Notebook(panel)
        self.notebook.pack(fill=f"both", expand=True, padx=14, pady=(4, 14))

        self.body_text = self._make_text_tab(self.notebook, f"正文", mono=False)
        self.links_text = self._make_text_tab(self.notebook, f"链接", mono=True)
        self.html_text = self._make_text_tab(self.notebook, f"HTML 源码", mono=True)

    def _make_text_tab(self, notebook: ttk.Notebook, title: str, *, mono: bool) -> tk.Text:
        frame = ttk.Frame(notebook, style=f"Card.TFrame")
        frame.rowconfigure(1, weight=1)
        frame.columnconfigure(0, weight=1)

        text = tk.Text(
            frame,
            wrap=f"word",
            state=f"disabled",
            relief=f"flat",
            borderwidth=0,
            highlightthickness=0,
            padx=14,
            pady=12,
            bg=SURFACE,
            fg=TEXT,
            selectbackground=ACCENT_SOFT,
            selectforeground=TEXT,
            inactiveselectbackground=ACCENT_SOFT,
            insertwidth=1,
            font=(MONO_FONT if mono else UI_FONT, BASE_FONT_SIZE - (1 if mono else 0)),
        )

        find_bar = FindBar(frame, text, self.icons)
        find_bar.grid(row=0, column=0, columnspan=2, sticky=f"ew")
        find_bar.grid_remove()

        scroll = ttk.Scrollbar(frame, orient=f"vertical", command=text.yview)
        text.configure(yscrollcommand=scroll.set)
        text.grid(row=1, column=0, sticky=f"nsew")
        scroll.grid(row=1, column=1, sticky=f"ns")

        self._attach_text_menu(text, find_bar)
        self._find_bars[text] = find_bar
        notebook.add(frame, text=title)
        return text

    # ------------------------------------------------------------
    # 右键菜单（保证每段文本可复制）
    # ------------------------------------------------------------

    def _attach_entry_menu(self, entry: ttk.Entry) -> None:
        menu = tk.Menu(entry, tearoff=0)

        def copy_selection() -> None:
            try:
                content = entry.selection_get()
            except tk.TclError:
                content = entry.get()
            self._copy(content, f"文本")

        def select_all() -> None:
            entry.focus_set()
            try:
                entry.selection_range(0, f"end")
            except tk.TclError:
                pass

        def paste() -> None:
            try:
                content = self.clipboard_get()
            except tk.TclError:
                return
            entry.insert(f"insert", content)

        menu.add_command(label=f"复制", command=copy_selection)
        menu.add_command(label=f"全选", command=select_all)
        if not entry.instate(["readonly"]):
            menu.add_separator()
            menu.add_command(label=f"粘贴", command=paste)

        for sequence in (f"<Button-3>", f"<Button-2>", f"<Control-Button-1>"):
            entry.bind(sequence, lambda event: menu.tk_popup(event.x_root, event.y_root))

    def _attach_text_menu(self, text: tk.Text, find_bar: FindBar) -> None:
        menu = tk.Menu(text, tearoff=0)
        menu.add_command(label=f"查找…（⌘F / Ctrl+F）", command=find_bar.show)
        menu.add_separator()
        menu.add_command(label=f"复制所选",
                         command=lambda: self._copy(
                             selected_text(text) or text.get(f"1.0", f"end-1c"), f"文本"))
        menu.add_command(label=f"全选", command=lambda: select_all_text(text))
        menu.add_separator()
        menu.add_command(label=f"复制全部",
                         command=lambda: self._copy(text.get(f"1.0", f"end-1c"), f"文本"))

        for sequence in (f"<Button-3>", f"<Button-2>", f"<Control-Button-1>"):
            text.bind(sequence, lambda event: menu.tk_popup(event.x_root, event.y_root))

        def copy_event(_event: tk.Event) -> str:
            content = selected_text(text)
            if content:
                self._copy(content, f"所选文本")
            return f"break"

        def select_event(_event: tk.Event) -> str:
            select_all_text(text)
            return f"break"

        def find_event(_event: tk.Event) -> str:
            find_bar.show()
            return f"break"

        def find_next_event(_event: tk.Event) -> str:
            find_bar.find_next()
            return f"break"

        def find_prev_event(_event: tk.Event) -> str:
            find_bar.find_prev()
            return f"break"

        def close_find_event(_event: tk.Event) -> str:
            find_bar.close()
            return f"break"

        for sequence in (f"<Command-c>", f"<Control-c>"):
            text.bind(sequence, copy_event)
        for sequence in (f"<Command-a>", f"<Control-a>"):
            text.bind(sequence, select_event)
        for sequence in (f"<Command-f>", f"<Control-f>"):
            text.bind(sequence, find_event)
        for sequence in (f"<Command-g>", f"<Control-g>"):
            text.bind(sequence, find_next_event)
        for sequence in (f"<Shift-Command-g>", f"<Shift-Control-g>"):
            text.bind(sequence, find_prev_event)
        text.bind(f"<Escape>", close_find_event)

    def _build_tree_menu(self) -> None:
        menu = tk.Menu(self, tearoff=0)
        menu.add_command(label=f"复制主题", command=lambda: self._copy_row(f"subject"))
        menu.add_command(label=f"复制发件人", command=lambda: self._copy_row(f"sender"))
        menu.add_command(label=f"复制时间", command=lambda: self._copy_row(f"time"))
        menu.add_separator()
        menu.add_command(label=f"复制整行", command=lambda: self._copy_row(f"all"))
        self.tree_menu = menu

        def popup(event: tk.Event) -> None:
            row = self.tree.identify_row(event.y)
            if not row:
                return
            self.tree.selection_set(row)
            menu.tk_popup(event.x_root, event.y_root)

        for sequence in (f"<Button-3>", f"<Button-2>", f"<Control-Button-1>"):
            self.tree.bind(sequence, popup)

    def _copy_row(self, field: str) -> None:
        selection = self.tree.selection()
        if not selection:
            self._set_status(f"请先在列表中选择一封邮件。")
            return
        item = self._mail_rows.get(selection[0], {})
        sender = ((item.get("sender") or {}).get("emailAddress") or {})
        subject = str(item.get("subject") or f"(无主题)")
        sender_text = str(sender.get("name") or sender.get("address") or f"—")
        time_text = format_received(item.get("receivedDateTime"))

        if field == f"subject":
            self._copy(subject, f"主题")
        elif field == f"sender":
            self._copy(sender_text, f"发件人")
        elif field == f"time":
            self._copy(time_text, f"时间")
        else:
            self._copy(f"{time_text}\t{sender_text}\t{subject}", f"整行")

    # ------------------------------------------------------------
    # 账户 / 缓存
    # ------------------------------------------------------------

    def _toggle_token_visible(self) -> None:
        visible = self.show_token_var.get()
        self.token_entry.configure(show=f"" if visible else f"•")
        self.store.prefs["show_token"] = visible
        self.store.save_settings()

    def _restore_session(self) -> None:
        current = self.store.current()
        self._refresh_accounts(select=current["id"] if current is not None else None)
        if current is not None:
            self._activate_account(current)
        else:
            self._load_empty_state(f"暂无账户\n填写凭证后点击「拉取邮件」")
            self._set_status(f"就绪：填写凭证后点击「拉取邮件」添加账户，或把 .txt 账户文件拖入窗口导入。")

    def _refresh_accounts(
        self, select: str | None = None, *, preserve_selection: bool = True
    ) -> None:
        """按搜索关键字重建账户列表；不触发网络请求。"""
        self._hide_account_tip()
        previous = tuple(self.account_tree.selection()) if preserve_selection else ()
        keyword = self.account_search_var.get().strip()
        terms = [term.casefold() for term in keyword.split()]
        visible: list[dict[str, Any]] = []
        for account in self.store.accounts:
            haystack = " ".join((
                str(account.get(f"id") or f""),
                str(account.get(f"name") or f""),
                str(account.get(f"email") or f""),
                str(account.get(f"client_id") or f""),
                str(account.get(f"refresh_token") or f""),
            )).casefold()
            if terms and not all(term in haystack for term in terms):
                continue
            visible.append(account)

        self._account_visible_ids = [account["id"] for account in visible]
        self._suppress_account_select = True
        try:
            self.account_tree.delete(*self.account_tree.get_children())
            for account in visible:
                color_key = str(account.get(f"color") or f"")
                image = self.account_dots.get(color_key) or self.account_dots[f""]
                self.account_tree.insert(
                    f"", f"end", iid=account["id"], text=account["name"],
                    image=image)

            target: str | None = None
            if select and self.account_tree.exists(select):
                target = select
            if target is None:
                kept = [aid for aid in previous if self.account_tree.exists(aid)]
                if kept:
                    self.account_tree.selection_set(kept)
                    target = kept[0]
            if target is None and self.current_account_id:
                if self.account_tree.exists(self.current_account_id):
                    target = self.current_account_id
            if target is not None and not self.account_tree.selection():
                self.account_tree.selection_set(target)
            if target is not None:
                self.account_tree.see(target)
                self.account_tree.focus(target)
        finally:
            self._suppress_account_select = False

        total = len(self.store.accounts)
        if keyword:
            self.account_count_var.set(
                f"匹配 {len(visible)} / {total}" if total else f"暂无")
            hint = (f"没有匹配的账户\n换个关键字，或点「×」清除"
                    if total else ACCOUNT_EMPTY_HINT)
        else:
            self.account_count_var.set(f"{len(visible)} 个" if visible else f"暂无")
            hint = ACCOUNT_EMPTY_HINT
        if visible:
            self.account_empty_label.place_forget()
        else:
            self.account_empty_label.configure(text=hint)
            self.account_empty_label.place(relx=0.5, rely=0.35, anchor=f"center")

    # ---- 账户列表：单选 / 拖拽多选 / 悬浮信息 ----

    def _on_account_selected(
        self, _event: tk.Event | None = None, *, explicit: bool = False
    ) -> None:
        if self._suppress_account_select or self._account_drag_active:
            return
        selection = self.account_tree.selection()
        if not selection:
            self._passive_account_selection = None
            return
        if not explicit and self._passive_account_selection == tuple(selection):
            # 右键仅用于定位菜单目标的选中，不应触发切换账户与拉取邮件
            return
        self._passive_account_selection = None
        if len(selection) > 1:
            self._set_status(
                f"已选中 {len(selection)} 个账户；右键可批量标记颜色或删除。")
            return
        account_id = selection[0]
        if account_id == self.current_account_id:
            return
        account = self.store.get(account_id)
        if account is not None:
            self._activate_account(account)
            self.refresh_list()

    def _on_account_press(self, event: tk.Event) -> None:
        self._hide_account_tip()
        self._account_drag_anchor = self.account_tree.identify_row(event.y) or None

    def _on_account_drag(self, event: tk.Event) -> str | None:
        row = self.account_tree.identify_row(event.y)
        anchor = self._account_drag_anchor
        if not row or not anchor or row == anchor:
            return None
        if row not in self._account_visible_ids or anchor not in self._account_visible_ids:
            return None
        try:
            start = self._account_visible_ids.index(anchor)
            end = self._account_visible_ids.index(row)
        except ValueError:
            return None
        if start > end:
            start, end = end, start
        self._account_drag_active = True
        self._suppress_account_select = True
        self._passive_account_selection = None
        self.account_tree.selection_set(self._account_visible_ids[start:end + 1])
        self.account_tree.focus(row)
        return f"break"

    def _on_account_release(self, _event: tk.Event) -> str | None:
        was_drag = self._account_drag_active
        self._account_drag_active = False
        self._account_drag_anchor = None
        self._suppress_account_select = False
        if was_drag:
            selection = self.account_tree.selection()
            if selection:
                self._set_status(
                    f"已选中 {len(selection)} 个账户；右键可批量标记颜色或删除。")
            return f"break"
        self._on_account_selected(explicit=True)
        return None

    def _on_account_motion(self, event: tk.Event) -> None:
        row = self.account_tree.identify_row(event.y)
        if not row:
            self._hide_account_tip()
            return
        if row == self._account_tip_row:
            return
        self._hide_account_tip()
        self._account_tip_row = row
        x, y = event.x_root, event.y_root
        self._account_tip_job = self.after(
            420, lambda: self._show_account_tip(row, x, y))

    def _hide_account_tip(self) -> None:
        if self._account_tip_job is not None:
            try:
                self.after_cancel(self._account_tip_job)
            except tk.TclError:
                pass
            self._account_tip_job = None
        if self._account_tip is not None:
            try:
                self._account_tip.destroy()
            except tk.TclError:
                pass
            self._account_tip = None
        self._account_tip_row = None

    def _show_account_tip(self, account_id: str, x: int, y: int) -> None:
        self._account_tip_job = None
        if self._closing or not self.account_tree.exists(account_id):
            return
        account = self.store.get(account_id)
        if account is None:
            return
        source = f"导入" if account.get("source") == f"import" else f"手动"
        color_key = str(account.get(f"color") or f"")
        color_label = COLOR_LOOKUP[color_key][0] if color_key in COLOR_LOOKUP else f"未标记"
        note = str(account.get(f"note") or f"").replace(f"\n", f" ").strip()
        if len(note) > 70:
            note = note[:70] + f"…"
        lines = [
            f"名称：{account['name']}",
            f"邮箱：{account.get('email') or f'—'}",
            f"来源：{source} · 颜色：{color_label}",
            f"备注：{note or f'—'}",
            f"ID：{account['id']}",
            f"Client ID：{account['client_id']}",
            f"创建：{self._display_time(account.get('created_at'))}",
            f"更新：{self._display_time(account.get('updated_at'))}",
        ]
        tip = tk.Frame(self, bg=BORDER)
        label = tk.Label(
            tip, text=f"\n".join(lines), justify=f"left", anchor=f"w",
            # 负字号按像素计，避免点字号随外接屏 DPI 缩放变大。
            bg=SURFACE, fg=TEXT, font=(UI_FONT, -(BASE_FONT_SIZE - 1)),
            padx=10, pady=8, wraplength=360)
        label.pack(padx=1, pady=1)
        tip.update_idletasks()
        width = tip.winfo_reqwidth()
        height = tip.winfo_reqheight()
        x = x - self.winfo_rootx() + 14
        y = y - self.winfo_rooty() + 18
        if x + width > self.winfo_width():
            x -= width + 28
        if y + height > self.winfo_height():
            y -= height + 36
        x = max(x, 0)
        y = max(y, 0)
        tip.place(x=x, y=y)
        tip.lift()
        self._account_tip = tip

    def _display_time(self, value: Any) -> str:
        text = str(value or f"")
        if not text:
            return f"—"
        try:
            local_time = datetime.fromisoformat(
                text.replace(f"Z", f"+00:00")).astimezone()
            return local_time.strftime(f"%Y-%m-%d %H:%M:%S")
        except ValueError:
            return text.replace(f"T", f" ")[:19]

    def _activate_account(self, account: dict[str, Any]) -> None:
        """切换账户时先加载本地缓存，供自动刷新期间展示。"""
        self.current_account_id = account["id"]
        self.store.set_current(account["id"])
        self.client_id_var.set(account["client_id"])
        self.refresh_token_var.set(account["refresh_token"])
        self.account_id_var.set(account["id"])
        self.client = GraphMailClient(account["client_id"], account["refresh_token"])
        self._refresh_accounts(select=account["id"])
        self._load_account_cache(account["id"])

    # ---- 账户右键菜单 / 备注 / 颜色 / 删除 ----

    def _build_account_menu(self) -> None:
        menu = tk.Menu(self, tearoff=0)
        menu.add_command(
            label=f"重命名…",
            command=lambda: self._defer_menu_command(self._rename_selected_account))
        menu.add_command(
            label=f"备注…",
            command=lambda: self._defer_menu_command(self._edit_account_note))
        color_menu = tk.Menu(menu, tearoff=0)
        self._fill_color_menu(color_menu)
        menu.add_cascade(label=f"标记颜色", menu=color_menu)
        menu.add_separator()
        menu.add_command(
            label=f"复制账户信息",
            command=lambda: self._defer_menu_command(self._copy_account_info))
        menu.add_command(
            label=f"复制邮箱地址",
            command=lambda: self._defer_menu_command(self._copy_account_email))
        menu.add_separator()
        menu.add_command(
            label=f"删除选中账户…",
            command=lambda: self._defer_menu_command(self._delete_selected_accounts))
        self.account_menu = menu

        def popup(event: tk.Event) -> None:
            self._hide_account_tip()
            row = self.account_tree.identify_row(event.y)
            if not row:
                return
            self.account_tree.focus(row)
            selection = self.account_tree.selection()
            if row not in selection:
                # 记录被动选中，供异步 <<TreeviewSelect>> 识别并跳过激活
                self._passive_account_selection = (row,)
                self._suppress_account_select = True
                try:
                    self.account_tree.selection_set(row)
                finally:
                    self._suppress_account_select = False
            elif tuple(selection) != self._passive_account_selection:
                self._passive_account_selection = None
            try:
                menu.tk_popup(event.x_root, event.y_root)
            finally:
                menu.grab_release()

        for sequence in (f"<Button-3>", f"<Button-2>", f"<Control-Button-1>"):
            self.account_tree.bind(sequence, popup)

    def _selected_single_account(self) -> dict[str, Any] | None:
        selection = self.account_tree.selection()
        account_id: str | None = None
        if len(selection) == 1:
            account_id = selection[0]
        elif len(selection) > 1:
            account_id = self.account_tree.focus() or None
        elif self.current_account_id:
            account_id = self.current_account_id
        if not account_id:
            self._set_status(f"请先在左侧选择一个账户。")
            return None
        return self.store.get(account_id)

    def _rename_selected_account(self) -> None:
        account = self._selected_single_account()
        if account is None:
            return
        name = simpledialog.askstring(
            f"重命名账户", f"显示名称：", initialvalue=account["name"], parent=self)
        if name is None:
            return
        if not self.store.rename(account["id"], name):
            self._set_status(f"账户名称不能为空。")
            return
        self._refresh_accounts(select=account["id"])
        self._set_status(f"账户已重命名为「{account['name']}」。")

    def _edit_account_note(self) -> None:
        account = self._selected_single_account()
        if account is None:
            return
        dialog = tk.Toplevel(self)
        dialog.title(f"账户备注")
        dialog.configure(bg=BG)
        dialog.transient(self)
        dialog.resizable(True, False)
        frame = ttk.Frame(dialog, padding=14)
        frame.pack(fill=f"both", expand=True)
        ttk.Label(
            frame, text=f"账户：{account['name']}", style=f"Muted.TLabel"
        ).pack(anchor=f"w", pady=(0, 6))
        text = tk.Text(
            frame, height=6, wrap=f"word", undo=True,
            font=(UI_FONT, BASE_FONT_SIZE), bg=SURFACE, fg=TEXT,
            relief=f"flat", highlightthickness=1, highlightbackground=BORDER,
            highlightcolor=ACCENT, padx=8, pady=6)
        text.pack(fill=f"both", expand=True)
        text.insert(f"1.0", account.get("note") or f"")
        buttons = ttk.Frame(frame)
        buttons.pack(fill=f"x", pady=(10, 0))

        def save() -> None:
            self.store.set_note(account["id"], text.get(f"1.0", f"end-1c"))
            dialog.destroy()
            self._refresh_accounts(select=account["id"])
            self._set_status(f"备注已保存。")

        ttk.Button(
            buttons, text=f"保存", style=f"Accent.TButton", command=save
        ).pack(side=f"right")
        ttk.Button(
            buttons, text=f"取消", command=dialog.destroy
        ).pack(side=f"right", padx=(0, 8))
        dialog.protocol(f"WM_DELETE_WINDOW", dialog.destroy)
        dialog.bind(f"<Escape>", lambda _event: dialog.destroy())

        def save_event(_event: tk.Event) -> str:
            save()
            return f"break"

        dialog.bind(f"<Command-Return>", save_event)
        dialog.bind(f"<Control-Return>", save_event)
        dialog.update_idletasks()
        width, height = 480, 280
        x = self.winfo_rootx() + (self.winfo_width() - width) // 2
        y = self.winfo_rooty() + (self.winfo_height() - height) // 3
        dialog.geometry(f"{width}x{height}+{max(x, 0)}+{max(y, 0)}")
        dialog.grab_set()
        text.focus_set()
        self.wait_window(dialog)

    def _set_selected_color(self, color: str) -> None:
        selection = list(self.account_tree.selection())
        if not selection and self.current_account_id:
            selection = [self.current_account_id]
        if not selection:
            self._set_status(f"请先在左侧选择账户。")
            return
        changed = 0
        for account_id in selection:
            account = self.store.get(account_id)
            if account is None:
                continue
            account["color"] = color
            account["updated_at"] = now_iso()
            changed += 1
        if changed:
            self.store.save_accounts()
            self._refresh_accounts(preserve_selection=True)
        label = COLOR_LOOKUP[color][0] if color in COLOR_LOOKUP else f"无颜色"
        self._set_status(f"已为 {changed} 个账户标记为{label}。")

    def _delete_selected_accounts(self) -> None:
        selection = list(self.account_tree.selection())
        if not selection:
            self._set_status(f"请先在左侧选择要删除的账户。")
            return
        if not messagebox.askyesno(
            f"删除账户",
            f"确认删除选中的 {len(selection)} 个账户？\n\n"
            f"对应的本地缓存也会删除，操作不可撤销。",
            parent=self,
        ):
            return
        current_removed = self.current_account_id in selection
        self._hide_account_tip()
        removed = self.store.delete_accounts(selection)
        if not removed:
            self._set_status(f"没有删除任何账户。")
            return
        if current_removed:
            self.current_account_id = None
            self.client = None
            self.account_id_var.set(f"")
        self._refresh_accounts(preserve_selection=False)
        if current_removed:
            current = self.store.current()
            if current is not None:
                self._activate_account(current)
            else:
                self._start_new_account()
        self._set_status(f"已删除 {len(removed)} 个账户及其本地缓存。")

    def _copy_account_info(self) -> None:
        selection = list(self.account_tree.selection())
        if not selection and self.current_account_id:
            selection = [self.current_account_id]
        if not selection:
            self._set_status(f"请先在左侧选择账户。")
            return
        blocks: list[str] = []
        for account_id in selection:
            account = self.store.get(account_id)
            if account is None:
                continue
            color_key = str(account.get(f"color") or f"")
            color_label = COLOR_LOOKUP[color_key][0] if color_key in COLOR_LOOKUP else f"未标记"
            source = f"导入" if account.get("source") == f"import" else f"手动"
            blocks.append(f"\n".join([
                f"名称：{account['name']}",
                f"邮箱：{account.get('email') or f'—'}",
                f"账户 ID：{account['id']}",
                f"Client ID：{account['client_id']}",
                f"来源：{source}",
                f"颜色：{color_label}",
                f"备注：{account.get('note') or f'—'}",
                f"创建：{self._display_time(account.get('created_at'))}",
                f"更新：{self._display_time(account.get('updated_at'))}",
            ]))
        self._copy(f"\n\n".join(blocks), f"账户信息")

    def _copy_account_email(self) -> None:
        selection = list(self.account_tree.selection())
        if not selection and self.current_account_id:
            selection = [self.current_account_id]
        emails = [
            str(account["email"]).strip()
            for account_id in selection
            if (account := self.store.get(account_id)) is not None
            and account.get("email")
        ]
        self._copy("\n".join(emails), f"邮箱地址")

    def _start_new_account(self) -> None:
        self.current_account_id = None
        self.store.set_current(None)
        self.client = None
        self.account_id_var.set(f"")
        self.client_id_var.set(CLIENT_ID_DEFAULT)
        self.refresh_token_var.set(f"")
        self._passive_account_selection = None
        self._suppress_account_select = True
        try:
            self.account_tree.selection_remove(self.account_tree.selection())
        finally:
            self._suppress_account_select = False
        self._load_empty_state(f"暂无本地邮件\n填写凭证后点击「拉取邮件」")
        self.account_search_var.set(f"")
        self.token_entry.focus_set()
        self._set_status(f"新账户：填写 Client ID / Refresh Token 后拉取。")

    def _folder_key(self) -> str | None:
        return FOLDER_LOOKUP.get(self.folder_var.get())

    def _load_account_cache(self, account_id: str) -> None:
        cache = self.store.load_cache(account_id, self._folder_key())
        self._list_generation += 1
        self._detail_generation += 1
        self._page = 0
        self._has_more = False
        self._loading_list = False
        self._selected_id = None
        self._mail_rows = {}
        self._mail_order = []
        self._cached_details = {}
        for item in cache["mails"]:
            mail_id = str(item.get("id"))
            if not mail_id or mail_id in self._mail_rows:
                continue
            self._mail_rows[mail_id] = item
            self._mail_order.append(mail_id)
        self._sort_mail_order()
        for key, value in cache["details"].items():
            if isinstance(value, dict) and isinstance(value.get("detail"), dict):
                self._cached_details[str(key)] = value
        self._cache_updated_at = cache["updated_at"]
        # if self.filter_var.get():
        #     self.filter_var.set(f"")
        self._rebuild_tree()
        self._clear_detail(f"从左侧列表选择一封邮件，即可查看详情。")
        self.load_more_button.state(["disabled"])
        updated = format_received(cache["updated_at"]) if cache["updated_at"] else f""
        self._set_load_more_visible(False)
        if self._mail_order:
            suffix = f"更新于 {updated}" if updated else f"本地历史"
            self._set_footer(f"本地缓存 · {suffix}")
            self._set_status(f"已载入本地缓存（{len(self._mail_order)} 封）。")
        else:
            self.empty_label.configure(text=f"该账户暂无本地邮件\n点击「拉取邮件」获取")
            self.empty_label.place(relx=0.5, rely=0.38, anchor=f"center")
            self._set_footer(f"暂无本地缓存")
            self._set_status(f"该账户暂无本地缓存，点击「拉取邮件」获取。")

    def _load_empty_state(self, message: str) -> None:
        self._list_generation += 1
        self._detail_generation += 1
        self._page = 0
        self._has_more = False
        self._loading_list = False
        self._selected_id = None
        self._mail_rows = {}
        self._mail_order = []
        self._cached_details = {}
        self._cache_updated_at = f""
        self.tree.delete(*self.tree.get_children())
        self.empty_label.configure(text=message)
        self.empty_label.place(relx=0.5, rely=0.38, anchor=f"center")
        self._clear_detail(f"从左侧列表选择一封邮件，即可查看详情。")
        self.count_var.set(f"未加载")
        self.page_label.configure(text=f"")
        self._set_footer(f"暂无邮件")
        self.load_more_button.state(["disabled"])
        self._set_load_more_visible(False)

    def _set_load_more_visible(self, visible: bool) -> None:
        if visible:
            if not self.load_more_button.winfo_manager():
                self.load_more_button.pack(side=f"right")
        else:
            self.load_more_button.pack_forget()

    def _sort_mail_order(self) -> None:
        self._mail_order.sort(
            key=lambda mail_id: _mail_time_key(self._mail_rows.get(mail_id, {})),
            reverse=True)

    def _save_cache(self) -> None:
        if not self.current_account_id:
            return
        mails = [self._mail_rows[mid] for mid in self._mail_order if mid in self._mail_rows]
        if self.store.save_cache(
            self.current_account_id, self._folder_key(), mails, self._cached_details
        ):
            self._cache_updated_at = now_iso()

    def _sync_account_after_request(self) -> None:
        """token 轮换后只更新 token；账户 ID 与缓存文件名保持固定。"""
        if self.client is None or not self.current_account_id:
            return
        token = self.client.refresh_token
        if token != self.refresh_token_var.get():
            self.refresh_token_var.set(token)
        account = self.store.update_token(self.current_account_id, token)
        if account is None:
            return
        self.refresh_token_var.set(account["refresh_token"])

    # ------------------------------------------------------------
    # 列表：刷新 / 分页 / 无限滚动 / 筛选
    # ------------------------------------------------------------

    def refresh_list(self) -> None:
        client_id = self.client_id_var.get().strip()
        refresh_token = normalize_token(self.refresh_token_var.get())
        self.refresh_token_var.set(refresh_token)

        if not client_id:
            messagebox.showwarning(f"缺少 Client ID", f"请填写 Microsoft OAuth 的 Client ID。",
                                   parent=self)
            self.client_id_entry.focus_set()
            return
        if not refresh_token:
            messagebox.showwarning(f"缺少 Refresh Token", f"请填写 Microsoft 账号的 Refresh Token。",
                                   parent=self)
            self.token_entry.focus_set()
            return

        current = self.store.get(self.current_account_id)
        same_account = (
            current is not None
            and current["client_id"] == client_id
            and current["refresh_token"] == refresh_token
        )

        self.client = GraphMailClient(client_id, refresh_token)
        self._refresh_context = {
            "client_id": client_id,
            "previous_id": self.current_account_id,
            "new_account": not same_account,
        }
        self._list_generation += 1
        self._detail_generation += 1
        self._page = 0
        self._has_more = True
        self._loading_list = False
        self._selected_id = None

        if not same_account:
            # 新账户：先清空视图；成功后自动入库，失败则恢复上一个账户
            self._mail_rows = {}
            self._mail_order = []
            self._cached_details = {}
            self.tree.delete(*self.tree.get_children())
            self.empty_label.configure(text=f"正在验证账户…")
            self.empty_label.place(relx=0.5, rely=0.38, anchor=f"center")
            self._clear_detail(f"正在验证新账户…")
            self._update_count_label()

        self._set_footer(f"正在加载第 1 页…")
        self._set_status(f"正在拉取第 1 页…")
        self._load_next_page()

    def _load_next_page(self) -> None:
        client = self.client
        if client is None:
            self._set_status(f"请先填写凭证并点击「拉取邮件」。")
            return
        if self._loading_list or not self._has_more:
            return

        try:
            page_size = int(self.page_size_var.get())
        except ValueError:
            page_size = DEFAULT_PAGE_SIZE

        page = self._page + 1
        folder = FOLDER_LOOKUP.get(self.folder_var.get())
        generation = self._list_generation

        self._loading_list = True
        self.load_more_button.state(["disabled"])
        self._set_footer(f"正在加载第 {page} 页…")
        self._set_status(f"正在拉取第 {page} 页（每页 {page_size} 封）…")

        self._run_in_thread(
            lambda: client.list_messages(page=page, page_size=page_size, folder=folder),
            on_success=lambda payload: self._on_page_loaded(generation, page, page_size, payload),
            on_error=lambda exc: self._on_page_failed(generation, exc),
        )

    def _on_page_loaded(
        self, generation: int, page: int, page_size: int, payload: dict[str, Any]
    ) -> None:
        if self._closing or generation != self._list_generation:
            return
        self._loading_list = False
        self._page = page

        items = [
            item for item in (payload.get("value") or [])
            if isinstance(item, dict) and item.get("id")
        ]

        context = self._refresh_context
        if page == 1 and context is not None:
            token = self.client.refresh_token if self.client is not None else normalize_token(
                self.refresh_token_var.get())
            account, _action = self.store.upsert_account(
                client_id=context["client_id"], refresh_token=token, source=f"manual")
            account_changed = account["id"] != self.current_account_id
            self.current_account_id = account["id"]
            self.store.set_current(account["id"])
            self.account_id_var.set(account["id"])
            self.refresh_token_var.set(account["refresh_token"])
            if self.client is not None:
                self.client.refresh_token = account["refresh_token"]
            self._refresh_context = None
            if context["new_account"]:
                self.account_search_var.set(f"")
            if account_changed:
                # 账户已有历史缓存时先载入，再合并本页结果
                self._load_account_cache(account["id"])
                self._page = page
            self._refresh_accounts(select=account["id"])

        for item in items:
            mail_id = str(item["id"])
            if mail_id not in self._mail_rows:
                self._mail_order.append(mail_id)
            self._mail_rows[mail_id] = item

        self._sort_mail_order()
        self._rebuild_tree()
        has_next_link = bool(payload.get("@odata.nextLink"))
        self._has_more = bool(items) and (has_next_link or len(items) >= page_size)

        if self._has_more:
            self.load_more_button.state(["!disabled"])
            self._set_footer(f"已加载 {len(self._mail_rows)} 封 · 滚动到底部继续加载")
        else:
            self.load_more_button.state(["disabled"])
            self._set_footer(f"已加载全部邮件（{len(self._mail_rows)} 封）")
        self._set_load_more_visible(self._has_more)

        if self._selected_id is None and self._current_detail is None:
            set_text(self.body_text, f"从左侧列表选择一封邮件，即可查看详情。")

        self._set_status(f"第 {page} 页加载完成，本次 {len(items)} 封。")
        self._save_cache()
        self.after(120, self._auto_load_if_not_scrollable)

    def _on_page_failed(self, generation: int, exc: Exception) -> None:
        if self._closing or generation != self._list_generation:
            return
        self._loading_list = False
        message = str(exc)

        context = self._refresh_context
        if self._page == 0 and context is not None and context["new_account"]:
            self._refresh_context = None
            previous = self.store.get(context["previous_id"])
            if previous is not None:
                self._activate_account(previous)
                self._set_status(f"新账户验证失败，已恢复上一个账户：{message}")
                messagebox.showerror(f"拉取邮件失败", message, parent=self)
                return

        self.load_more_button.state(["!disabled"] if self._has_more else ["disabled"])
        self._set_load_more_visible(self._has_more)
        self._set_footer(f"加载失败，当前显示本地缓存" if self._mail_rows else f"加载失败")
        self._set_status(f"加载失败：{message}")
        if self._page == 0:
            if not self._mail_rows:
                self.empty_label.configure(text=f"加载失败\n{message}")
                self.empty_label.place(relx=0.5, rely=0.38, anchor=f"center")
            messagebox.showerror(f"拉取邮件失败", message, parent=self)

    def _rebuild_tree(self) -> None:
        """按 _mail_order 重建列表（用于追加分页与关键字筛选）。"""
        selection = self.tree.selection()
        keep = selection[0] if selection else None

        self.tree.delete(*self.tree.get_children())
        keyword = self.filter_var.get().strip().lower()
        visible = 0
        for mail_id in self._mail_order:
            item = self._mail_rows.get(mail_id)
            if item is None:
                continue
            sender = ((item.get("sender") or {}).get("emailAddress") or {})
            sender_name = str(sender.get("name") or f"")
            sender_address = str(sender.get("address") or f"")
            subject = str(item.get("subject") or f"(无主题)")
            haystack = f"{sender_name} {sender_address} {subject}".lower()
            if keyword and keyword not in haystack:
                continue

            tags = [f"odd" if visible % 2 else f"even"]
            unread = not item.get("isRead", True)
            if unread:
                tags.append(f"unread")
            prefix = f"● " if unread else f""
            self.tree.insert(
                "",
                f"end",
                iid=mail_id,
                values=(
                    format_list_time(item.get("receivedDateTime")),
                    sender_name or sender_address or f"—",
                    f"{prefix}{subject}",
                ),
                tags=tuple(tags),
            )
            visible += 1

        if keep and self.tree.exists(keep):
            self.tree.selection_set(keep)
        self._update_count_label(visible if keyword else None)

        if visible:
            self.empty_label.place_forget()
        else:
            hint = f"没有匹配的邮件" if keyword else f"暂无邮件\n填写凭证后点击「拉取邮件」"
            self.empty_label.configure(text=hint)
            self.empty_label.place(relx=0.5, rely=0.38, anchor=f"center")

    def _update_count_label(self, filtered: int | None = None) -> None:
        total = len(self._mail_rows)
        if total == 0:
            self.count_var.set(f"未加载")
            self.page_label.configure(text=f"")
            return
        if filtered is None:
            self.count_var.set(f"{total} 封")
        else:
            self.count_var.set(f"筛选 {filtered} / {total} 封")
        if self._page > 0:
            self.page_label.configure(text=f"第 {self._page} 页 · 已加载 {total} 封")
        else:
            self.page_label.configure(text=f"本地缓存 · {total} 封")

    def _on_tree_scroll(self, *args: str) -> None:
        self.tree.yview(*args)
        self._schedule_bottom_check()

    def _schedule_bottom_check(self) -> None:
        if self._closing:
            return
        if self._bottom_check_id is not None:
            try:
                self.after_cancel(self._bottom_check_id)
            except tk.TclError:
                pass
        self._bottom_check_id = self.after(80, self._check_bottom_reached)

    def _check_bottom_reached(self) -> None:
        self._bottom_check_id = None
        if self._loading_list or not self._has_more or self.client is None:
            return
        try:
            _, bottom = self.tree.yview()
        except tk.TclError:
            return
        if bottom >= 0.98:
            self._load_next_page()

    def _auto_load_if_not_scrollable(self) -> None:
        """列表未填满视口时继续补页，避免小结果集无法触发滚动。"""
        if self._closing or self._loading_list or not self._has_more:
            return
        try:
            _, bottom = self.tree.yview()
        except tk.TclError:
            return
        if bottom >= 0.999:
            self._load_next_page()

    def _on_folder_changed(self, _event: tk.Event | None = None) -> None:
        """切换文件夹只读该文件夹的本地缓存，不自动联网。"""
        if self.current_account_id:
            self._load_account_cache(self.current_account_id)
            self._set_status(f"已切换文件夹（本地缓存），点击「拉取邮件」联网更新。")

    def _on_page_size_changed(self, _event: tk.Event | None = None) -> None:
        self.store.prefs["page_size"] = int(self.page_size_var.get())
        self.store.save_settings()
        self._set_status(f"每页数量已更新，下次拉取生效。")

    # ------------------------------------------------------------
    # 详情
    # ------------------------------------------------------------

    def _on_tree_select(self, _event: tk.Event | None = None) -> None:
        selection = self.tree.selection()
        if not selection:
            return
        mail_id = selection[0]
        if mail_id == self._selected_id:
            return

        item = self._mail_rows.get(mail_id)
        if item is None:
            return

        self._selected_id = mail_id
        self._detail_generation += 1

        cached = self._cached_details.get(mail_id)
        if cached is not None:
            detail = cached.get("detail") or {}
            folder_name = str(cached.get("folder") or f"")
            self._render_detail(detail, folder_name)
            self._set_status(f"已从本地缓存加载邮件详情。")
            return

        client = self.client
        if client is None:
            self._show_detail_loading(item)
            set_text(self.body_text, f"缺少可用凭证，无法联网获取详情。")
            self._set_status(f"缺少可用凭证，无法联网获取详情。")
            return

        generation = self._detail_generation
        self._show_detail_loading(item)
        self._set_status(f"正在加载邮件详情…")

        def work() -> tuple[dict[str, Any], str]:
            detail = client.get_message(mail_id)
            folder_name = f""
            folder_id = detail.get("parentFolderId") or item.get("parentFolderId")
            if folder_id:
                try:
                    folder_name = client.get_folder_name(str(folder_id))
                except GraphError:
                    folder_name = f""
            return detail, folder_name

        self._run_in_thread(
            work,
            on_success=lambda result: self._on_detail_loaded(generation, mail_id, result),
            on_error=lambda exc: self._on_detail_failed(generation, mail_id, exc),
        )

    def _show_detail_loading(self, item: dict[str, Any]) -> None:
        self._current_detail = None
        self._current_body = f""
        self._current_html = f""
        self._current_links = []

        self.meta_vars["subject"].set(str(item.get("subject") or f"(无主题)"))
        self.meta_vars["from"].set(format_address(item.get("sender")))
        for key in ("to", "cc", "received", "folder", "message_id"):
            self.meta_vars[key].set(f"")
        self.meta_vars["received"].set(format_received(item.get("receivedDateTime")))

        set_text(self.body_text, f"正在加载正文…")
        set_text(self.links_text, f"正在加载链接…")
        set_text(self.html_text, f"正在加载 HTML…")

    def _render_detail(self, detail: dict[str, Any], folder_name: str) -> None:
        self._current_detail = detail
        plain, raw_html, links = extract_body(detail)

        preview = str(detail.get("bodyPreview") or f"")
        self._current_body = plain or preview or f"(正文为空)"
        self._current_html = raw_html
        self._current_links = links

        self.meta_vars["subject"].set(str(detail.get("subject") or f"(无主题)"))
        self.meta_vars["from"].set(format_address(detail.get("from") or detail.get("sender")))
        self.meta_vars["to"].set(format_address_list(detail.get("toRecipients")))
        self.meta_vars["cc"].set(format_address_list(detail.get("ccRecipients")))
        self.meta_vars["received"].set(format_received(detail.get("receivedDateTime")))
        self.meta_vars["folder"].set(folder_name or f"—")
        self.meta_vars["message_id"].set(str(detail.get("internetMessageId") or f"—"))

        set_text(self.body_text, self._current_body)
        set_text(self.links_text, f"\n\n".join(links) if links else f"（正文中未发现链接）")
        set_text(self.html_text, raw_html or f"（该邮件正文不是 HTML）")

    def _on_detail_loaded(
        self, generation: int, mail_id: str, result: tuple[dict[str, Any], str]
    ) -> None:
        if self._closing or generation != self._detail_generation or mail_id != self._selected_id:
            return

        detail, folder_name = result
        self._cached_details[mail_id] = {"detail": detail, "folder": folder_name}
        self._render_detail(detail, folder_name)

        suffix = f" · 含 {len(self._current_links)} 个链接" if self._current_links else f""
        self._set_status(f"邮件详情加载完成{suffix}。")
        self._sync_account_after_request()
        self._update_account_from_detail(detail)
        self._save_cache()

    def _update_account_from_detail(self, detail: dict[str, Any]) -> None:
        """toRecipients[0].address -> 账户邮箱/默认名；仅详情请求时触发。"""
        if not self.current_account_id:
            return
        recipients = detail.get(f"toRecipients")
        if not isinstance(recipients, list) or not recipients:
            return
        first = recipients[0]
        if not isinstance(first, dict):
            return
        address = ((first.get(f"emailAddress") or {}).get(f"address"))
        if not isinstance(address, str):
            return
        changed, message = self.store.update_email_from_recipient(
            self.current_account_id, address)
        if changed:
            self._refresh_accounts(select=self.current_account_id)
        if message:
            self._set_status(message)

    def _on_detail_failed(self, generation: int, mail_id: str, exc: Exception) -> None:
        if self._closing or generation != self._detail_generation or mail_id != self._selected_id:
            return
        self._current_detail = None
        self._current_body = f""
        self._current_html = f""
        self._current_links = []
        message = str(exc)
        set_text(self.body_text, f"加载失败：{message}")
        set_text(self.links_text, f"—")
        set_text(self.html_text, f"—")
        self._set_status(f"邮件详情加载失败：{message}")

    def _clear_detail(self, placeholder: str) -> None:
        for var in self.meta_vars.values():
            var.set(f"")
        self._current_detail = None
        self._current_body = f""
        self._current_html = f""
        self._current_links = []
        set_text(self.body_text, placeholder)
        set_text(self.links_text, f"（加载后显示链接）")
        set_text(self.html_text, f"（加载后显示 HTML 源码）")

    # ------------------------------------------------------------
    # 复制
    # ------------------------------------------------------------

    def _copy(self, text: str, what: str) -> None:
        content = text or f""
        if not content:
            self._set_status(f"没有可复制的内容（{what}）。")
            return
        copy_text(self, content)
        self._set_status(f"已复制{what}（{len(content)} 字符）。")

    def _copy_body(self) -> None:
        self._copy(self._current_body, f"正文")

    def _copy_html(self) -> None:
        self._copy(self._current_html, f"HTML 源码")

    def _copy_whole_mail(self) -> None:
        if self._current_detail is None:
            self._set_status(f"请先在列表中选择一封邮件。")
            return
        lines = [
            f"主题：{self.meta_vars['subject'].get()}",
            f"发件人：{self.meta_vars['from'].get()}",
            f"收件人：{self.meta_vars['to'].get()}",
            f"抄送：{self.meta_vars['cc'].get()}",
            f"时间：{self.meta_vars['received'].get()}",
            f"文件夹：{self.meta_vars['folder'].get()}",
            f"Message-ID：{self.meta_vars['message_id'].get()}",
            f"",
            f"------ 正文 ------",
            self._current_body,
        ]
        if self._current_links:
            lines.extend(["", f"------ 链接 ------", *self._current_links])
        self._copy("\n".join(lines), f"整封邮件")

    # ------------------------------------------------------------
    # 线程 / 状态 / 杂项
    # ------------------------------------------------------------

    def _run_in_thread(
        self,
        work: Callable[[], Any],
        *,
        on_success: Callable[[Any], None],
        on_error: Callable[[Exception], None],
    ) -> None:
        def runner() -> None:
            try:
                result = work()
            except Exception as exc:
                try:
                    self.after(0, lambda error=exc: on_error(error))
                except (RuntimeError, tk.TclError):
                    pass
                return
            try:
                self.after(0, lambda value=result: on_success(value))
            except (RuntimeError, tk.TclError):
                pass

        threading.Thread(target=runner, daemon=True).start()

    def _set_status(self, message: str) -> None:
        self.status_var.set(message)

    def _set_footer(self, message: str) -> None:
        self.footer_var.set(message)

    def _bind_shortcuts(self) -> None:
        for sequence in (f"<Command-r>", f"<Control-r>"):
            self.bind(sequence, lambda _event: self.refresh_list())
        for sequence in (f"<Command-f>", f"<Control-f>"):
            self.bind(sequence, lambda _event: self._open_find_for_active_tab())
        for sequence in (f"<Command-l>", f"<Control-l>"):
            self.bind(sequence, lambda _event: self.filter_entry.focus_set())
        for sequence in (f"<Command-i>", f"<Control-i>"):
            self.bind(sequence, lambda _event: self._import_accounts())
        for sequence in (
            f"<Command-comma>", f"<Control-comma>",
            f"<Command-,>", f"<Control-,>",
        ):
            self.bind(sequence, lambda _event: self._open_settings())

    def _open_find_for_active_tab(self) -> None:
        """对当前选中的详情标签页（正文 / 链接 / HTML）打开查找栏。"""
        texts = (self.body_text, self.links_text, self.html_text)
        try:
            index = self.notebook.index(self.notebook.select())
        except tk.TclError:
            return
        if not 0 <= index < len(texts):
            return
        find_bar = self._find_bars.get(texts[index])
        if find_bar is not None:
            find_bar.show()

    def _center_window(self) -> None:
        self.update_idletasks()
        width, height = 1280, 820
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        x = max((screen_width - width) // 2, 0)
        y = max((screen_height - height) // 3, 0)
        self.geometry(f"{width}x{height}+{x}+{y}")

    def _on_close(self) -> None:
        self._closing = True
        self._hide_account_tip()
        self.destroy()


# ================================================================
# ⑦ 入口
# ================================================================

def enable_windows_dpi_awareness() -> None:
    """Windows 下启用 DPI 感知，避免高分屏字体 / 控件模糊。"""
    if platform.system() != f"Windows":
        return
    try:
        import ctypes
    except ImportError:
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def main() -> None:
    enable_windows_dpi_awareness()
    app = MailApp()
    app.mainloop()


if __name__ == f"__main__":
    main()
