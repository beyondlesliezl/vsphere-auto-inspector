# -*- coding: utf-8 -*-
"""浏览器生命周期管理：多站点 Cookie 持久化、--cdp auto 本地 Chrome 复用、免密恢复与登录。"""
import getpass
import os
import time
from contextlib import contextmanager
from pathlib import Path
from urllib.parse import urlparse

from playwright.sync_api import sync_playwright

from .config import L, log, sanitize_filename


def resolve_session_path(vc_url: str, custom_path: str | None, base_dir: Path) -> Path:
    """按 vCenter 站点 IP/域名生成独立的 storage-state 文件路径。"""
    if custom_path:
        p = Path(custom_path)
        p.parent.mkdir(parents=True, exist_ok=True)
        return p
    parsed = urlparse(vc_url if "://" in vc_url else f"https://{vc_url}")
    host_key = sanitize_filename(parsed.netloc or parsed.path or "default")
    sess_dir = base_dir / ".sessions"
    sess_dir.mkdir(parents=True, exist_ok=True)
    return sess_dir / f"state_{host_key}.json"


def resolve_cdp_endpoint(cdp_arg: str) -> str:
    """解析 --cdp 参数。auto 会自动读取本机 Chrome 的 DevToolsActivePort。"""
    if cdp_arg.lower() != "auto":
        return cdp_arg
    dap = Path(os.environ.get("LOCALAPPDATA", "")) / "Google" / "Chrome" / "User Data" / "DevToolsActivePort"
    if not dap.exists():
        raise RuntimeError(
            f"未找到 Chrome 远程调试文件 {dap}。\n"
            "请在 Chrome 中打开 chrome://inspect/#remote-debugging 并开启远程调试，或改用 --cdp http://127.0.0.1:9222"
        )
    lines = [l.strip() for l in dap.read_text(encoding="utf-8").splitlines() if l.strip()]
    return f"ws://127.0.0.1:{lines[0]}{lines[1]}"


class SessionManager:
    def __init__(self, page, ctx, base_url: str, session_path: Path | None, args):
        self.page = page
        self.ctx = ctx
        self.base = base_url.rstrip("/")
        self.session_path = session_path
        self.args = args

    def logged_in(self) -> bool:
        return self.page.locator(f"input[placeholder*='{L['search_ph']}']:visible").count() > 0

    def save(self):
        if self.session_path and not self.args.no_session:
            try:
                self.session_path.parent.mkdir(parents=True, exist_ok=True)
                self.ctx.storage_state(path=str(self.session_path))
                log(f"已保存站点会话 Cookie：{self.session_path}")
            except Exception as e:
                log(f"保存会话 Cookie 失败（不影响主流程）：{e}")

    def _goto_with_retry(self, url: str, attempts: int = 3):
        """首次启动 Chrome 访问 VPN/内网站点时常见瞬时 net::ERR_NETWORK_CHANGED，自动重试。"""
        transient = (
            "ERR_NETWORK_CHANGED",
            "ERR_CONNECTION_RESET",
            "ERR_ABORTED",
            "ERR_TIMED_OUT",
            "ERR_NAME_NOT_RESOLVED",
        )
        for i in range(1, attempts + 1):
            try:
                self.page.goto(url, wait_until="domcontentloaded", timeout=60000)
                return
            except Exception as e:
                msg = str(e)
                if i < attempts and any(code in msg for code in transient):
                    log(f"首次打开页面遇到瞬时网络抖动（{msg.splitlines()[0]}），1.5 秒后第 {i + 1}/{attempts} 次重试……")
                    time.sleep(1.5)
                    continue
                raise

    def ensure_logged_in(self):
        pg = self.page
        if self.logged_in():
            log("当前页面已处于登录状态。")
            self.save()
            return

        self._goto_with_retry(f"{self.base}/ui")

        # 如果加载了历史站点 Cookie，静默等待最多 15 秒尝试免密恢复
        if self.session_path and self.session_path.exists() and not self.args.no_session and not self.args.reset_session:
            log(f"检测到站点会话文件 {self.session_path.name}，尝试免密恢复登录……")
            deadline = time.time() + 15
            while time.time() < deadline:
                if self.logged_in():
                    log("免密会话恢复成功！")
                    self.save()
                    return
                if pg.locator("input#username:visible").count() > 0:
                    log("站点会话已过期，需要重新登录。")
                    break
                time.sleep(0.8)

        if self.logged_in():
            self.save()
            return

        user = os.environ.get("VC_USER") or input("vCenter 用户名（如 administrator@vsphere.local）：").strip()
        pwd = os.environ.get("VC_PASS") or getpass.getpass("vCenter 密码（输入时不显示）：")

        deadline = time.time() + 45
        while time.time() < deadline:
            if self.logged_in():
                self.save()
                return
            if pg.locator("input#username:visible").count() > 0:
                pg.fill("input#username", user)
                pg.fill("input#password", pwd)
                pg.click("#submit")
                try:
                    pg.locator(f"input[placeholder*='{L['search_ph']}']:visible").first.wait_for(timeout=60000)
                    self.save()
                    return
                except Exception:
                    break
            time.sleep(1.0)

        if not self.logged_in():
            input("自动登录未成功。请在弹出的浏览器里手动登录，登录完成后回到这里按回车继续……")
        if self.logged_in():
            self.save()


@contextmanager
def open_vcenter_browser(args, session_path: Path | None):
    """统一管理 Playwright 浏览器上下文（支持 --cdp 复用本地 Chrome 与独立启动）。"""
    vc_host = urlparse(args.vc if "://" in args.vc else f"https://{args.vc}").netloc
    with sync_playwright() as p:
        attached_cdp = False
        if args.cdp:
            endpoint = resolve_cdp_endpoint(args.cdp)
            log(f"正在通过 CDP 连接本机 Chrome：{endpoint}")
            browser = p.chromium.connect_over_cdp(endpoint, timeout=30000)
            attached_cdp = True
            page, ctx = None, None
            for c in browser.contexts:
                for pg in c.pages:
                    if vc_host and vc_host in (pg.url or ""):
                        page, ctx = pg, c
                        break
                if page:
                    break
            if page is None:
                ctx = browser.contexts[0] if browser.contexts else browser.new_context(ignore_https_errors=True)
                page = ctx.new_page()
            else:
                log(f"已复用本机已打开的标签页：{page.url}")
        else:
            try:
                browser = p.chromium.launch(channel=args.channel or None, headless=args.headless)
            except Exception as e:
                log(f"启动 {args.channel} 失败（{e}），改用自带 Chromium")
                browser = p.chromium.launch(headless=args.headless)

            ctx_kwargs = dict(
                ignore_https_errors=True,
                viewport={"width": args.width, "height": args.height},
                locale="zh-CN",
            )
            if session_path and session_path.exists() and not args.reset_session:
                ctx_kwargs["storage_state"] = str(session_path)
            ctx = browser.new_context(**ctx_kwargs)
            page = ctx.new_page()

        try:
            yield page, ctx, attached_cdp
        finally:
            if not attached_cdp:
                try:
                    browser.close()
                except Exception:
                    pass
