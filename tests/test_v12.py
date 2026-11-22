# -*- coding: utf-8 -*-
"""v1.2 测试：Windows 凭据、代理配置、模式路由、Outlook 桥接契约。"""
import os
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "mail_app"))

import config as cfgmod  # noqa: E402
import logging_setup  # noqa: E402
import net_setup  # noqa: E402


class TestNetSetup(unittest.TestCase):
    def setUp(self):
        self._saved = {k: os.environ.get(k) for k in
                       ("HTTP_PROXY", "HTTPS_PROXY", "NO_PROXY", "http_proxy", "https_proxy", "no_proxy")}

    def tearDown(self):
        for k, v in self._saved.items():
            if v is None:
                os.environ.pop(k, None)
            else:
                os.environ[k] = v

    def test_windows_user(self):
        user = net_setup.current_windows_user()
        self.assertTrue(user)

    def test_windows_credentials(self):
        cred = net_setup.WindowsCredentials()
        self.assertEqual(cred.type, "windows")
        self.assertEqual(cred.password, "")
        from exchangelib.credentials import BaseCredentials
        self.assertIsInstance(cred, BaseCredentials)

    def test_proxy_none(self):
        cfg = {"proxy": {"mode": "none"}, "server": {}}
        summary = net_setup.apply_network(cfg)
        self.assertEqual(os.environ.get("NO_PROXY"), "*")
        self.assertNotIn("HTTP_PROXY", os.environ)
        self.assertEqual(summary["mode"], "none")

    def test_proxy_manual_no_auth(self):
        cfg = {"proxy": {"mode": "manual", "url": "http://proxy.test:8080", "auth_follow": False},
               "server": {"auth_type": "windows"}}
        summary = net_setup.apply_network(cfg)
        self.assertEqual(os.environ["HTTP_PROXY"], "http://proxy.test:8080")
        self.assertEqual(os.environ["HTTPS_PROXY"], "http://proxy.test:8080")
        self.assertIn("proxy.test", summary["effective"])
        self.assertEqual(summary["auth"], "none")

    def test_proxy_manual_bypass(self):
        cfg = {"proxy": {"mode": "manual", "url": "proxy.test:3128", "auth_follow": False,
                         "bypass_local": True}, "server": {}}
        net_setup.apply_network(cfg)
        self.assertTrue(os.environ["HTTP_PROXY"].startswith("http://proxy.test:3128"))
        self.assertIn("localhost", os.environ.get("NO_PROXY", ""))

    def test_proxy_manual_requires_url(self):
        cfg = {"proxy": {"mode": "manual", "url": ""}, "server": {}}
        with self.assertRaises(ValueError):
            net_setup.apply_network(cfg)

    def test_proxy_auth_url_insertion(self):
        url = net_setup._insert_proxy_auth("http://proxy.test:8080", "CONTOSO\\user", "p@ss:word")
        self.assertIn("CONTOSO\\user", url)  # 反斜杠为 URL userinfo 合法字符，保留原样
        self.assertIn("p%40ss%3Aword", url)
        self.assertTrue(url.startswith("http://"))
        self.assertIn("@proxy.test:8080", url)

    def test_system_proxies_readable(self):
        proxies = net_setup.system_proxies()
        self.assertIsInstance(proxies, dict)


class TestZV12Api(unittest.TestCase):
    """命名 Z 前缀确保最后执行（会重定向配置路径）。"""

    @classmethod
    def setUpClass(cls):
        logging_setup.setup_logging(debug=False, console=False)
        cls._tmp = tempfile.TemporaryDirectory()
        cfgmod.CONFIG_PATH = Path(cls._tmp.name) / "config.json"
        import mail_features as mf
        cls._mf = mf
        mf._store_singleton = mf.LocalStore(Path(cls._tmp.name) / "v12.db")
        from api import Api
        cls.api = Api()

    @classmethod
    def tearDownClass(cls):
        if cls._mf._store_singleton is not None:
            cls._mf._store_singleton.close()
        cls._mf._store_singleton = None
        cls._tmp.cleanup()

    def test_state_has_v12_fields(self):
        r = self.api.get_state()
        self.assertTrue(r["ok"])
        d = r["data"]
        self.assertIn(d["mode"], ("ews", "outlook"))
        self.assertIn("setup_done", d)
        self.assertTrue(d["windows_user"])
        self.assertIn("system_proxies", d["proxy_info"])
        self.assertRegex(d["version"], r"^\d+\.\d+\.\d+$")

    def test_default_auth_windows(self):
        cfg = cfgmod.load_config()
        self.assertEqual(cfg["server"]["auth_type"], "windows")
        self.assertEqual(cfg["proxy"]["mode"], "system")

    def test_set_mode(self):
        r = self.api.set_mode("outlook")
        self.assertTrue(r["ok"])
        self.assertEqual(self.api._mode, "outlook")
        self.assertIs(self.api.svc, self.api.bridge)
        self.assertIs(self.api.runner.svc, self.api.bridge)
        self.assertIs(self.api.scheduler.svc, self.api.bridge)
        r2 = self.api.set_mode("ews")
        self.assertTrue(r2["ok"])
        self.assertIs(self.api.svc, self.api.ews)
        bad = self.api.set_mode("imap")
        self.assertFalse(bad["ok"])

    def test_setup_flags(self):
        self.assertTrue(self.api.complete_setup()["ok"])
        self.assertTrue(cfgmod.load_config()["connection"]["setup_done"])
        self.assertTrue(self.api.reopen_welcome()["ok"])
        self.assertFalse(cfgmod.load_config()["connection"]["setup_done"])

    def test_proxy_settings_api(self):
        r = self.api.save_proxy_settings({"mode": "manual", "url": "http://p.test:8080",
                                          "auth_follow": True, "bypass_local": True})
        self.assertTrue(r["ok"])
        self.assertEqual(cfgmod.load_config()["proxy"]["url"], "http://p.test:8080")
        bad = self.api.save_proxy_settings({"mode": "manual", "url": ""})
        self.assertFalse(bad["ok"])
        bad2 = self.api.save_proxy_settings({"mode": "socks"})
        self.assertFalse(bad2["ok"])
        applied = self.api.apply_proxy()
        self.assertTrue(applied["ok"])
        self.api.save_proxy_settings({"mode": "none"})
        self.api.apply_proxy()

    def test_bridge_oof_unsupported(self):
        self.api.set_mode("outlook")
        r = self.api.get_oof()
        self.assertFalse(r["ok"])
        self.assertIn("桥接", r["error"])
        self.api.set_mode("ews")

    def test_bridge_not_connected_errors(self):
        self.api.set_mode("outlook")
        r = self.api.get_messages("inbox")
        self.assertFalse(r["ok"])
        self.assertIn("Outlook", r["error"])
        self.api.set_mode("ews")

    def test_ews_windows_connect_path(self):
        """Windows 认证 + 假服务器：应走到网络/认证错误而非缺密码错误。"""
        self.api.save_settings({"email": "test@contoso.com", "server": "127.0.0.1",
                                "auth_type": "windows", "verify_ssl": False})
        r = self.api.connect()
        self.assertFalse(r["ok"])
        self.assertNotIn("未设置密码", r["error"])


class TestOutlookBridgeContract(unittest.TestCase):
    def test_interface_parity(self):
        from outlook_bridge import OutlookBridge
        from ews_service import EwsService
        required = ["connected", "connect", "disconnect", "folder_tree", "quick_folders",
                    "resolve_folder", "create_folder", "get_messages", "get_message", "search",
                    "send_mail", "reply_mail", "forward_mail", "mark_read", "set_flag",
                    "set_categories", "move_message", "copy_message", "delete_message",
                    "bulk_action", "save_attachments", "export_eml", "message_headers",
                    "sender_stats", "stats", "mark_junk", "get_oof", "set_oof"]
        for name in required:
            self.assertTrue(hasattr(OutlookBridge, name), f"桥接缺少接口 {name}")
            self.assertTrue(hasattr(EwsService, name), f"EWS 缺少接口 {name}")

    def test_detect_without_outlook(self):
        """无 Outlook 环境：探测应给出友好错误而非崩溃。"""
        from outlook_bridge import OutlookBridge
        bridge = OutlookBridge()
        try:
            result = bridge.detect_stores()
            self.assertIn("stores", result)
        except ConnectionError as exc:
            self.assertTrue(str(exc))
        except Exception as exc:
            self.fail(f"探测抛出非预期异常类型: {type(exc).__name__}: {exc}")


if __name__ == "__main__":
    unittest.main(verbosity=2)
