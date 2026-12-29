import json
import os
import socket
import sys
import threading
import time
import urllib.request
from pathlib import Path
from unittest import mock

CDP_DIR = Path(__file__).resolve().parents[2] / "cdp"
if str(CDP_DIR) not in sys.path:
    sys.path.insert(0, str(CDP_DIR))

import ai_companion_cdp_server as srv


def test_query_cdp_port_pid_finds_local_listener():
    sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    sock.bind(("127.0.0.1", 0))
    sock.listen(1)
    try:
        port = sock.getsockname()[1]
        pid = srv.CDPBridge._query_cdp_port_pid(port)
        assert pid == os.getpid()
    finally:
        sock.close()


def test_connect_reuses_live_cdp_even_when_hwnd_is_zero():
    bridge = srv.CDPBridge()
    fake_page = mock.MagicMock()
    fake_ctx = mock.MagicMock()
    fake_ctx.pages = [fake_page]
    fake_browser = mock.MagicMock()
    fake_browser.is_connected.return_value = True
    fake_browser.contexts = [fake_ctx]
    bridge._browser = fake_browser

    with (
        mock.patch.object(bridge, "_is_cdp_up", return_value=True),
        mock.patch.object(bridge, "_find_cdp_chrome_hwnd", return_value=0),
        mock.patch.object(bridge, "_launch_cdp_chrome") as launch_mock,
    ):
        got = bridge._connect(launch_if_down=True, target_url="https://web.whatsapp.com", minimized=True)
        assert got is fake_browser
        launch_mock.assert_not_called()


def test_launch_cdp_chrome_never_kills_live_cdp_without_force():
    bridge = srv.CDPBridge()
    with (
        mock.patch.object(bridge, "_is_cdp_up", return_value=True),
        mock.patch.object(srv.subprocess, "run") as run_mock,
        mock.patch.object(srv.subprocess, "Popen") as popen_mock,
    ):
        assert bridge._launch_cdp_chrome("https://web.whatsapp.com", minimized=True, force_restart=False) is True
        run_mock.assert_not_called()
        popen_mock.assert_not_called()


def test_health_does_not_block_while_worker_is_busy():
    started = threading.Event()
    release = threading.Event()

    def slow_ensure(_data):
        started.set()
        release.wait(timeout=3.0)
        return {"ok": True, "url": "https://web.whatsapp.com", "title": "WhatsApp", "hwnd": 0}

    server = srv.SingleInstanceHTTPServer(("127.0.0.1", 0), srv.Handler)
    port = server.server_address[1]
    t_srv = threading.Thread(target=server.serve_forever, daemon=True)
    t_srv.start()

    try:
        with (
            mock.patch.object(srv.BRIDGE, "ensure", side_effect=slow_ensure),
            mock.patch.object(srv.BRIDGE, "_is_cdp_up", return_value=True),
        ):
            post_res = {}

            def do_post():
                req = urllib.request.Request(
                    f"http://127.0.0.1:{port}/ensure",
                    data=b'{"companion":"whatsapp"}',
                    headers={"Content-Type": "application/json"},
                    method="POST",
                )
                opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
                with opener.open(req, timeout=5.0) as resp:
                    post_res["status"] = resp.status
                    post_res["body"] = json.loads(resp.read().decode("utf-8"))

            t_post = threading.Thread(target=do_post, daemon=True)
            t_post.start()
            assert started.wait(timeout=2.0)

            t0 = time.monotonic()
            opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
            with opener.open(f"http://127.0.0.1:{port}/health", timeout=1.0) as resp:
                elapsed = time.monotonic() - t0
                health = json.loads(resp.read().decode("utf-8"))
            assert resp.status == 200
            assert elapsed < 0.5
            assert health["ok"] is True
            assert health["cdp_up"] is True
            assert health["busy"] is True

            release.set()
            t_post.join(timeout=3.0)
            assert post_res["status"] == 200
            assert post_res["body"]["ok"] is True
    finally:
        server.shutdown()
        server.server_close()


def test_find_or_open_page_uses_pinned_target_id_first():
    bridge = srv.CDPBridge()
    page1 = mock.MagicMock()
    page1.is_closed.return_value = False
    page1.url = "https://gemini.google.com/app/chat1"
    page2 = mock.MagicMock()
    page2.is_closed.return_value = False
    page2.url = "https://gemini.google.com/app/chat2"

    fake_ctx = mock.MagicMock()
    fake_ctx.pages = [page1, page2]
    fake_browser = mock.MagicMock()
    fake_browser.contexts = [fake_ctx]

    def fake_tid(p):
        return "TID_1" if p is page1 else "TID_2"

    with (
        mock.patch.object(bridge, "_connect", return_value=fake_browser),
        mock.patch.object(bridge, "_get_page_target_id", side_effect=fake_tid),
        mock.patch.object(bridge, "_pick_current_page") as pick_mock,
    ):
        got = bridge._find_or_open_page("gemini", target_id="TID_2")
        assert got is page2
        assert bridge._active_pages["gemini"] is page2
        pick_mock.assert_not_called()


def test_pick_current_page_minimized_prefers_active_pages_over_json_list_order():
    bridge = srv.CDPBridge()
    page1 = mock.MagicMock()
    page2 = mock.MagicMock()
    bridge._active_pages["enterprise"] = page2

    with (
        mock.patch.object(bridge, "_order_pages_by_cdp_mru", return_value=[page1, page2]),
        mock.patch.object(bridge, "_ensure_tab_tracker"),
        mock.patch.object(bridge, "_is_cdp_chrome_foreground", return_value=False),
        mock.patch.object(bridge, "_find_cdp_chrome_hwnd", return_value=0),
        mock.patch.object(bridge, "_page_is_visible", return_value=False),
        mock.patch.object(bridge, "_get_page_last_active_at", return_value=0),
    ):
        got = bridge._pick_current_page("enterprise", [page1, page2])
        assert got is page2


def test_select_model_returns_target_id():
    bridge = srv.CDPBridge()
    page2 = mock.MagicMock()
    page2.url = "https://vertexaisearch.cloud.google.com/u/1/eu/home/cid/123"
    opt_loc = mock.MagicMock()
    opt_loc.count.return_value = 1
    btn_loc = mock.MagicMock()
    btn_loc.count.return_value = 1

    def fake_locator(sel):
        m = mock.MagicMock()
        if "Hydrogen" in sel or "menuitem" in sel or "text=" in sel:
            m.locator.return_value.first = opt_loc
        else:
            m.locator.return_value.first = btn_loc
        return m

    page2.locator.side_effect = fake_locator

    with (
        mock.patch.object(bridge, "_find_or_open_page", return_value=page2),
        mock.patch.object(bridge, "_get_page_target_id", return_value="TID_2"),
        mock.patch.object(bridge, "_find_composer", return_value=mock.MagicMock()),
    ):
        res = bridge.select_model({"companion": "enterprise", "model": "Gemini 4 Hydrogen", "target_id": "TID_2"})
        assert res["ok"] is True
        assert res["target_id"] == "TID_2"


def test_launch_cdp_chrome_waits_for_existing_process_instead_of_spawning():
    bridge = srv.CDPBridge()
    cdp_states = iter([False, False, True])

    with (
        mock.patch.object(bridge, "_is_cdp_up", side_effect=lambda: next(cdp_states, True)),
        mock.patch.object(bridge, "_has_cdp_chrome_process", return_value=True),
        mock.patch.object(srv.time, "sleep"),
        mock.patch.object(srv.subprocess, "Popen") as popen_mock,
    ):
        assert bridge._launch_cdp_chrome("https://web.whatsapp.com", minimized=True, force_restart=False) is True
        popen_mock.assert_not_called()


def test_find_or_open_page_waits_for_cold_launch_tab_instead_of_opening_duplicate():
    bridge = srv.CDPBridge()
    bridge._last_launch_ts = time.time()

    calls = {"n": 0}

    class TransitionPage:
        def is_closed(self):
            return False

        @property
        def url(self):
            calls["n"] += 1
            return "about:blank" if calls["n"] <= 2 else "https://web.whatsapp.com/"

    page = TransitionPage()
    fake_ctx = mock.MagicMock()
    fake_ctx.pages = [page]
    fake_browser = mock.MagicMock()
    fake_browser.contexts = [fake_ctx]

    with (
        mock.patch.object(bridge, "_connect", return_value=fake_browser),
        mock.patch.object(bridge, "_pick_current_page", return_value=page),
        mock.patch.object(srv.time, "sleep"),
    ):
        got = bridge._find_or_open_page("whatsapp", launch_if_down=True)
        assert got is page
        fake_ctx.new_page.assert_not_called()


def test_find_or_open_page_reuses_blank_tab_instead_of_new_page():
    bridge = srv.CDPBridge()
    blank_page = mock.MagicMock()
    blank_page.is_closed.return_value = False
    blank_page.url = "about:blank"

    fake_ctx = mock.MagicMock()
    fake_ctx.pages = [blank_page]
    fake_browser = mock.MagicMock()
    fake_browser.contexts = [fake_ctx]

    now = [1000.0]

    def fake_time():
        now[0] += 0.6
        return now[0]

    with (
        mock.patch.object(bridge, "_connect", return_value=fake_browser),
        mock.patch.object(bridge, "_ensure_tab_tracker"),
        mock.patch.object(srv.time, "time", side_effect=fake_time),
        mock.patch.object(srv.time, "sleep"),
    ):
        got = bridge._find_or_open_page("whatsapp", launch_if_down=False)
        assert got is blank_page
        blank_page.goto.assert_called_once_with("https://web.whatsapp.com", wait_until="domcontentloaded", timeout=35000)
        fake_ctx.new_page.assert_not_called()


def test_whatsapp_ready_reports_loading_then_ready_and_brings_to_front():
    bridge = srv.CDPBridge()
    wa_page = mock.MagicMock()
    wa_page.is_closed.return_value = False
    wa_page.url = "https://web.whatsapp.com/"

    fake_ctx = mock.MagicMock()
    fake_ctx.pages = [wa_page]
    fake_browser = mock.MagicMock()
    fake_browser.contexts = [fake_ctx]

    states = iter([
        {"auth_required": False, "search_visible": False, "chat_list_ready": False, "startup_loading": True},
        {"auth_required": False, "search_visible": True, "chat_list_ready": False, "startup_loading": False},
        {"auth_required": False, "search_visible": True, "chat_list_ready": True, "startup_loading": False},
    ])

    with (
        mock.patch.object(bridge, "_is_cdp_up", return_value=True),
        mock.patch.object(bridge, "_connect", return_value=fake_browser),
        mock.patch.object(bridge, "_pick_current_page", return_value=wa_page),
        mock.patch.object(bridge, "_inspect_whatsapp_state", side_effect=lambda _p: next(states)),
    ):
        r1 = bridge.whatsapp_ready({})
        assert r1 == {"ok": True, "ready": False, "auth_required": False, "stage": "loading"}
        r2 = bridge.whatsapp_ready({})
        assert r2 == {"ok": True, "ready": False, "auth_required": False, "stage": "syncing"}
        r3 = bridge.whatsapp_ready({})
        assert r3 == {"ok": True, "ready": True, "auth_required": False, "stage": "ready"}
        assert wa_page.bring_to_front.call_count == 3


def test_whatsapp_ready_detects_auth_required():
    bridge = srv.CDPBridge()
    wa_page = mock.MagicMock()
    wa_page.is_closed.return_value = False
    wa_page.url = "https://web.whatsapp.com/"

    fake_ctx = mock.MagicMock()
    fake_ctx.pages = [wa_page]
    fake_browser = mock.MagicMock()
    fake_browser.contexts = [fake_ctx]

    with (
        mock.patch.object(bridge, "_is_cdp_up", return_value=True),
        mock.patch.object(bridge, "_connect", return_value=fake_browser),
        mock.patch.object(bridge, "_pick_current_page", return_value=wa_page),
        mock.patch.object(
            bridge,
            "_inspect_whatsapp_state",
            return_value={"auth_required": True, "search_visible": False, "chat_list_ready": False, "startup_loading": False},
        ),
    ):
        res = bridge.whatsapp_ready({})
        assert res == {"ok": True, "ready": False, "auth_required": True, "stage": "auth_required"}


def test_wait_whatsapp_ready_waits_past_10s_until_hydrated():
    bridge = srv.CDPBridge()
    wa_page = mock.MagicMock()
    now = [0.0]

    def fake_time():
        now[0] += 3.0
        return now[0]

    call_count = [0]

    def fake_inspect(_page):
        call_count[0] += 1
        if call_count[0] <= 5:  # > 15s elapsed
            return {"auth_required": False, "search_visible": False, "chat_list_ready": False, "startup_loading": True}
        return {"auth_required": False, "search_visible": True, "chat_list_ready": True, "startup_loading": False}

    with (
        mock.patch.object(bridge, "_inspect_whatsapp_state", side_effect=fake_inspect),
        mock.patch.object(srv.time, "time", side_effect=fake_time),
        mock.patch.object(srv.time, "sleep"),
    ):
        ok, err = bridge._wait_whatsapp_ready(wa_page, timeout_s=90.0)
        assert ok is True
        assert err == ""
        wa_page.bring_to_front.assert_called_once()


def test_chat_jump_whatsapp_rejects_stale_composer_and_retries_until_header_switches():
    bridge = srv.CDPBridge()
    wa_page = mock.MagicMock()
    search_loc = mock.MagicMock()
    stale_composer = mock.MagicMock()
    new_composer = mock.MagicMock()

    header_state = {"current": "Contact A"}
    find_calls = {"n": 0}

    def fake_find(_page, sels, timeout_s=6.0):
        find_calls["n"] += 1
        if any("footer" in s for s in sels):
            return new_composer if header_state["current"] == "Contact B" else stale_composer
        return search_loc

    click_calls = {"n": 0}

    def fake_click(_page, _search_loc, _target, method="playwright"):
        click_calls["n"] += 1
        # Simulate first 2 click methods failing to switch away from Contact A
        if click_calls["n"] >= 3:
            header_state["current"] = "Contact B"
        return True

    with (
        mock.patch.object(bridge, "_wait_whatsapp_ready", return_value=(True, "")),
        mock.patch.object(bridge, "_get_whatsapp_active_chat_header", side_effect=lambda _p: header_state["current"]),
        mock.patch.object(bridge, "_whatsapp_get_side_titles", return_value=["Contact A"]),
        mock.patch.object(bridge, "_whatsapp_set_search_query", return_value=True),
        mock.patch.object(
            bridge,
            "_whatsapp_find_search_result",
            return_value={"matched": True, "title": "Contact B", "match_kind": "exact", "x": 10.0, "y": 20.0},
        ),
        mock.patch.object(bridge, "_whatsapp_click_search_result", side_effect=fake_click),
        mock.patch.object(bridge, "_find_first_visible", side_effect=fake_find),
        mock.patch.object(srv.time, "sleep"),
    ):
        res = bridge._chat_jump_whatsapp(wa_page, "Contact B", "", [], False, ready_timeout_s=10.0)
        assert res == {"ok": True}
        assert click_calls["n"] == 3
        assert header_state["current"] == "Contact B"


def test_chat_jump_whatsapp_never_sends_to_wrong_chat_when_switch_fails():
    bridge = srv.CDPBridge()
    wa_page = mock.MagicMock()
    search_loc = mock.MagicMock()
    stale_composer = mock.MagicMock()

    def fake_find(_page, sels, timeout_s=6.0):
        if any("footer" in s for s in sels):
            return stale_composer
        return search_loc

    with (
        mock.patch.object(bridge, "_wait_whatsapp_ready", return_value=(True, "")),
        mock.patch.object(bridge, "_get_whatsapp_active_chat_header", return_value="Contact A"),
        mock.patch.object(bridge, "_whatsapp_get_side_titles", return_value=["Contact A"]),
        mock.patch.object(bridge, "_whatsapp_set_search_query", return_value=True),
        mock.patch.object(
            bridge,
            "_whatsapp_find_search_result",
            return_value={"matched": True, "title": "Contact B", "match_kind": "exact", "x": 10.0, "y": 20.0},
        ),
        mock.patch.object(bridge, "_whatsapp_click_search_result", return_value=True),
        mock.patch.object(bridge, "_find_first_visible", side_effect=fake_find),
        mock.patch.object(bridge, "_insert_text_in_composer") as insert_mock,
        mock.patch.object(srv.time, "sleep"),
    ):
        res = bridge._chat_jump_whatsapp(wa_page, "Contact B", "secret payload", [], True, ready_timeout_s=10.0)
        assert res["ok"] is False
        assert res["error"] == "CHAT_SWITCH_NOT_CONFIRMED:Contact B"
        insert_mock.assert_not_called()


def test_chat_jump_whatsapp_alias_handle_matches_expected_title():
    bridge = srv.CDPBridge()
    wa_page = mock.MagicMock()
    search_loc = mock.MagicMock()
    composer = mock.MagicMock()
    header_state = {"current": "Someone Else"}

    def fake_find(_page, sels, timeout_s=6.0):
        if any("footer" in s for s in sels):
            return composer
        return search_loc

    def fake_click(_page, _search_loc, target, method="playwright"):
        header_state["current"] = target["title"]
        return True

    with (
        mock.patch.object(bridge, "_wait_whatsapp_ready", return_value=(True, "")),
        mock.patch.object(bridge, "_get_whatsapp_active_chat_header", side_effect=lambda _p: header_state["current"]),
        mock.patch.object(bridge, "_whatsapp_get_side_titles", return_value=["Someone Else"]),
        mock.patch.object(bridge, "_whatsapp_set_search_query", return_value=True),
        mock.patch.object(
            bridge,
            "_whatsapp_find_search_result",
            return_value={
                "matched": False,
                "title": "Eduardo Assis (Você)",
                "match_kind": "settled_first",
                "x": 15.0,
                "y": 25.0,
            },
        ),
        mock.patch.object(bridge, "_whatsapp_click_search_result", side_effect=fake_click),
        mock.patch.object(bridge, "_find_first_visible", side_effect=fake_find),
        mock.patch.object(srv.time, "sleep"),
    ):
        res = bridge._chat_jump_whatsapp(wa_page, "@eduardoassis", "", [], False, ready_timeout_s=10.0)
        assert res == {"ok": True}
        assert header_state["current"] == "Eduardo Assis (Você)"


def test_chat_jump_whatsapp_accent_insensitive_fast_path():
    bridge = srv.CDPBridge()
    wa_page = mock.MagicMock()
    composer = mock.MagicMock()

    with (
        mock.patch.object(bridge, "_wait_whatsapp_ready", return_value=(True, "")),
        mock.patch.object(bridge, "_get_whatsapp_active_chat_header", return_value="Casa parque Fabrício"),
        mock.patch.object(bridge, "_find_first_visible", return_value=composer),
        mock.patch.object(bridge, "_whatsapp_set_search_query") as set_query_mock,
    ):
        res = bridge._chat_jump_whatsapp(wa_page, "Casa parque Fabricio", "", [], False, ready_timeout_s=10.0)
        assert res == {"ok": True}
        set_query_mock.assert_not_called()


def test_whatsapp_ready_reconnects_when_playwright_misses_cdp_tab():
    bridge = srv.CDPBridge()
    stale_browser = mock.MagicMock()
    stale_ctx = mock.MagicMock()
    stale_ctx.pages = []
    stale_browser.contexts = [stale_ctx]

    wa_page = mock.MagicMock()
    wa_page.is_closed.return_value = False
    wa_page.url = "https://web.whatsapp.com/"
    fresh_ctx = mock.MagicMock()
    fresh_ctx.pages = [wa_page]
    fresh_browser = mock.MagicMock()
    fresh_browser.contexts = [fresh_ctx]

    with (
        mock.patch.object(bridge, "_is_cdp_up", return_value=True),
        mock.patch.object(bridge, "_connect", side_effect=[stale_browser, fresh_browser]) as connect_mock,
        mock.patch.object(bridge, "_cdp_has_matching_tab", return_value=True),
        mock.patch.object(bridge, "_reset_connection") as reset_mock,
        mock.patch.object(bridge, "_pick_current_page", return_value=wa_page),
        mock.patch.object(
            bridge,
            "_inspect_whatsapp_state",
            return_value={
                "auth_required": False,
                "search_visible": True,
                "chat_list_ready": True,
                "startup_loading": False,
                "eval_error": False,
            },
        ),
    ):
        res = bridge.whatsapp_ready({})
        assert res == {"ok": True, "ready": True, "auth_required": False, "stage": "ready"}
        assert connect_mock.call_count == 2
        reset_mock.assert_called_once()


def test_whatsapp_ready_reconnects_on_inspect_eval_error():
    bridge = srv.CDPBridge()
    stale_page = mock.MagicMock()
    stale_page.is_closed.return_value = False
    stale_page.url = "https://web.whatsapp.com/"
    stale_ctx = mock.MagicMock()
    stale_ctx.pages = [stale_page]
    stale_browser = mock.MagicMock()
    stale_browser.contexts = [stale_ctx]

    fresh_page = mock.MagicMock()
    fresh_page.is_closed.return_value = False
    fresh_page.url = "https://web.whatsapp.com/"
    fresh_ctx = mock.MagicMock()
    fresh_ctx.pages = [fresh_page]
    fresh_browser = mock.MagicMock()
    fresh_browser.contexts = [fresh_ctx]

    with (
        mock.patch.object(bridge, "_is_cdp_up", return_value=True),
        mock.patch.object(bridge, "_connect", side_effect=[stale_browser, fresh_browser]) as connect_mock,
        mock.patch.object(bridge, "_reset_connection") as reset_mock,
        mock.patch.object(bridge, "_pick_current_page", side_effect=[stale_page, fresh_page]),
        mock.patch.object(
            bridge,
            "_inspect_whatsapp_state",
            side_effect=[
                {"auth_required": False, "search_visible": False, "chat_list_ready": False, "startup_loading": False, "eval_error": True},
                {"auth_required": False, "search_visible": True, "chat_list_ready": True, "startup_loading": False, "eval_error": False},
            ],
        ),
    ):
        res = bridge.whatsapp_ready({})
        assert res == {"ok": True, "ready": True, "auth_required": False, "stage": "ready"}
        assert connect_mock.call_count == 2
        reset_mock.assert_called_once()


def test_find_or_open_page_reconnects_instead_of_duplicating_tab():
    bridge = srv.CDPBridge()
    stale_ctx = mock.MagicMock()
    stale_ctx.pages = []
    stale_browser = mock.MagicMock()
    stale_browser.contexts = [stale_ctx]

    wa_page = mock.MagicMock()
    wa_page.is_closed.return_value = False
    wa_page.url = "https://web.whatsapp.com/"
    fresh_ctx = mock.MagicMock()
    fresh_ctx.pages = [wa_page]
    fresh_browser = mock.MagicMock()
    fresh_browser.contexts = [fresh_ctx]

    with (
        mock.patch.object(bridge, "_connect", side_effect=[stale_browser, fresh_browser]) as connect_mock,
        mock.patch.object(bridge, "_cdp_has_matching_tab", return_value=True),
        mock.patch.object(bridge, "_reset_connection") as reset_mock,
        mock.patch.object(bridge, "_pick_current_page", return_value=wa_page),
    ):
        picked = bridge._find_or_open_page("whatsapp", launch_if_down=False, new_tab=False)
        assert picked is wa_page
        assert connect_mock.call_count == 2
        reset_mock.assert_called_once()
        stale_ctx.new_page.assert_not_called()


def test_whatsapp_header_ignores_business_account_and_message_yourself_subtitles():
    bridge = srv.CDPBridge()
    wa_page = mock.MagicMock()
    search_loc = mock.MagicMock()
    composer = mock.MagicMock()

    # Simulate _get_whatsapp_active_chat_header returning the primary contact name
    # (and verify _whatsapp_header_matches rejects subtitle strings while matching contact).
    assert bridge._whatsapp_header_matches("Business Account", "Leonardo Lanzoni") is False
    assert bridge._whatsapp_header_matches("Message yourself", "@eduardoassis") is False
    assert bridge._whatsapp_header_matches("Leonardo Lanzoni", "Leonardo Lanzoni") is True

    wa_page.evaluate.return_value = "Leonardo Lanzoni"
    assert bridge._get_whatsapp_active_chat_header(wa_page) == "Leonardo Lanzoni"

    with (
        mock.patch.object(bridge, "_wait_whatsapp_ready", return_value=(True, "")),
        mock.patch.object(bridge, "_get_whatsapp_active_chat_header", return_value="Leonardo Lanzoni"),
        mock.patch.object(bridge, "_find_first_visible", return_value=composer),
        mock.patch.object(bridge, "_whatsapp_set_search_query") as set_query_mock,
    ):
        res = bridge._chat_jump_whatsapp(wa_page, "Leonardo Lanzoni", "", [], False, ready_timeout_s=10.0)
        assert res == {"ok": True}
        set_query_mock.assert_not_called()


def test_find_existing_page_never_creates_tab_and_navigate_response_returns_no_matching_tab():
    bridge = srv.CDPBridge()
    other_page = mock.MagicMock()
    other_page.is_closed.return_value = False
    other_page.url = "https://example.com/"
    ctx = mock.MagicMock()
    ctx.pages = [other_page]
    browser = mock.MagicMock()
    browser.contexts = [ctx]

    with (
        mock.patch.object(bridge, "_connect", return_value=browser),
        mock.patch.object(bridge, "_cdp_has_matching_tab", return_value=False),
    ):
        assert bridge._find_existing_page("gemini") is None
        ctx.new_page.assert_not_called()
        res = bridge.navigate_response({"companion": "gemini", "direction": 1})
        assert res == {"ok": False, "error": "NO_MATCHING_TAB"}
        ctx.new_page.assert_not_called()


def test_http_navigate_response_route_dispatch():
    server = srv.SingleInstanceHTTPServer(("127.0.0.1", 0), srv.Handler)
    port = server.server_address[1]
    t_srv = threading.Thread(target=server.serve_forever, daemon=True)
    t_srv.start()

    try:
        expected = {"ok": True, "index": 1, "count": 3, "boundary": "", "landed_top": 20, "anchor_y": 20, "scroll_top": 900}
        with mock.patch.object(srv.BRIDGE, "navigate_response", return_value=expected) as nav_mock:
            req = urllib.request.Request(
                f"http://127.0.0.1:{port}/navigate_response",
                data=b'{"companion":"gemini","direction":-1}',
                headers={"Content-Type": "application/json"},
                method="POST",
            )
            opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
            with opener.open(req, timeout=5.0) as resp:
                assert resp.status == 200
                body = json.loads(resp.read().decode("utf-8"))
                assert body == expected
            nav_mock.assert_called_once()
    finally:
        server.shutdown()
        server.server_close()


def test_http_keepalive_multiple_requests_single_socket():
    import http.client

    server = srv.SingleInstanceHTTPServer(("127.0.0.1", 0), srv.Handler)
    port = server.server_address[1]
    t_srv = threading.Thread(target=server.serve_forever, daemon=True)
    t_srv.start()
    try:
        with mock.patch.object(
            srv.BRIDGE,
            "navigate_response",
            return_value={"ok": True, "index": 0, "count": 2, "boundary": "", "landed_top": 20, "anchor_y": 20},
        ):
            conn = http.client.HTTPConnection("127.0.0.1", port, timeout=5)
            try:
                conn.request("GET", "/health")
                r1 = conn.getresponse()
                b1 = json.loads(r1.read().decode("utf-8"))
                sock1 = conn.sock.fileno()
                assert r1.status == 200 and b1["ok"] is True
                assert r1.getheader("Connection", "").lower() == "keep-alive"

                # Reuse the exact same persistent HTTP/1.1 TCP socket for a second POST request
                conn.request(
                    "POST",
                    "/navigate_response",
                    body=b'{"companion":"gemini","direction":1}',
                    headers={"Content-Type": "application/json"},
                )
                r2 = conn.getresponse()
                b2 = json.loads(r2.read().decode("utf-8"))
                sock2 = conn.sock.fileno()
                assert r2.status == 200 and b2["ok"] is True
                assert sock1 == sock2

                # Explicit Connection: close is still honored cleanly
                conn.request("GET", "/health", headers={"Connection": "close"})
                r3 = conn.getresponse()
                r3.read()
                assert r3.status == 200
                assert r3.getheader("Connection", "").lower() == "close"
            finally:
                conn.close()
    finally:
        server.shutdown()
        server.server_close()


def _launch_headless_chromium(p):
    """Launch Playwright bundled headless shell, or fall back to local Chrome/Edge when offline."""
    for kwargs in (
        {"headless": True},
        {"channel": "chrome", "headless": True},
        {"channel": "msedge", "headless": True},
    ):
        try:
            return p.chromium.launch(**kwargs)
        except Exception:
            continue
    import pytest

    pytest.skip("No Chromium/Chrome/Edge executable available for headless Playwright test")


def test_navigate_response_js_consumer_enterprise_and_clamped_bottom():
    from playwright.sync_api import sync_playwright

    bridge = srv.CDPBridge()
    with sync_playwright() as p:
        browser = _launch_headless_chromium(p)
        try:
            page = browser.new_page(viewport={"width": 900, "height": 600})

            # 1. Consumer Gemini: 3 model-response blocks, middle one simulating content-visibility: auto / hidden text
            page.set_content("""
                <style>
                    html, body { margin: 0; height: 100%; overflow: hidden; }
                    infinite-scroller.chat-history { display: block; height: 600px; overflow-y: auto; }
                    user-query { display: block; height: 90px; margin: 20px; background: #222; color: #fff; }
                    model-response { display: block; margin: 20px; padding: 12px; background: #eee; }
                    .tall { height: 900px; }
                    .short { height: 120px; }
                    .cv-hidden { content-visibility: auto; contain-intrinsic-size: 400px; height: 400px; }
                </style>
                <infinite-scroller class="chat-history">
                    <user-query>First question</user-query>
                    <model-response class="tall"><message-content>Answer 1 content</message-content></model-response>
                    <user-query>Second question</user-query>
                    <model-response class="cv-hidden"><message-content>Answer 2 content</message-content></model-response>
                    <user-query>Third question</user-query>
                    <model-response class="short"><message-content>Answer 3 short bottom</message-content></model-response>
                    <div style="height: 40px;"></div>
                </infinite-scroller>
            """)

            r0 = bridge._navigate_response_on_page(page, enterprise=False, direction=1)
            assert r0["ok"] and r0["index"] == 0 and r0["count"] == 3 and abs(r0["landed_top"] - 20) <= 2

            r1 = bridge._navigate_response_on_page(page, enterprise=False, direction=1)
            assert r1["ok"] and r1["index"] == 1 and r1["count"] == 3 and abs(r1["landed_top"] - 20) <= 2

            # Short bottom answer gets scroll-clamped, yet sequential state still lands at index 2 and steps back to 1
            r2 = bridge._navigate_response_on_page(page, enterprise=False, direction=1)
            assert r2["ok"] and r2["index"] == 2 and r2["count"] == 3
            assert r2["landed_top"] > 20

            r_back = bridge._navigate_response_on_page(page, enterprise=False, direction=-1)
            assert r_back["ok"] and r_back["index"] == 1 and abs(r_back["landed_top"] - 20) <= 2

            r_top = bridge._navigate_response_on_page(page, enterprise=False, direction=-1)
            assert r_top["ok"] and r_top["index"] == 0 and r_top["boundary"] == ""

            r_first_bound = bridge._navigate_response_on_page(page, enterprise=False, direction=-1)
            assert r_first_bound["ok"] and r_first_bound["index"] == 0 and r_first_bound["boundary"] == "first"

            # 2. Gemini Enterprise Shadow DOM + fixed header bar + excluded user message + multi-block answer
            page.set_content("""
                <style>
                    html, body { margin: 0; height: 100%; overflow: hidden; }
                    .app-header { position: fixed; top: 0; left: 0; right: 0; height: 64px; z-index: 10; background: #111; }
                    #main-panel { height: 600px; overflow-y: auto; padding-top: 70px; box-sizing: border-box; }
                </style>
                <header class="app-header">Enterprise Header</header>
                <div id="main-panel">
                    <div id="shadow-host"></div>
                    <div style="height: 700px;"></div>
                </div>
                <script>
                    const host = document.getElementById('shadow-host');
                    const sr = host.attachShadow({ mode: 'open' });
                    sr.innerHTML = `
                        <style>
                            ucs-user-message { display: block; height: 80px; margin: 16px; }
                            ucs-summary { display: block; margin: 16px; }
                            .ans1 { height: 750px; }
                            .ans2 { height: 750px; }
                        </style>
                        <ucs-user-message>User prompt 1</ucs-user-message>
                        <ucs-summary class="ans1"></ucs-summary>
                        <ucs-user-message>User prompt 2</ucs-user-message>
                        <ucs-summary class="ans2"></ucs-summary>
                    `;
                    for (const [idx, el] of sr.querySelectorAll('ucs-summary').entries()) {
                        const inner = el.attachShadow({ mode: 'open' });
                        inner.innerHTML = `<ucs-markdown>Block A of answer ${idx + 1}</ucs-markdown><ucs-markdown>Block B of answer ${idx + 1}</ucs-markdown>`;
                    }
                </script>
            """)

            e0 = bridge._navigate_response_on_page(page, enterprise=True, direction=1)
            assert e0["ok"] and e0["index"] == 0 and e0["count"] == 2
            assert e0["anchor_y"] == 84
            assert abs(e0["landed_top"] - 84) <= 2

            e1 = bridge._navigate_response_on_page(page, enterprise=True, direction=1)
            assert e1["ok"] and e1["index"] == 1 and e1["count"] == 2
            assert abs(e1["landed_top"] - 84) <= 2

            e_last = bridge._navigate_response_on_page(page, enterprise=True, direction=1)
            assert e_last["ok"] and e_last["index"] == 1 and e_last["boundary"] == "last"

            e_back = bridge._navigate_response_on_page(page, enterprise=True, direction=-1)
            assert e_back["ok"] and e_back["index"] == 0 and abs(e_back["landed_top"] - 84) <= 2
        finally:
            browser.close()


def test_full_width_css_consumer_enterprise_and_non_gemini_noop():
    from playwright.sync_api import sync_playwright

    bridge = srv.CDPBridge()
    with sync_playwright() as p:
        browser = _launch_headless_chromium(p)
        try:
            # 1. Consumer Gemini mock DOM (1280x800)
            page = browser.new_page(viewport={"width": 1280, "height": 800})
            page.set_content("""
                <style>
                    html, body { margin: 0; width: 100%; height: 100%; }
                    chat-window, chat-window-content { display: block; width: 100%; }
                    infinite-scroller.chat-history { display: block; width: 100%; height: 650px; overflow-y: auto; }
                    .conversation-container { width: 100%; }
                    @scope (.md-content) {
                        .enable-extended-and-xl-grid :where(:scope) > :not(#_) {
                            max-width: 708px;
                            margin-inline: auto;
                        }
                    }
                    .enable-extended-and-xl-grid .table-block.new-table-style:not(#_) { max-width: none; width: 100%; }
                    .table-content { padding-inline: 200px; box-sizing: border-box; }
                    .table-block table:not(#_) { max-width: min(732px, 100%); margin-inline: auto; width: 100%; }
                    .lm-input-redesign .input-area-container { max-width: 660px; width: 100%; margin: 0 auto; height: 50px; }
                    img.hero-image { display: block; width: 400px; max-width: min(100%, 580px); height: 200px; }
                </style>
                <chat-window class="enable-extended-and-xl-grid">
                    <chat-window-content>
                        <infinite-scroller class="chat-history">
                            <div class="conversation-container">
                                <model-response>
                                    <message-content>
                                        <div class="markdown md-content">
                                            <p>Sample paragraph text inside Consumer Gemini.</p>
                                            <img class="hero-image" src="data:image/gif;base64,R0lGODlhAQABAAAAACw=">
                                            <div class="table-block new-table-style">
                                                <div class="table-content-wrapper">
                                                    <div class="table-content">
                                                        <table><tr><th>Col A</th><th>Col B</th></tr><tr><td>1</td><td>2</td></tr></table>
                                                    </div>
                                                </div>
                                            </div>
                                        </div>
                                    </message-content>
                                </model-response>
                            </div>
                        </infinite-scroller>
                        <input-container class="lm-input-redesign">
                            <div class="input-area-container">Prompt box</div>
                        </input-container>
                    </chat-window-content>
                </chat-window>
            """)

            before = page.evaluate("""() => ({
                pW: Math.round(document.querySelector('p').getBoundingClientRect().width),
                tW: Math.round(document.querySelector('table').getBoundingClientRect().width),
                inW: Math.round(document.querySelector('.input-area-container').getBoundingClientRect().width),
            })""")
            assert before == {"pW": 708, "tW": 732, "inW": 660}

            assert bridge._ensure_full_width(page, force_mode="consumer") is True
            after = page.evaluate("""() => {
                const sc = document.querySelector('infinite-scroller.chat-history');
                return {
                    pW: Math.round(document.querySelector('p').getBoundingClientRect().width),
                    tW: Math.round(document.querySelector('table').getBoundingClientRect().width),
                    inW: Math.round(document.querySelector('.input-area-container').getBoundingClientRect().width),
                    imgW: Math.round(document.querySelector('img.hero-image').getBoundingClientRect().width),
                    scrollW: sc.scrollWidth,
                    clientW: sc.clientWidth,
                };
            }""")
            assert after["pW"] > 1100
            assert after["tW"] > 1100
            assert after["inW"] > 1100
            assert after["imgW"] <= 580
            assert after["scrollW"] <= after["clientW"] + 1

            # 2. Gemini Enterprise Shadow DOM mock (1280x800)
            ent_page = browser.new_page(viewport={"width": 1280, "height": 800})
            ent_page.set_content("""
                <style>
                    html, body { margin: 0; width: 100%; }
                    #main-panel { width: 100%; }
                </style>
                <div id="main-panel">
                    <ucs-nav-panel id="nav-host"></ucs-nav-panel>
                    <ucs-summary id="pre-host"></ucs-summary>
                </div>
                <script>
                    const navSr = document.getElementById('nav-host').attachShadow({ mode: 'open' });
                    navSr.innerHTML = '<style>.nav { width: 100%; max-width: 280px; }</style><div class="nav">Sidebar</div>';

                    const preSr = document.getElementById('pre-host').attachShadow({ mode: 'open' });
                    preSr.innerHTML = '<style>.response-container { width: 100%; max-width: 700px; margin: 0 auto; }</style><div class="response-container">Pre-existing answer</div>';
                </script>
            """)

            assert bridge._ensure_full_width(ent_page, force_mode="enterprise") is True

            ent_res = ent_page.evaluate("""() => {
                const dyn = document.createElement('ucs-summary');
                document.getElementById('main-panel').appendChild(dyn);
                const dynSr = dyn.attachShadow({ mode: 'open' });
                dynSr.innerHTML = '<style>.response-container { width: 100%; max-width: 700px; margin: 0 auto; }</style><div class="response-container">Dynamic answer</div>';
                return {
                    preW: Math.round(document.getElementById('pre-host').shadowRoot.querySelector('.response-container').getBoundingClientRect().width),
                    dynW: Math.round(dynSr.querySelector('.response-container').getBoundingClientRect().width),
                    navW: Math.round(document.getElementById('nav-host').shadowRoot.querySelector('.nav').getBoundingClientRect().width),
                };
            }""")
            assert ent_res["preW"] > 1100
            assert ent_res["dynW"] > 1100
            assert ent_res["navW"] <= 280

            # 3. Non-Gemini host (about:blank without force_mode) must be a complete no-op
            blank_page = browser.new_page()
            assert bridge._ensure_full_width(blank_page) is False
            noop = blank_page.evaluate("""() => ({
                styleEl: document.getElementById('agy-full-width-style'),
                patched: !!window.__agyShadowPatchInstalled,
            })""")
            assert noop["styleEl"] is None and noop["patched"] is False
        finally:
            browser.close()


def test_enterprise_lit_adopted_stylesheets_overwrite_and_wrapper_unclamping():
    from playwright.sync_api import sync_playwright

    bridge = srv.CDPBridge()
    with sync_playwright() as p:
        browser = _launch_headless_chromium(p)
        try:
            page = browser.new_page(viewport={"width": 1280, "height": 800})
            page.set_content("""
                <style>
                    html, body { margin: 0; width: 100%; }
                    #main-panel { width: 100%; }
                </style>
                <div id="main-panel" class="ucs-standalone-container">
                    <ucs-nav-panel id="nav-host"></ucs-nav-panel>
                    <ucs-conversation id="conv-host"></ucs-conversation>
                </div>
                <script>
                    const navSr = document.getElementById('nav-host').attachShadow({ mode: 'open' });
                    navSr.innerHTML = '<style>.nav { width: 100%; max-width: 280px; }</style><div class="nav">Sidebar</div>';

                    // Pre-existing wrapper with unnamed obfuscated column cap (mirrors gemini-enterprise.md)
                    const convSr = document.getElementById('conv-host').attachShadow({ mode: 'open' });
                    convSr.innerHTML = `
                        <main>
                            <div role="region" aria-label="Conversation" class="chat-mode-scroller tile-content">
                                <div class="obfuscated-col" style="max-width: 740px; margin: 0 auto;">
                                    <div class="turn last">
                                        <button type="button" class="copy-prompt" style="width: 36px;">Copy</button>
                                        <div class="user-prompt-pill" style="width: fit-content;">hi!</div>
                                        <div class="summary-container expanded" style="max-width: 740px; margin: 0 auto;">
                                            Enterprise AI answer text inside summary-container.
                                        </div>
                                    </div>
                                </div>
                            </div>
                        </main>
                    `;
                </script>
            """)

            assert bridge._ensure_full_width(page, force_mode="enterprise") is True

            # Verify pre-existing unnamed wrapper + summary-container stretched, while Copy button & user pill did not
            pre_res = page.evaluate("""() => {
                const convSr = document.getElementById('conv-host').shadowRoot;
                return {
                    summaryW: Math.round(convSr.querySelector('.summary-container').getBoundingClientRect().width),
                    turnW: Math.round(convSr.querySelector('.turn').getBoundingClientRect().width),
                    btnW: Math.round(convSr.querySelector('button.copy-prompt').getBoundingClientRect().width),
                    pillW: Math.round(convSr.querySelector('.user-prompt-pill').getBoundingClientRect().width),
                    navW: Math.round(document.getElementById('nav-host').shadowRoot.querySelector('.nav').getBoundingClientRect().width),
                };
            }""")
            assert pre_res["summaryW"] > 1100
            assert pre_res["turnW"] > 1100
            assert pre_res["btnW"] <= 50
            assert pre_res["pillW"] <= 100
            assert pre_res["navW"] <= 280

            # Now simulate LitElement mounting a new custom element and overwriting shadowRoot.adoptedStyleSheets
            lit_res = page.evaluate("""() => {
                const host = document.createElement('ucs-summary');
                document.getElementById('main-panel').appendChild(host);
                const sr = host.attachShadow({ mode: 'open' });
                const litSheet = new CSSStyleSheet();
                litSheet.replaceSync(`
                    .chat-mode-scroller { padding-inline: 220px; box-sizing: border-box; }
                    .turn { max-width: 760px; margin: 0 auto; width: 100%; }
                    .summary-container { max-width: 760px; width: 100%; }
                    .omnibar { max-width: 760px; margin: 0 auto; width: 100%; }
                `);
                sr.adoptedStyleSheets = [litSheet];
                sr.innerHTML = `
                    <div class="chat-mode-scroller tile-content">
                        <div class="turn last">
                            <div class="summary-container expanded">LitElement answer content</div>
                        </div>
                    </div>
                    <div role="search" class="omnibar">
                        <div id="agent-search-prosemirror-editor" class="prosemirror-editor">Ask a follow-up</div>
                    </div>
                `;
                const sheets = Array.from(sr.adoptedStyleSheets);
                return {
                    sheetCount: sheets.length,
                    lastIsOurs: sheets[sheets.length - 1] === window.__agyEnterpriseSheet,
                    turnW: Math.round(sr.querySelector('.turn').getBoundingClientRect().width),
                    summaryW: Math.round(sr.querySelector('.summary-container').getBoundingClientRect().width),
                    omnibarW: Math.round(sr.querySelector('.omnibar').getBoundingClientRect().width),
                };
            }""")
            assert lit_res["sheetCount"] == 2
            assert lit_res["lastIsOurs"] is True
            assert lit_res["turnW"] > 1100
            assert lit_res["summaryW"] > 1100
            assert lit_res["omnibarW"] > 1100
        finally:
            browser.close()


def _setup_mock_enterprise_page(page, mode: str = "complete_with_redraw"):
    page.set_content(
        """
        <style>
            html, body { margin: 0; width: 100%; height: 100%; }
            ucs-search-bar { display: block; width: 600px; min-height: 80px; }
        </style>
        <ucs-search-bar id="sb"></ucs-search-bar>
        <div id="resp-host"></div>
        <script>
            window.__submitLog = [];
            const sb = document.getElementById('sb');
            sb.files = [];
            sb.blockSubmit = false;
            const sr = sb.attachShadow({ mode: 'open' });
            sr.innerHTML = `
                <style>
                    .files-container { display: flex; gap: 6px; min-height: 24px; }
                    ucs-file-chip { display: inline-flex; align-items: center; padding: 4px 8px; }
                    .send-button { display: inline-block; width: 36px; height: 36px; }
                    .sr-only { position: absolute; width: 1px; height: 1px; overflow: hidden; }
                </style>
                <div class="files-container"></div>
                <ucs-prosemirror-editor id="agent-search-prosemirror-editor" style="display:block;width:400px;height:40px;"></ucs-prosemirror-editor>
                <ucs-file-picker-menu style="display:inline-block;width:30px;height:30px;"></ucs-file-picker-menu>
                <md-filled-tonal-icon-button class="send-button submit" data-aria-label="Submit" aria-label="Submit" disabled>Send</md-filled-tonal-icon-button>
                <div class="sr-only upload-status" role="status"></div>
            `;

            const edHost = sr.getElementById('agent-search-prosemirror-editor');
            const edSr = edHost.attachShadow({ mode: 'open' });
            edSr.innerHTML = '<div class="ProseMirror" contenteditable="true" style="width:400px;height:40px;"></div>';
            const pm = edSr.querySelector('.ProseMirror');

            const fpmHost = sr.querySelector('ucs-file-picker-menu');
            const fpmSr = fpmHost.attachShadow({ mode: 'open' });
            fpmSr.innerHTML = '<input type="file" class="hidden file-input" multiple />';
            const fileInput = fpmSr.querySelector('input[type="file"]');

            const filesContainer = sr.querySelector('.files-container');
            const statusEl = sr.querySelector('.upload-status');
            const submitBtn = sr.querySelector('md-filled-tonal-icon-button.send-button.submit');

            function syncReadyUi() {
                const txt = (pm.innerText || '').trim();
                const allUp = sb.files.length === 0 || sb.files.every(f => f.uploaded && !f.error);
                if (!sb.blockSubmit && allUp && (txt.length > 0 || sb.files.length > 0)) {
                    submitBtn.disabled = false;
                    submitBtn.removeAttribute('disabled');
                } else {
                    submitBtn.disabled = true;
                    submitBtn.setAttribute('disabled', '');
                }
            }

            pm.addEventListener('input', syncReadyUi);

            submitBtn.addEventListener('click', () => {
                if (submitBtn.disabled || submitBtn.hasAttribute('disabled')) return;
                window.__submitLog.push({
                    text: (pm.innerText || '').trim(),
                    files: sb.files.map(f => ({ name: f.name, uploaded: f.uploaded, error: f.error })),
                    chips: filesContainer.querySelectorAll('ucs-file-chip').length,
                });
                const stopBtn = document.createElement('button');
                stopBtn.className = 'send-button stop';
                stopBtn.setAttribute('aria-label', 'Stop response');
                stopBtn.style.width = '36px';
                stopBtn.style.height = '36px';
                stopBtn.textContent = 'Stop';
                document.getElementById('resp-host').appendChild(stopBtn);
            });

            window.__mode = """ + json.dumps(mode) + """;

            function mountChips(list) {
                filesContainer.innerHTML = '';
                for (const f of list) {
                    const chip = document.createElement('ucs-file-chip');
                    chip.textContent = f.name;
                    const rem = document.createElement('button');
                    rem.setAttribute('aria-label', 'Remove ' + f.name);
                    rem.textContent = 'x';
                    chip.appendChild(rem);
                    filesContainer.appendChild(chip);
                }
            }

            fileInput.addEventListener('change', () => {
                const picked = Array.from(fileInput.files || []);
                sb.files = picked.map(f => ({ name: f.name, uploaded: false, error: '', id: '' }));
                sb.blockSubmit = true;
                statusEl.textContent = 'Uploading: ' + picked.map(f => f.name).join(', ');
                syncReadyUi();

                if (window.__mode === 'complete_with_redraw') {
                    setTimeout(() => {
                        for (let i = 0; i < Math.min(2, sb.files.length); i++) {
                            sb.files[i].uploaded = true;
                            sb.files[i].id = 'id-' + i;
                        }
                        mountChips(sb.files.slice(0, 2));
                    }, 150);
                    setTimeout(() => {
                        for (let i = 0; i < sb.files.length; i++) {
                            sb.files[i].uploaded = true;
                            sb.files[i].id = 'id-' + i;
                        }
                        sb.blockSubmit = false;
                        statusEl.textContent = 'Uploaded: ' + picked.map(f => f.name).join(', ');
                        mountChips(sb.files);
                        syncReadyUi();
                    }, 400);
                    setTimeout(() => {
                        // Simulate Enterprise clearing chips briefly during redraw, then restoring
                        filesContainer.innerHTML = '';
                        setTimeout(() => {
                            mountChips(sb.files);
                            syncReadyUi();
                        }, 350);
                    }, 550);
                } else if (window.__mode === 'partial_timeout') {
                    setTimeout(() => {
                        for (let i = 0; i < Math.min(2, sb.files.length); i++) {
                            sb.files[i].uploaded = true;
                            sb.files[i].id = 'id-' + i;
                        }
                        mountChips(sb.files.slice(0, 2));
                    }, 150);
                } else if (window.__mode === 'file_error') {
                    setTimeout(() => {
                        if (sb.files.length > 0) {
                            sb.files[0].error = 'Unsupported file';
                        }
                        sb.blockSubmit = false;
                        syncReadyUi();
                    }, 150);
                }
            });
        </script>
        """
    )


def test_enterprise_paste_waits_for_all_files_uploaded_and_chip_redraw(tmp_path):
    from playwright.sync_api import sync_playwright

    files = []
    for name in ["categories.txt", "accounts.txt", "credit_cards.txt", "expenses.txt", "income.txt"]:
        p = tmp_path / name
        p.write_text(f"data for {name}\n", encoding="utf-8")
        files.append(str(p))

    bridge = srv.CDPBridge()
    with sync_playwright() as p:
        browser = _launch_headless_chromium(p)
        try:
            page = browser.new_page(viewport={"width": 1000, "height": 700})
            _setup_mock_enterprise_page(page, mode="complete_with_redraw")

            with (
                mock.patch.object(bridge, "_find_or_open_page", return_value=page),
                mock.patch.object(bridge, "_get_page_target_id", return_value="TID_ENT"),
                mock.patch.object(bridge, "_find_cdp_chrome_hwnd", return_value=123),
            ):
                res = bridge.paste({
                    "companion": "enterprise",
                    "text": "Process these daily transactions",
                    "files": files,
                    "submit": True,
                })

            assert res["ok"] is True
            assert res["started"] is True
            submit_log = page.evaluate("() => window.__submitLog")
            assert len(submit_log) == 1
            entry = submit_log[0]
            assert "Process these daily transactions" in entry["text"]
            assert entry["chips"] == 5
            assert len(entry["files"]) == 5
            assert all(f["uploaded"] is True for f in entry["files"])
        finally:
            browser.close()


def test_enterprise_paste_aborts_submit_on_upload_timeout(tmp_path):
    from playwright.sync_api import sync_playwright

    files = []
    for name in ["categories.txt", "accounts.txt", "credit_cards.txt", "expenses.txt", "income.txt"]:
        p = tmp_path / name
        p.write_text(f"data for {name}\n", encoding="utf-8")
        files.append(str(p))

    bridge = srv.CDPBridge()
    orig_wait = srv.CDPBridge._wait_for_upload_ready

    def fast_wait(page, **kwargs):
        kwargs["timeout_s"] = min(float(kwargs.get("timeout_s") or 1.2), 1.2)
        return orig_wait(page, **kwargs)

    with sync_playwright() as p:
        browser = _launch_headless_chromium(p)
        try:
            page = browser.new_page(viewport={"width": 1000, "height": 700})
            _setup_mock_enterprise_page(page, mode="partial_timeout")

            with (
                mock.patch.object(bridge, "_find_or_open_page", return_value=page),
                mock.patch.object(bridge, "_get_page_target_id", return_value="TID_ENT"),
                mock.patch.object(bridge, "_find_cdp_chrome_hwnd", return_value=123),
                mock.patch.object(srv.CDPBridge, "_wait_for_upload_ready", side_effect=fast_wait),
            ):
                res = bridge.paste({
                    "companion": "enterprise",
                    "text": "Process these daily transactions",
                    "files": files,
                    "submit": True,
                })

            assert res["ok"] is False
            assert res["error"].startswith("FILE_UPLOAD_TIMEOUT")
            assert page.evaluate("() => window.__submitLog") == []
            composer_txt = page.evaluate(
                "() => document.getElementById('sb').shadowRoot.getElementById('agent-search-prosemirror-editor').shadowRoot.querySelector('.ProseMirror').innerText.trim()"
            )
            assert composer_txt == ""
        finally:
            browser.close()


def test_enterprise_paste_aborts_immediately_on_file_error(tmp_path):
    from playwright.sync_api import sync_playwright

    files = []
    for name in ["bad.txt", "good.txt"]:
        p = tmp_path / name
        p.write_text(f"data for {name}\n", encoding="utf-8")
        files.append(str(p))

    bridge = srv.CDPBridge()
    with sync_playwright() as p:
        browser = _launch_headless_chromium(p)
        try:
            page = browser.new_page(viewport={"width": 1000, "height": 700})
            _setup_mock_enterprise_page(page, mode="file_error")

            with (
                mock.patch.object(bridge, "_find_or_open_page", return_value=page),
                mock.patch.object(bridge, "_get_page_target_id", return_value="TID_ENT"),
                mock.patch.object(bridge, "_find_cdp_chrome_hwnd", return_value=123),
            ):
                res = bridge.paste({
                    "companion": "enterprise",
                    "text": "Should not be pasted or sent",
                    "files": files,
                    "submit": True,
                })

            assert res["ok"] is False
            assert res["error"].startswith("FILE_UPLOAD_FAILED")
            assert page.evaluate("() => window.__submitLog") == []
            composer_txt = page.evaluate(
                "() => document.getElementById('sb').shadowRoot.getElementById('agent-search-prosemirror-editor').shadowRoot.querySelector('.ProseMirror').innerText.trim()"
            )
            assert composer_txt == ""
        finally:
            browser.close()


def test_consumer_gemini_dom_upload_wait_deduplicates_chips_and_ignores_tool_pills(tmp_path):
    from playwright.sync_api import sync_playwright

    files = []
    for name in ["alpha.txt", "beta.txt", "gamma.txt"]:
        p = tmp_path / name
        p.write_text(f"content {name}\n", encoding="utf-8")
        files.append(str(p))

    bridge = srv.CDPBridge()
    with sync_playwright() as p:
        browser = _launch_headless_chromium(p)
        try:
            page = browser.new_page(viewport={"width": 1000, "height": 700})
            page.set_content("""
                <style>
                    .tool-pill { display: inline-block; width: 120px; height: 30px; }
                    .file-preview { display: inline-flex; gap: 6px; padding: 4px; }
                    mat-progress-spinner { display: inline-block; width: 16px; height: 16px; }
                    .send-button { display: inline-block; width: 36px; height: 36px; }
                </style>
                <button class="tool-pill" aria-label="Remove Create image">Create image</button>
                <div id="chips"></div>
                <rich-textarea>
                    <div class="ql-editor" contenteditable="true" style="width:400px;height:40px;"></div>
                </rich-textarea>
                <input type="file" multiple style="display:none;" />
                <button class="send-button" aria-label="Send message">Send</button>
                <script>
                    window.__geminiSubmits = [];
                    const inp = document.querySelector('input[type="file"]');
                    const chipsHost = document.getElementById('chips');
                    const sendBtn = document.querySelector('button.send-button');
                    const editor = document.querySelector('.ql-editor');

                    inp.addEventListener('change', () => {
                        const picked = Array.from(inp.files || []);
                        sendBtn.disabled = true;
                        chipsHost.innerHTML = '';
                        for (const f of picked) {
                            const preview = document.createElement('div');
                            preview.className = 'file-preview';
                            const nameSpan = document.createElement('span');
                            nameSpan.textContent = f.name;
                            const spin = document.createElement('mat-progress-spinner');
                            const rem = document.createElement('button');
                            rem.setAttribute('aria-label', 'Remove file ' + f.name);
                            rem.textContent = 'x';
                            preview.append(nameSpan, spin, rem);
                            chipsHost.appendChild(preview);
                        }
                        setTimeout(() => {
                            for (const sp of chipsHost.querySelectorAll('mat-progress-spinner')) {
                                sp.remove();
                            }
                            sendBtn.disabled = false;
                        }, 450);
                    });

                    sendBtn.addEventListener('click', () => {
                        if (sendBtn.disabled) return;
                        window.__geminiSubmits.push({
                            text: (editor.innerText || '').trim(),
                            chips: chipsHost.querySelectorAll('.file-preview').length,
                            spinners: chipsHost.querySelectorAll('mat-progress-spinner').length,
                        });
                        sendBtn.className = 'send-button stop';
                        sendBtn.setAttribute('aria-label', 'Stop response');
                    });
                </script>
            """)

            init_state = bridge._inspect_upload_state(page, enterprise=False)
            assert init_state is not None
            assert init_state["chip_count"] == 0

            with (
                mock.patch.object(bridge, "_find_or_open_page", return_value=page),
                mock.patch.object(bridge, "_get_page_target_id", return_value="TID_GEM"),
                mock.patch.object(bridge, "_find_cdp_chrome_hwnd", return_value=456),
            ):
                res = bridge.paste({
                    "companion": "gemini",
                    "text": "Hello Gemini",
                    "files": files,
                    "submit": True,
                })

            assert res["ok"] is True
            assert res["started"] is True
            after_state = bridge._inspect_upload_state(page, enterprise=False)
            assert after_state["chip_count"] == 3

            submits = page.evaluate("() => window.__geminiSubmits")
            assert len(submits) == 1
            assert submits[0]["text"] == "Hello Gemini"
            assert submits[0]["chips"] == 3
            assert submits[0]["spinners"] == 0
        finally:
            browser.close()


def test_submit_waits_for_in_flight_uploads_and_fast_paths_when_idle():
    from playwright.sync_api import sync_playwright

    bridge = srv.CDPBridge()
    with sync_playwright() as p:
        browser = _launch_headless_chromium(p)
        try:
            page = browser.new_page(viewport={"width": 1000, "height": 700})
            _setup_mock_enterprise_page(page, mode="complete_with_redraw")

            # 1. Active in-flight upload on page before bridge.submit() is called
            page.evaluate("""() => {
                const sb = document.getElementById('sb');
                const pm = sb.shadowRoot.getElementById('agent-search-prosemirror-editor').shadowRoot.querySelector('.ProseMirror');
                const btn = sb.shadowRoot.querySelector('md-filled-tonal-icon-button.send-button.submit');
                const statusEl = sb.shadowRoot.querySelector('.upload-status');
                pm.innerText = 'Submit after upload';
                sb.files = [{ name: 'a.txt', uploaded: false, error: '', id: '' }];
                sb.blockSubmit = true;
                statusEl.textContent = 'Uploading: a.txt';
                btn.disabled = true;
                btn.setAttribute('disabled', '');
                setTimeout(() => {
                    sb.files[0].uploaded = true;
                    sb.files[0].id = 'id-0';
                    sb.blockSubmit = false;
                    statusEl.textContent = 'Uploaded: a.txt';
                    btn.disabled = false;
                    btn.removeAttribute('disabled');
                }, 450);
            }""")

            with (
                mock.patch.object(bridge, "_find_or_open_page", return_value=page),
                mock.patch.object(bridge, "_get_page_target_id", return_value="TID_ENT"),
            ):
                res1 = bridge.submit({"companion": "enterprise"})
            assert res1["ok"] is True
            assert res1["started"] is True
            log1 = page.evaluate("() => window.__submitLog")
            assert len(log1) == 1 and log1[0]["files"][0]["uploaded"] is True

            # 2. Idle fast-path: use a fresh page in idle state (no uploading files) and verify submit is immediate
            page2 = browser.new_page(viewport={"width": 1000, "height": 700})
            _setup_mock_enterprise_page(page2, mode="complete_with_redraw")
            page2.evaluate("""() => {
                const sb = document.getElementById('sb');
                const pm = sb.shadowRoot.getElementById('agent-search-prosemirror-editor').shadowRoot.querySelector('.ProseMirror');
                const btn = sb.shadowRoot.querySelector('md-filled-tonal-icon-button.send-button.submit');
                pm.innerText = 'Immediate prompt';
                sb.files = [];
                sb.blockSubmit = false;
                btn.disabled = false;
                btn.removeAttribute('disabled');
            }""")
            t0 = time.monotonic()
            with (
                mock.patch.object(bridge, "_find_or_open_page", return_value=page2),
                mock.patch.object(bridge, "_get_page_target_id", return_value="TID_ENT"),
            ):
                res2 = bridge.submit({"companion": "enterprise"})
            elapsed = time.monotonic() - t0
            assert res2["ok"] is True
            assert res2["started"] is True
            assert elapsed < 1.5
        finally:
            browser.close()


def test_strip_chrome_title_suffix_handles_profile_suffix():
    strip = srv.CDPBridge._strip_chrome_title_suffix
    assert (
        strip("Chat B - Google Gemini - Google Chrome - Person 1")
        == "Chat B - Google Gemini"
    )
    assert strip("Chat A - Google Gemini - Google Chrome") == "Chat A - Google Gemini"
    assert strip("Docs - Chromium (Work)") == "Docs"


def test_pick_current_page_multi_tab_minimized_recovers_from_unrelated_active_title():
    bridge = srv.CDPBridge()
    page_a = mock.MagicMock()
    page_a.title.return_value = "Chat A - Google Gemini"
    page_b = mock.MagicMock()
    page_b.title.return_value = "Chat B - Google Gemini"

    with (
        mock.patch.object(bridge, "_order_pages_by_cdp_mru", return_value=[page_a, page_b]),
        mock.patch.object(bridge, "_ensure_tab_tracker"),
        mock.patch.object(bridge, "_is_cdp_chrome_foreground", return_value=False),
        mock.patch.object(bridge, "_find_cdp_chrome_hwnd", return_value=12345),
        mock.patch.object(bridge, "_get_hwnd_title", return_value="Chat B - Google Gemini - Google Chrome"),
        mock.patch.object(bridge, "_page_is_visible", return_value=False),
    ):
        got = bridge._pick_current_page(
            "gemini", [page_a, page_b], active_title="YouTube - Google Chrome"
        )
        assert got is page_b


def test_pick_current_page_multi_tab_visible_selects_currently_selected_tab():
    bridge = srv.CDPBridge()
    page_1 = mock.MagicMock()
    page_2 = mock.MagicMock()

    with (
        mock.patch.object(bridge, "_order_pages_by_cdp_mru", return_value=[page_1, page_2]),
        mock.patch.object(bridge, "_ensure_tab_tracker"),
        mock.patch.object(bridge, "_is_cdp_chrome_foreground", return_value=False),
        mock.patch.object(bridge, "_find_cdp_chrome_hwnd", return_value=0),
        mock.patch.object(bridge, "_page_is_visible", side_effect=lambda p: p is page_2),
    ):
        got = bridge._pick_current_page("gemini", [page_1, page_2])
        assert got is page_2










