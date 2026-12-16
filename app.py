import io
import os
import re
import copy
import json
import zlib
import base64
import hashlib
import time
import tempfile
import urllib.request
import urllib.parse
import urllib.error
from collections import defaultdict
from datetime import datetime, timezone, timedelta
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ==========================================
# PAGE CONFIG & STYLING
# ==========================================
st.set_page_config(
    page_title="Daily Duty Auto-Assign Portal",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="expanded",
)

DEFAULT_GSHEET_URL = "https://docs.google.com/spreadsheets/d/1ocoL19tx6VoKWIoxhbmxmpV5nsJcg7LL5PwxvFQm4Yw/edit?gid=1502808078#gid=1502808078"
DEFAULT_GSHEET_ENG_TAB = "Eng Data"
DEFAULT_GSHEET_MS_TAB = "MS Data"
DEFAULT_GSHEET_BAD_TAB = "Bad Eng"
DEFAULT_GSHEET_STATE_TAB = "Portal State"
# Optional: Google Apps Script Web App URL (or set portal_sync_url / gcp_service_account in Streamlit Secrets)
DEFAULT_SYNC_WEBHOOK_URL = ""
CLOUD_CHUNK_SIZE = 40000

MAX_UNDO_STEPS = 25
MMT_TZ = timezone(timedelta(hours=6, minutes=30))


def now_mmt() -> datetime:
    """Returns current datetime in Myanmar Time (UTC+06:30 / Asia/Yangon)."""
    return datetime.now(MMT_TZ)

MDY_AREAS = {"Zone-1", "Zone-2", "Zone-3", "FiberOps"}
AREA_ORDER = {
    "Zone-1": 1,
    "Zone-2": 2,
    "Zone-3": 3,
    "FiberOps": 4,
    "NPW": 10,
    "TIS": 11,
    "MEO": 12,
}

# Distinct MS block colors (matching the screenshot style: Cyan, Green, Blue, Yellow, Orange, Pink, etc.)
MS_PALETTE = [
    ("#00FFFF", "#000000"),  # Cyan
    ("#00FF00", "#000000"),  # Bright Green
    ("#4A86E8", "#FFFFFF"),  # Blue
    ("#FFFF00", "#000000"),  # Yellow
    ("#FF9900", "#000000"),  # Orange
    ("#F4CCCC", "#000000"),  # Light Pink
    ("#D9D2E9", "#000000"),  # Lavender
    ("#B6D7A8", "#000000"),  # Soft Green
    ("#A4C2F4", "#000000"),  # Sky Blue
    ("#FFE599", "#000000"),  # Soft Yellow
    ("#F9CB9C", "#000000"),  # Peach
    ("#EA9999", "#000000"),  # Coral
    ("#9FC5E8", "#000000"),  # Ice Blue
    ("#D5A6BD", "#000000"),  # Mauve
    ("#76A5AF", "#000000"),  # Teal
    ("#C9DAF8", "#000000"),  # Pale Blue
    ("#E6B8AF", "#000000"),  # Rose
]


# ==========================================
# PERMANENT STATE PERSISTENCE (NO AUTO-CLEAR)
# Dual-Layer: Browser localStorage + Server Disk
# Survives F5, Next Day, Cloud Sleep, Reboot & Redeploy
# ==========================================
STATE_BRIDGE_HTML = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8" />
<style>
  html, body { margin: 0; padding: 0; height: 0; overflow: hidden; background: transparent; }
</style>
</head>
<body>
<script>
(function() {
  const STORAGE_KEY = "daily_duty_portal_permanent_state_v1";
  let lastHandledReqId = null;

  function sendMsg(type, data) {
    window.parent.postMessage(
      Object.assign({ isStreamlitMessage: true, type: type }, data || {}),
      "*"
    );
  }

  function getStorages() {
    const list = [];
    try {
      if (window.parent && window.parent !== window && window.parent.localStorage) {
        window.parent.localStorage.setItem("__ddp_probe__", "1");
        window.parent.localStorage.removeItem("__ddp_probe__");
        list.push(window.parent.localStorage);
      }
    } catch (e) {}
    try {
      if (window.localStorage) {
        window.localStorage.setItem("__ddp_probe__", "1");
        window.localStorage.removeItem("__ddp_probe__");
        if (list.indexOf(window.localStorage) === -1) {
          list.push(window.localStorage);
        }
      }
    } catch (e) {}
    return list;
  }

  function readBestState() {
    const stores = getStorages();
    let best = null;
    let bestEpoch = -1;
    for (let i = 0; i < stores.length; i++) {
      try {
        const raw = stores[i].getItem(STORAGE_KEY);
        if (!raw) continue;
        const parsed = JSON.parse(raw);
        if (parsed && typeof parsed === "object") {
          const ep = Number(parsed.saved_epoch || 0);
          if (best === null || ep > bestEpoch) {
            best = parsed;
            bestEpoch = ep;
          }
        }
      } catch (e) {}
    }
    return best;
  }

  function writeState(payload) {
    if (!payload || typeof payload !== "object") return false;
    const stores = getStorages();
    if (!stores.length) return false;
    let serialized = "";
    try {
      serialized = JSON.stringify(payload);
    } catch (e) {
      return false;
    }

    let anyOk = false;
    for (let i = 0; i < stores.length; i++) {
      try {
        stores[i].setItem(STORAGE_KEY, serialized);
        anyOk = true;
      } catch (e) {
        // QuotaExceeded fallback: keep plan & history intact, drop undo_stack only
        try {
          const slim = Object.assign({}, payload, { undo_stack: [] });
          stores[i].setItem(STORAGE_KEY, JSON.stringify(slim));
          anyOk = true;
        } catch (e2) {}
      }
    }
    return anyOk;
  }

  function clearState() {
    const stores = getStorages();
    for (let i = 0; i < stores.length; i++) {
      try {
        stores[i].removeItem(STORAGE_KEY);
      } catch (e) {}
    }
  }

  window.addEventListener("message", function(event) {
    if (!event.data || event.data.type !== "streamlit:render") return;
    const args = event.data.args || {};
    const mode = args.mode || "idle";
    const reqId = String(args.req_id || "");

    if (reqId && reqId === lastHandledReqId) return;

    if (mode === "load") {
      lastHandledReqId = reqId;
      const stData = readBestState();
      sendMsg("streamlit:setComponentValue", {
        value: {
          event_id: "load_" + reqId,
          action: "loaded",
          req_id: reqId,
          found: !!stData,
          state: stData
        },
        dataType: "json"
      });
    } else if (mode === "save") {
      lastHandledReqId = reqId;
      if (args.payload) {
        writeState(args.payload);
      }
    } else if (mode === "clear") {
      lastHandledReqId = reqId;
      clearState();
      sendMsg("streamlit:setComponentValue", {
        value: {
          event_id: "clear_" + reqId,
          action: "cleared",
          req_id: reqId
        },
        dataType: "json"
      });
    }
  });

  sendMsg("streamlit:componentReady", { apiVersion: 1 });
  sendMsg("streamlit:setFrameHeight", { height: 0 });
})();
</script>
</body>
</html>
"""

STATE_WIDGET_KEYS = [
    "eng_input_mode",
    "eng_text_area",
    "ms_input_mode",
    "ms_text_area",
    "ms_multiselect",
    "cs_input_mode",
    "cs_text_area",
    "preferred_zero_leader_widget",
    "selected_gchat_ms_widget",
    "strict_gchat_ms_widget",
    "eng_master_source_mode",
    "gsheet_url_input",
    "gsheet_tab_input",
    "gsheet_ms_tab_input",
    "gsheet_bad_tab_input",
    "gsheet_state_tab_input",
]


@st.cache_resource
def _get_state_bridge_component():
    """Fixed component path & name so browser localStorage origin stays permanent across redeploys."""
    comp_dir = os.path.join(tempfile.gettempdir(), "st_duty_portal_state_bridge_v1")
    os.makedirs(comp_dir, exist_ok=True)
    index_path = os.path.join(comp_dir, "index.html")
    with open(index_path, "w", encoding="utf-8") as f:
        f.write(STATE_BRIDGE_HTML)
    return components.declare_component("duty_portal_state_bridge", path=comp_dir)


def _get_state_file_path() -> str:
    """Returns a writable path for auto-saving daily portal state across browser refreshes."""
    local_candidate = os.path.join(os.getcwd(), ".daily_duty_autosave.json")
    try:
        test_dir = os.path.dirname(local_candidate) or "."
        if os.access(test_dir, os.W_OK):
            return local_candidate
    except Exception:
        pass
    return os.path.join(tempfile.gettempdir(), "daily_duty_portal_autosave.json")


def _has_meaningful_state(data) -> bool:
    """Returns True if saved payload contains any real plan, inputs, or change log (guards against empty overwrites)."""
    if not isinstance(data, dict):
        return False
    asgn = data.get("assignments")
    if isinstance(asgn, dict) and len(asgn) > 0:
        return True
    for txt_k in ("eng_text_area", "ms_text_area", "cs_text_area"):
        if str(data.get(txt_k) or "").strip():
            return True
    for lst_k in (
        "saved_eng_upload_names",
        "saved_ms_upload_names",
        "saved_cs_upload_names",
        "change_history",
        "unassigned",
    ):
        val = data.get(lst_k)
        if isinstance(val, list) and len(val) > 0:
            return True
    return False


def _compute_payload_sig(payload: dict) -> str:
    """Computes stable MD5 signature ignoring saved_at / saved_epoch metadata."""
    clean = {k: v for k, v in payload.items() if k not in ("saved_at", "saved_epoch")}
    return hashlib.md5(
        json.dumps(clean, sort_keys=True, ensure_ascii=False).encode("utf-8")
    ).hexdigest()


def save_portal_state(payload: dict) -> bool:
    """Atomically saves current inputs & assignment results to disk (never clears automatically)."""
    path = _get_state_file_path()
    tmp_path = path + ".tmp"
    try:
        data_to_save = copy.deepcopy(payload)
        if not data_to_save.get("saved_at"):
            data_to_save["saved_at"] = now_mmt().strftime("%Y-%m-%d %I:%M:%S %p")
        if not data_to_save.get("saved_epoch"):
            data_to_save["saved_epoch"] = int(time.time() * 1000)
        with open(tmp_path, "w", encoding="utf-8") as f:
            json.dump(data_to_save, f, ensure_ascii=False)
        os.replace(tmp_path, path)
        return True
    except Exception:
        return False


def load_portal_state():
    """Loads auto-saved state from disk if available."""
    path = _get_state_file_path()
    if not os.path.exists(path):
        return None
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict):
            return data
    except Exception:
        pass
    return None


def clear_portal_state():
    """Deletes saved state file from disk (Manual Reset ONLY)."""
    path = _get_state_file_path()
    try:
        if os.path.exists(path):
            os.remove(path)
    except Exception:
        pass


def _build_current_state_payload() -> dict:
    """Serializes current Streamlit session_state inputs & assignments."""
    return {
        "eng_input_mode": st.session_state.get("eng_input_mode"),
        "eng_text_area": st.session_state.get("eng_text_area", ""),
        "ms_input_mode": st.session_state.get("ms_input_mode"),
        "ms_text_area": st.session_state.get("ms_text_area", ""),
        "ms_multiselect": st.session_state.get("ms_multiselect"),
        "cs_input_mode": st.session_state.get("cs_input_mode"),
        "cs_text_area": st.session_state.get("cs_text_area", ""),
        "preferred_zero_leader_widget": st.session_state.get("preferred_zero_leader_widget", "None"),
        "selected_gchat_ms_widget": st.session_state.get("selected_gchat_ms_widget", []),
        "strict_gchat_ms_widget": st.session_state.get("strict_gchat_ms_widget", True),
        "eng_master_source_mode": st.session_state.get("eng_master_source_mode"),
        "gsheet_url_input": st.session_state.get("gsheet_url_input", DEFAULT_GSHEET_URL),
        "gsheet_tab_input": st.session_state.get("gsheet_tab_input", DEFAULT_GSHEET_ENG_TAB),
        "gsheet_ms_tab_input": st.session_state.get("gsheet_ms_tab_input", DEFAULT_GSHEET_MS_TAB),
        "gsheet_bad_tab_input": st.session_state.get("gsheet_bad_tab_input", DEFAULT_GSHEET_BAD_TAB),
        "gsheet_state_tab_input": st.session_state.get("gsheet_state_tab_input", DEFAULT_GSHEET_STATE_TAB),
        "saved_eng_upload_names": st.session_state.get("saved_eng_upload_names", []),
        "saved_ms_upload_names": st.session_state.get("saved_ms_upload_names", []),
        "saved_cs_upload_names": st.session_state.get("saved_cs_upload_names", []),
        "saved_eng_upload_fname": st.session_state.get("saved_eng_upload_fname", ""),
        "saved_ms_upload_fname": st.session_state.get("saved_ms_upload_fname", ""),
        "saved_cs_upload_fname": st.session_state.get("saved_cs_upload_fname", ""),
        "assignments": st.session_state.get("assignments"),
        "unassigned": st.session_state.get("unassigned", []),
        "zero_leader": st.session_state.get("zero_leader"),
        "warnings": st.session_state.get("warnings", []),
        "change_history": st.session_state.get("change_history", []),
        "car_share_list": sorted(list(st.session_state.get("car_share_set", set()))),
        "last_applied_car_share": (
            list(st.session_state.last_applied_car_share)
            if st.session_state.get("last_applied_car_share") is not None
            else None
        ),
        "cs_swap_notice": st.session_state.get("cs_swap_notice"),
        "latest_changed_ms": st.session_state.get("latest_changed_ms", []),
        "all_changed_ms": st.session_state.get("all_changed_ms", []),
        "changed_eng_badges": st.session_state.get("changed_eng_badges", {}),
        "pending_dual_origin_ms": st.session_state.get("pending_dual_origin_ms", []),
        "undo_stack": st.session_state.get("undo_stack", [])[-10:],
    }


def _apply_saved_state_to_session(saved: dict):
    """Hydrates st.session_state from a saved state dict (MUST run before widgets are instantiated)."""
    if not isinstance(saved, dict):
        return
    st.session_state.assignments = saved.get("assignments")
    st.session_state.unassigned = saved.get("unassigned", [])
    st.session_state.zero_leader = saved.get("zero_leader")
    st.session_state.warnings = saved.get("warnings", [])
    st.session_state.change_history = saved.get("change_history", [])
    st.session_state.car_share_set = set(saved.get("car_share_list", []))
    lac = saved.get("last_applied_car_share")
    st.session_state.last_applied_car_share = tuple(lac) if isinstance(lac, list) else None
    st.session_state.cs_swap_notice = saved.get("cs_swap_notice")
    st.session_state.latest_changed_ms = saved.get("latest_changed_ms", [])
    st.session_state.all_changed_ms = saved.get("all_changed_ms", [])
    st.session_state.changed_eng_badges = saved.get("changed_eng_badges", {})
    st.session_state.pending_dual_origin_ms = saved.get("pending_dual_origin_ms", [])
    st.session_state.undo_stack = saved.get("undo_stack", [])
    st.session_state._last_saved_time = saved.get("saved_at")
    st.session_state._last_saved_epoch = int(saved.get("saved_epoch") or 0)

    st.session_state.saved_eng_upload_names = saved.get("saved_eng_upload_names", [])
    st.session_state.saved_ms_upload_names = saved.get("saved_ms_upload_names", [])
    st.session_state.saved_cs_upload_names = saved.get("saved_cs_upload_names", [])
    st.session_state.saved_eng_upload_fname = saved.get("saved_eng_upload_fname", "")
    st.session_state.saved_ms_upload_fname = saved.get("saved_ms_upload_fname", "")
    st.session_state.saved_cs_upload_fname = saved.get("saved_cs_upload_fname", "")

    for w_key in STATE_WIDGET_KEYS:
        if w_key in saved and saved[w_key] is not None:
            st.session_state[w_key] = saved[w_key]

    st.session_state._last_saved_sig = _compute_payload_sig(saved)
    st.session_state._browser_sync_payload = copy.deepcopy(saved)


def _get_sync_webhook_url() -> str:
    """Returns configured Google Apps Script Web App URL (from Streamlit Secrets, UI input, or default constant)."""
    try:
        for secret_key in ("portal_sync_url", "gsheet_sync_url", "apps_script_url"):
            if secret_key in st.secrets:
                val = str(st.secrets[secret_key]).strip()
                if val.startswith("http"):
                    return val
    except Exception:
        pass
    ui_val = str(st.session_state.get("sync_webhook_url_input") or "").strip()
    if ui_val.startswith("http"):
        return ui_val
    return str(DEFAULT_SYNC_WEBHOOK_URL or "").strip()


@st.cache_resource
def _get_cached_gspread_client(sa_json_str: str):
    """Caches authorized gspread Client (Read+Write) so multi-user sync is fast and quota-friendly."""
    import gspread
    from google.oauth2.service_account import Credentials

    sa_info = json.loads(sa_json_str)
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds = Credentials.from_service_account_info(sa_info, scopes=scopes)
    return gspread.authorize(creds)


def _get_gspread_client_if_ready():
    """Returns authorized gspread client if Service Account credentials + gspread are available."""
    sa_info = _get_service_account_info()
    if not sa_info:
        return None
    try:
        sa_json = json.dumps(sa_info, sort_keys=True)
        return _get_cached_gspread_client(sa_json)
    except Exception:
        return None


def get_cloud_sync_transport(gsheet_url: str = None) -> tuple:
    """
    Determines active cloud sync write/read transport.
    Returns (mode_key, label):
      - ("gspread", "Google Sheet (Service Account)")
      - ("webhook", "Google Sheet (Apps Script Web App)")
      - ("public_ro", "Google Sheet (Read-Only Link)")
      - ("local", "Local Only")
    """
    if _get_gspread_client_if_ready() is not None:
        return "gspread", "Google Sheet (Service Account)"
    if _get_sync_webhook_url():
        return "webhook", "Google Sheet (Apps Script)"
    url = gsheet_url or st.session_state.get("gsheet_url_input", DEFAULT_GSHEET_URL)
    sid, _ = parse_gsheet_url(url)
    if sid:
        return "public_ro", "Local + Public Sheet Read-Only"
    return "local", "Local Only"


def _encode_state_for_cloud(payload: dict):
    """Compresses portal state payload with zlib+base64 and splits into safe <=40k char chunks for Google Sheets."""
    slim = copy.deepcopy(payload)
    # Keep 5 most recent Undo steps in Cloud to keep payload ultra-compact (~3-6 KB!)
    if isinstance(slim.get("undo_stack"), list) and len(slim["undo_stack"]) > 5:
        slim["undo_stack"] = slim["undo_stack"][-5:]
    raw_json = json.dumps(slim, ensure_ascii=False)
    comp_b64 = base64.b64encode(zlib.compress(raw_json.encode("utf-8"), level=6)).decode("ascii")
    chunks = [
        comp_b64[i : i + CLOUD_CHUNK_SIZE]
        for i in range(0, len(comp_b64), CLOUD_CHUNK_SIZE)
    ] or [""]
    asgn_dict = slim.get("assignments") or {}
    meta = {
        "saved_epoch": int(slim.get("saved_epoch") or int(time.time() * 1000)),
        "saved_at": str(slim.get("saved_at") or now_mmt().strftime("%Y-%m-%d %I:%M:%S %p")),
        "sig": _compute_payload_sig(payload),
        "cleared": False,
        "encoding": "zlib_b64",
        "chunks": len(chunks),
        "assigned_count": sum(len(r.get("engineers", [])) for r in asgn_dict.values()) if isinstance(asgn_dict, dict) else 0,
        "active_ms": sum(1 for r in asgn_dict.values() if r.get("engineers")) if isinstance(asgn_dict, dict) else 0,
    }
    return meta, chunks


def _decode_state_from_cloud(meta: dict, chunks: list):
    """Reconstructs portal state dict from cloud meta + chunks."""
    if not isinstance(meta, dict):
        return None
    if meta.get("cleared"):
        return {
            "cleared": True,
            "saved_epoch": int(meta.get("saved_epoch") or 0),
            "saved_at": str(meta.get("saved_at") or ""),
        }
    joined = "".join(str(c or "") for c in (chunks or []))
    if not joined:
        return None
    try:
        if meta.get("encoding") == "zlib_b64":
            raw_bytes = zlib.decompress(base64.b64decode(joined.encode("ascii")))
            data = json.loads(raw_bytes.decode("utf-8"))
        else:
            data = json.loads(joined)
        if isinstance(data, dict):
            data["saved_epoch"] = int(meta.get("saved_epoch") or data.get("saved_epoch") or 0)
            data["saved_at"] = str(meta.get("saved_at") or data.get("saved_at") or "")
            return data
    except Exception:
        return None
    return None


def _get_or_create_state_ws(sh, state_tab: str, create_if_missing: bool = False):
    try:
        return sh.worksheet(state_tab)
    except Exception:
        target_low = state_tab.strip().lower()
        for candidate in sh.worksheets():
            if candidate.title.strip().lower() == target_low:
                return candidate
    if create_if_missing:
        ws = sh.add_worksheet(title=state_tab, rows=20, cols=4)
        ws.update(values=[["Key", "Value", "Updated At", "Info"]], range_name="A1:D1")
        return ws
    return None


@st.cache_data(ttl=8, show_spinner=False)
def fetch_cloud_state_meta(gsheet_url: str, state_tab: str, webhook_url: str = ""):
    """Lightweight poll: reads ONLY the tiny meta row from Google Sheet 'Portal State'."""
    sheet_id, _ = parse_gsheet_url(gsheet_url)

    # 1. Service Account (gspread)
    gc = _get_gspread_client_if_ready()
    if gc is not None and sheet_id:
        try:
            sh = gc.open_by_key(sheet_id)
            ws = _get_or_create_state_ws(sh, state_tab, create_if_missing=False)
            if ws is None:
                return None
            val = ws.acell("B2").value
            if val:
                return json.loads(val)
            return None
        except Exception:
            return None

    # 2. Google Apps Script Web App URL
    if webhook_url:
        try:
            sep = "&" if "?" in webhook_url else "?"
            url = f"{webhook_url}{sep}action=meta&tab={urllib.parse.quote(state_tab)}"
            req = urllib.request.Request(
                url,
                headers={"User-Agent": "Mozilla/5.0 (compatible; DailyDutyPortal/1.0)"},
            )
            with urllib.request.urlopen(req, timeout=12) as resp:
                body = json.loads(resp.read().decode("utf-8"))
            if isinstance(body, dict) and body.get("ok") and isinstance(body.get("meta"), dict):
                return body["meta"]
            return None
        except Exception:
            return None

    # 3. Public CSV read-only fallback
    if sheet_id:
        try:
            df = _fetch_gsheet_public_csv_df(sheet_id, state_tab, gid=None)
            if df is not None and not df.empty and df.shape[1] >= 2:
                first_key = str(df.iloc[0, 0]).strip().lower()
                if first_key == "meta" and pd.notna(df.iloc[0, 1]):
                    return json.loads(str(df.iloc[0, 1]))
        except Exception:
            return None
    return None


@st.cache_data(ttl=8, show_spinner=False)
def load_cloud_state_full(gsheet_url: str, state_tab: str, webhook_url: str = ""):
    """Loads full shared portal state from Google Sheet 'Portal State' tab."""
    sheet_id, _ = parse_gsheet_url(gsheet_url)

    # 1. Service Account (gspread)
    gc = _get_gspread_client_if_ready()
    if gc is not None and sheet_id:
        try:
            sh = gc.open_by_key(sheet_id)
            ws = _get_or_create_state_ws(sh, state_tab, create_if_missing=False)
            if ws is None:
                return None
            rows = ws.get_all_values()
            if len(rows) < 2 or len(rows[1]) < 2 or not rows[1][1]:
                return None
            meta = json.loads(rows[1][1])
            n_chunks = int(meta.get("chunks") or 0)
            chunks = [rows[2 + i][1] if (2 + i) < len(rows) and len(rows[2 + i]) >= 2 else "" for i in range(n_chunks)]
            return _decode_state_from_cloud(meta, chunks)
        except Exception:
            return None

    # 2. Google Apps Script Web App URL
    if webhook_url:
        try:
            sep = "&" if "?" in webhook_url else "?"
            url = f"{webhook_url}{sep}action=load&tab={urllib.parse.quote(state_tab)}"
            req = urllib.request.Request(
                url,
                headers={"User-Agent": "Mozilla/5.0 (compatible; DailyDutyPortal/1.0)"},
            )
            with urllib.request.urlopen(req, timeout=15) as resp:
                body = json.loads(resp.read().decode("utf-8"))
            if isinstance(body, dict) and body.get("ok") and isinstance(body.get("meta"), dict):
                return _decode_state_from_cloud(body["meta"], body.get("chunks", []))
            return None
        except Exception:
            return None

    # 3. Public CSV read-only fallback
    if sheet_id:
        try:
            df = _fetch_gsheet_public_csv_df(sheet_id, state_tab, gid=None)
            if df is not None and not df.empty and df.shape[1] >= 2:
                if str(df.iloc[0, 0]).strip().lower() == "meta" and pd.notna(df.iloc[0, 1]):
                    meta = json.loads(str(df.iloc[0, 1]))
                    n_chunks = int(meta.get("chunks") or 0)
                    chunks = [
                        str(df.iloc[1 + i, 1]) if (1 + i) < len(df) and pd.notna(df.iloc[1 + i, 1]) else ""
                        for i in range(n_chunks)
                    ]
                    return _decode_state_from_cloud(meta, chunks)
        except Exception:
            return None
    return None


def save_cloud_state(payload: dict, gsheet_url: str, state_tab: str, webhook_url: str = "") -> tuple:
    """
    Writes shared portal state to Google Sheet 'Portal State' tab.
    Returns (success_bool, message_str).
    """
    meta, chunks = _encode_state_for_cloud(payload)
    sheet_id, _ = parse_gsheet_url(gsheet_url)

    # 1. Service Account (gspread)
    gc = _get_gspread_client_if_ready()
    if gc is not None and sheet_id:
        try:
            sh = gc.open_by_key(sheet_id)
            ws = _get_or_create_state_ws(sh, state_tab, create_if_missing=True)
            rows_out = [
                ["Key", "Value", "Updated At", "Info"],
                [
                    "meta",
                    json.dumps(meta, ensure_ascii=False),
                    meta["saved_at"],
                    "Auto-synced by Daily Duty Portal (Do not edit manually)",
                ],
            ]
            for idx, ch in enumerate(chunks):
                rows_out.append([f"chunk_{idx}", ch, "", ""])
            # Pad 3 trailing blank rows to overwrite any older leftover chunks
            for _ in range(3):
                rows_out.append(["", "", "", ""])
            end_row = len(rows_out)
            if ws.row_count < end_row:
                ws.resize(rows=end_row + 5, cols=4)
            ws.update(values=rows_out, range_name=f"A1:D{end_row}")
            fetch_cloud_state_meta.clear()
            load_cloud_state_full.clear()
            return True, "Google Sheet (Service Account)"
        except Exception as exc:
            err_msg = str(exc)
            if "403" in err_msg or "PERMISSION_DENIED" in err_msg or "permission" in err_msg.lower():
                return False, "Google Sheet တွင် Service Account ကို Editor ခွင့်ပြုချက် ပေးရန် လိုအပ်ပါသည်။"
            return False, f"Google Sheet Sync Error: {err_msg}"

    # 2. Google Apps Script Web App URL
    if webhook_url:
        try:
            post_body = json.dumps(
                {"action": "save", "tab": state_tab, "meta": meta, "chunks": chunks},
                ensure_ascii=False,
            ).encode("utf-8")
            req = urllib.request.Request(
                webhook_url,
                data=post_body,
                headers={
                    "Content-Type": "application/json; charset=utf-8",
                    "User-Agent": "Mozilla/5.0 (compatible; DailyDutyPortal/1.0)",
                },
                method="POST",
            )
            with urllib.request.urlopen(req, timeout=20) as resp:
                resp_txt = resp.read().decode("utf-8", errors="ignore")
            try:
                parsed = json.loads(resp_txt)
                if isinstance(parsed, dict) and parsed.get("ok") is False:
                    return False, f"Apps Script Error: {parsed.get('error', 'Unknown')}"
            except Exception:
                pass
            fetch_cloud_state_meta.clear()
            load_cloud_state_full.clear()
            return True, "Google Sheet (Apps Script)"
        except Exception as exc:
            return False, f"Apps Script Sync Error: {exc}"

    return False, "not_configured"


def clear_cloud_state(gsheet_url: str, state_tab: str, webhook_url: str = "") -> tuple:
    """
    Writes a Manual-Clear tombstone to Google Sheet 'Portal State' so ALL laptops clear cleanly
    and never resurrect yesterday's cleared data from browser localStorage.
    """
    now_str = now_mmt().strftime("%Y-%m-%d %I:%M:%S %p")
    now_ep = int(time.time() * 1000)
    meta = {
        "saved_epoch": now_ep,
        "saved_at": now_str,
        "sig": "",
        "cleared": True,
        "encoding": "zlib_b64",
        "chunks": 0,
    }
    sheet_id, _ = parse_gsheet_url(gsheet_url)

    gc = _get_gspread_client_if_ready()
    if gc is not None and sheet_id:
        try:
            sh = gc.open_by_key(sheet_id)
            ws = _get_or_create_state_ws(sh, state_tab, create_if_missing=True)
            rows_out = [
                ["Key", "Value", "Updated At", "Info"],
                ["meta", json.dumps(meta, ensure_ascii=False), now_str, "Manually cleared by user"],
            ] + [["", "", "", ""] for _ in range(8)]
            ws.update(values=rows_out, range_name=f"A1:D{len(rows_out)}")
            fetch_cloud_state_meta.clear()
            load_cloud_state_full.clear()
            return True, "cleared"
        except Exception as exc:
            return False, str(exc)

    if webhook_url:
        try:
            post_body = json.dumps(
                {"action": "clear", "tab": state_tab, "meta": meta},
                ensure_ascii=False,
            ).encode("utf-8")
            req = urllib.request.Request(
                webhook_url,
                data=post_body,
                headers={
                    "Content-Type": "application/json; charset=utf-8",
                    "User-Agent": "Mozilla/5.0 (compatible; DailyDutyPortal/1.0)",
                },
                method="POST",
            )
            with urllib.request.urlopen(req, timeout=20) as resp:
                resp.read()
            fetch_cloud_state_meta.clear()
            load_cloud_state_full.clear()
            return True, "cleared"
        except Exception as exc:
            return False, str(exc)

    return False, "not_configured"


def _persist_current_state(force_cloud: bool = False):
    """
    Auto-saves current session state to:
      1) Shared Google Sheet ('Portal State' tab) -> Syncs to ALL laptops & never clears overnight!
      2) Server disk (.daily_duty_autosave.json)
      3) Browser localStorage payload
    STRICT GUARD: Never overwrites saved data with an empty state (only Manual Clear can erase).
    """
    if not st.session_state.get("_browser_checked", False):
        return
    if st.session_state.get("_pending_clear_id"):
        return

    payload = _build_current_state_payload()
    if not _has_meaningful_state(payload):
        return

    sig = _compute_payload_sig(payload)
    changed = sig != st.session_state.get("_last_saved_sig")
    if changed or force_cloud:
        now_str = now_mmt().strftime("%Y-%m-%d %I:%M:%S %p")
        now_ep = int(time.time() * 1000)
        payload["saved_at"] = now_str
        payload["saved_epoch"] = now_ep
        save_portal_state(payload)
        st.session_state._last_saved_sig = sig
        st.session_state._last_saved_time = now_str
        st.session_state._last_saved_epoch = now_ep
        st.session_state._browser_sync_payload = copy.deepcopy(payload)
        st.session_state._browser_sync_seq = st.session_state.get("_browser_sync_seq", 0) + 1

        gs_url = st.session_state.get("gsheet_url_input", DEFAULT_GSHEET_URL)
        st_tab = st.session_state.get("gsheet_state_tab_input", DEFAULT_GSHEET_STATE_TAB)
        wh_url = _get_sync_webhook_url()
        ok_cloud, msg_cloud = save_cloud_state(payload, gs_url, st_tab, webhook_url=wh_url)
        if ok_cloud:
            st.session_state._cloud_sync_ok = True
            st.session_state._cloud_sync_error = None
            st.session_state._cloud_last_sync_at = now_str
        elif msg_cloud != "not_configured":
            st.session_state._cloud_sync_ok = False
            st.session_state._cloud_sync_error = msg_cloud


# ==========================================
# DATA LOADING & CLEANING HELPERS
# ==========================================
def get_city_group(area: str) -> str:
    return "Mandalay" if str(area).strip() in MDY_AREAS else "Other City"


def get_hard_cap(role: str) -> int:
    return 5 if str(role).strip().lower() == "junior" else 6


def _refresh_ms_flags(rec):
    apps = {e["App"] for e in rec["engineers"]}
    cities = {e["City Group"] for e in rec["engineers"]}
    rec["is_dual"] = len(apps) > 1
    rec["is_multi_city"] = len(cities) > 1


def _get_display_city_group(rec):
    cities = sorted({e["City Group"] for e in rec["engineers"]})
    if len(cities) > 1:
        return " + ".join(cities)
    if len(cities) == 1:
        return cities[0]
    return rec["city_group"]


def order_bad_priorities_leader_last(priorities, ms_lookup):
    """Orders Bad Eng priority MS with Non-Leaders first (C->F) and Leaders strictly LAST."""
    non_leaders = []
    leaders = []
    for p in priorities:
        role = ms_lookup.get(p, {}).get("Role", "")
        if str(role).strip().lower() == "leader":
            leaders.append(p)
        else:
            non_leaders.append(p)
    return non_leaders + leaders


def normalize_app_label(app_name: str) -> str:
    s = str(app_name).strip()
    if "chatwoot" in s.lower() or "first byte" in s.lower():
        return "First Byte/Chatwoot"
    if "g-chat" in s.lower() or "google" in s.lower():
        return "G-Chat"
    return s


def _clean_eng_dataframe(raw_df: pd.DataFrame) -> pd.DataFrame:
    """
    Cleans Engineer master DataFrame from either Excel or Google Sheets ('Eng Data' tab).
    Auto-detects header row & Engineer/Area/App columns even if extra columns exist.
    """
    if raw_df is None or raw_df.empty:
        raise ValueError("Eng Data tab ထဲတွင် Data မရှိပါ။")

    df = raw_df.copy()

    def _find_cols(cols_list):
        norm = [str(c).strip().lower() for c in cols_list]
        eng_idx = None
        area_idx = None
        app_idx = None
        for idx, c in enumerate(norm):
            if eng_idx is None and (
                "engineer" in c or c in ("eng", "eng name", "eng list", "name", "engineer name", "engineer list")
            ):
                eng_idx = idx
            elif area_idx is None and ("area" in c or "zone" in c or "region" in c or "location" in c):
                area_idx = idx
            elif app_idx is None and ("app" in c or "chat" in c or "platform" in c):
                app_idx = idx
        return eng_idx, area_idx, app_idx

    eng_i, area_i, app_i = _find_cols(df.columns.tolist())

    if eng_i is None or area_i is None or app_i is None:
        max_scan = min(5, len(df))
        for r_idx in range(max_scan):
            row_vals = [str(v).strip() if pd.notna(v) else "" for v in df.iloc[r_idx].tolist()]
            c_e, c_a, c_p = _find_cols(row_vals)
            if c_e is not None and (c_a is not None or c_p is not None):
                df = df.iloc[r_idx + 1 :].copy()
                df.columns = row_vals
                eng_i, area_i, app_i = c_e, c_a, c_p
                break

    if eng_i is None or area_i is None or app_i is None:
        if df.shape[1] < 3:
            raise ValueError("Eng Data တွင် အနည်းဆုံး Column 3 ခု (Engineer List, Area, App) ပါရန် လိုအပ်ပါသည်။")
        eng_i, area_i, app_i = 0, 1, 2

    out = pd.DataFrame(
        {
            "Engineer List": df.iloc[:, eng_i],
            "Area": df.iloc[:, area_i],
            "App": df.iloc[:, app_i],
        }
    )
    out = out.dropna(subset=["Engineer List"]).copy()
    out["Engineer List"] = out["Engineer List"].astype(str).str.strip()
    out["Area"] = out["Area"].fillna("").astype(str).str.strip()
    out["App"] = out["App"].fillna("").astype(str).apply(normalize_app_label)
    out = out[out["Engineer List"] != ""]
    out = out[~out["Engineer List"].str.lower().isin({"nan", "engineer list", "engineer name", "eng name"})]
    out = out.drop_duplicates(subset=["Engineer List"], keep="first").reset_index(drop=True)
    if out.empty:
        raise ValueError("Eng Data tab ထဲတွင် Engineer စာရင်း မတွေ့ပါ။")
    return out


def _clean_ms_dataframe(raw_df: pd.DataFrame) -> pd.DataFrame:
    """
    Cleans MS Support master DataFrame from either Excel or Google Sheets ('MS Data' tab).
    Auto-detects MS Name, Region, Role columns.
    """
    if raw_df is None or raw_df.empty:
        raise ValueError("MS Data tab ထဲတွင် Data မရှိပါ။")

    df = raw_df.copy()

    def _find_ms_cols(cols_list):
        norm = [str(c).strip().lower() for c in cols_list]
        ms_i = reg_i = role_i = None
        for idx, c in enumerate(norm):
            if ms_i is None and ("ms" in c or c in ("name", "support", "ms list", "ms name")):
                ms_i = idx
            elif reg_i is None and ("region" in c or "city" in c or "branch" in c or "loc" in c):
                reg_i = idx
            elif role_i is None and ("role" in c or "level" in c or "rank" in c or "position" in c):
                role_i = idx
        return ms_i, reg_i, role_i

    ms_i, reg_i, role_i = _find_ms_cols(df.columns.tolist())

    if ms_i is None or reg_i is None or role_i is None:
        max_scan = min(5, len(df))
        for r_idx in range(max_scan):
            row_vals = [str(v).strip() if pd.notna(v) else "" for v in df.iloc[r_idx].tolist()]
            c_m, c_rg, c_rl = _find_ms_cols(row_vals)
            if c_m is not None and (c_rg is not None or c_rl is not None):
                df = df.iloc[r_idx + 1 :].copy()
                df.columns = row_vals
                ms_i, reg_i, role_i = c_m, c_rg, c_rl
                break

    if ms_i is None or reg_i is None or role_i is None:
        if df.shape[1] < 3:
            raise ValueError("MS Data တွင် အနည်းဆုံး Column 3 ခု (MS Name, Region, Role) ပါရန် လိုအပ်ပါသည်။")
        ms_i, reg_i, role_i = 0, 1, 2

    out = pd.DataFrame(
        {
            "MS Name": df.iloc[:, ms_i],
            "Region": df.iloc[:, reg_i],
            "Role": df.iloc[:, role_i],
        }
    )
    out = out.dropna(subset=["MS Name"]).copy()
    out["MS Name"] = out["MS Name"].astype(str).str.strip()
    out["Region"] = out["Region"].fillna("").astype(str).str.strip().str.upper()
    out["Role"] = out["Role"].fillna("").astype(str).str.strip().str.title()
    out = out[out["MS Name"] != ""]
    out = out[~out["MS Name"].str.lower().isin({"nan", "ms name", "ms list"})]
    out = out.drop_duplicates(subset=["MS Name"], keep="first").reset_index(drop=True)
    if out.empty:
        raise ValueError("MS Data tab ထဲတွင် MS စာရင်း မတွေ့ပါ။")
    return out


def _parse_bad_eng_dataframe(raw_df: pd.DataFrame) -> dict:
    """
    Parses Bad Eng priority rules from either Excel or Google Sheets ('Bad Eng' tab).
    Supports any number of priority MS columns (Col C, D, E, F, G, ...).
    """
    if raw_df is None or raw_df.empty:
        return {}

    df = raw_df.copy()
    norm_cols = [str(c).strip().lower() for c in df.columns.tolist()]

    # Find Eng Name column (default index 1 = Column B: Zone | Eng Name | MS Name...)
    eng_col_idx = None
    for idx, c in enumerate(norm_cols):
        if "eng" in c or c in ("engineer", "engineer name", "engineer list", "eng name"):
            eng_col_idx = idx
            break
    if eng_col_idx is None:
        eng_col_idx = 1 if df.shape[1] >= 3 else 0

    prio_start_idx = eng_col_idx + 1
    bad_map = {}

    for _, row in df.iterrows():
        if len(row) <= prio_start_idx or pd.isna(row.iloc[eng_col_idx]):
            continue
        ename = str(row.iloc[eng_col_idx]).strip()
        if not ename or ename.lower() in {"nan", "eng name", "engineer name", "engineer list"}:
            continue
        priorities = []
        seen_p = set()
        for v in row.iloc[prio_start_idx:]:
            if pd.isna(v):
                continue
            p_str = str(v).strip()
            if p_str and p_str.lower() not in {"nan", "ms name"} and p_str not in seen_p:
                priorities.append(p_str)
                seen_p.add(p_str)
        if priorities:
            bad_map[ename] = priorities

    return bad_map


def parse_gsheet_url(url_or_id: str):
    """Extracts (spreadsheet_id, gid_or_None) from a Google Sheets URL or raw ID."""
    s = str(url_or_id or "").strip()
    if not s:
        return None, None
    m_id = re.search(r"/spreadsheets/d/([a-zA-Z0-9-_]+)", s)
    sheet_id = m_id.group(1) if m_id else (s if re.fullmatch(r"[a-zA-Z0-9-_]{20,}", s) else None)
    m_gid = re.search(r"[#&?]gid=(\d+)", s)
    gid = m_gid.group(1) if m_gid else None
    return sheet_id, gid


def _get_service_account_info():
    """Checks Streamlit secrets or local JSON file for Google Service Account credentials."""
    try:
        for secret_key in ("gcp_service_account", "google_service_account", "google_credentials", "gspread"):
            if secret_key in st.secrets:
                val = st.secrets[secret_key]
                if isinstance(val, str):
                    return json.loads(val)
                return dict(val)
    except Exception:
        pass

    for local_fname in ("service_account.json", "credentials.json"):
        local_path = os.path.join(os.getcwd(), local_fname)
        if os.path.exists(local_path):
            try:
                with open(local_path, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                pass
    return None


def _read_gspread_tab_df(sh, tab_name: str, allow_empty: bool = False) -> pd.DataFrame:
    ws = None
    try:
        ws = sh.worksheet(tab_name)
    except Exception:
        target_low = tab_name.strip().lower()
        for candidate in sh.worksheets():
            if candidate.title.strip().lower() == target_low:
                ws = candidate
                break
    if ws is None:
        if allow_empty:
            return pd.DataFrame()
        raise ValueError(f"Google Sheet ထဲတွင် '{tab_name}' Tab မတွေ့ပါ။")

    rows = ws.get_all_values()
    if not rows or len(rows) < 2:
        if allow_empty:
            return pd.DataFrame()
        raise ValueError(f"'{tab_name}' Tab ထဲတွင် Data မရှိပါ။")
    # Pad rows to uniform width
    max_len = max(len(r) for r in rows)
    header = [str(c) for c in rows[0]] + [f"Unnamed_{i}" for i in range(len(rows[0]), max_len)]
    body = [r + [""] * (max_len - len(r)) for r in rows[1:]]
    return pd.DataFrame(body, columns=header)


def _fetch_gsheet_public_csv_df(sheet_id: str, tab_name: str, gid=None) -> pd.DataFrame:
    """Fetches a single tab from Google Sheets via public CSV export (using headers=1 to prevent row merging)."""
    encoded_tab = urllib.parse.quote(tab_name.strip())
    urls_to_try = [
        f"https://docs.google.com/spreadsheets/d/{sheet_id}/gviz/tq?tqx=out:csv&sheet={encoded_tab}&headers=1"
    ]
    if gid:
        urls_to_try.append(
            f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv&gid={gid}"
        )

    last_err = None
    for url in urls_to_try:
        try:
            req = urllib.request.Request(
                url,
                headers={"User-Agent": "Mozilla/5.0 (compatible; DailyDutyPortal/1.0)"},
            )
            with urllib.request.urlopen(req, timeout=15) as resp:
                raw_bytes = resp.read()
                content_type = str(resp.headers.get("Content-Type", "")).lower()
            head_txt = raw_bytes[:500].decode("utf-8", errors="ignore").lower()
            if (
                "text/html" in content_type
                or "<!doctype html" in head_txt
                or "<html" in head_txt
                or "accounts.google.com" in head_txt
            ):
                raise PermissionError(
                    "Google Sheet သည် Private ဖြစ်နေပါသည်။ Share → 'Anyone with the link (Viewer)' ဖွင့်ပေးပါ (သို့မဟုတ် Streamlit Secrets ထဲတွင် Service Account ထည့်ပေးပါ)။"
                )
            return pd.read_csv(io.BytesIO(raw_bytes))
        except PermissionError:
            raise
        except Exception as exc:
            last_err = exc
    raise RuntimeError(f"Google Sheet မှ '{tab_name}' ဖတ်မရပါ: {last_err}")


@st.cache_data(ttl=60, show_spinner=False)
def load_all_master_from_gsheet(
    gsheet_url: str,
    eng_tab: str = DEFAULT_GSHEET_ENG_TAB,
    ms_tab: str = DEFAULT_GSHEET_MS_TAB,
    bad_tab: str = DEFAULT_GSHEET_BAD_TAB,
):
    """
    Loads ALL 3 Master Data tabs ('Eng Data', 'MS Data', 'Bad Eng') directly from Google Sheets!
    Auto-refreshes every 60 seconds (or immediately when Sync Now is clicked).
    Returns (eng_df, ms_df, bad_map, auth_mode, synced_at).
    """
    sheet_id, gid = parse_gsheet_url(gsheet_url)
    if not sheet_id:
        raise ValueError("Google Sheet URL မမှန်ကန်ပါ။")

    gc = _get_gspread_client_if_ready()
    if gc is not None:
        try:
            sh = gc.open_by_key(sheet_id)

            eng_raw = _read_gspread_tab_df(sh, eng_tab, allow_empty=False)
            ms_raw = _read_gspread_tab_df(sh, ms_tab, allow_empty=False)
            bad_raw = _read_gspread_tab_df(sh, bad_tab, allow_empty=True)

            eng_df = _clean_eng_dataframe(eng_raw)
            ms_df = _clean_ms_dataframe(ms_raw)
            bad_map = _parse_bad_eng_dataframe(bad_raw)
            return eng_df, ms_df, bad_map, "Service Account (Private)", now_mmt().strftime("%I:%M:%S %p")
        except ImportError:
            pass

    # Public / Anyone-with-link CSV mode
    eng_raw = _fetch_gsheet_public_csv_df(
        sheet_id,
        eng_tab,
        gid=gid if eng_tab.strip().lower() == DEFAULT_GSHEET_ENG_TAB.lower() else None,
    )
    ms_raw = _fetch_gsheet_public_csv_df(sheet_id, ms_tab, gid=None)
    try:
        bad_raw = _fetch_gsheet_public_csv_df(sheet_id, bad_tab, gid=None)
    except Exception:
        bad_raw = pd.DataFrame()

    eng_df = _clean_eng_dataframe(eng_raw)
    ms_df = _clean_ms_dataframe(ms_raw)
    bad_map = _parse_bad_eng_dataframe(bad_raw)
    return eng_df, ms_df, bad_map, "Google Sheet Link", now_mmt().strftime("%I:%M:%S %p")


def sync_live_assignments_with_master(assignments, unassigned, eng_df, bad_map, ms_df):
    """
    Syncs Area, City Group, App, Bad Eng rules, and MS Role/Region/Hard Cap on existing live assignments
    whenever Master Data is updated from Google Sheets.
    Returns (updated_count, change_notes_list).
    """
    if assignments is None:
        return 0, []
    eng_lookup = eng_df.set_index("Engineer List").to_dict("index")
    ms_lookup = ms_df.set_index("MS Name").to_dict("index")
    updated_count = 0
    notes = []

    for ms_name, rec in assignments.items():
        if ms_name in ms_lookup:
            m_info = ms_lookup[ms_name]
            new_reg = m_info["Region"]
            new_role = m_info["Role"]
            new_cap = get_hard_cap(new_role)
            if rec["ms"].get("Region") != new_reg or rec["ms"].get("Role") != new_role:
                rec["ms"]["Region"] = new_reg
                rec["ms"]["Role"] = new_role
                rec["ms"]["Hard Cap"] = new_cap
                notes.append(f"MS {ms_name}: {new_reg}/{new_role}")
                updated_count += 1

        for e in rec["engineers"]:
            ename = e["Engineer List"]
            if ename in eng_lookup:
                info = eng_lookup[ename]
                new_area = info["Area"]
                new_city = get_city_group(new_area)
                new_app = info["App"]
                if e["Area"] != new_area or e["App"] != new_app:
                    notes.append(f"{ename}: {e['Area']}/{e['App']} → {new_area}/{new_app}")
                    e["Area"] = new_area
                    e["City Group"] = new_city
                    e["App"] = new_app
                    updated_count += 1
            new_is_bad = ename in bad_map
            new_prios = order_bad_priorities_leader_last(bad_map.get(ename, []), ms_lookup)
            if e.get("Is Bad") != new_is_bad or e.get("Bad Priorities") != new_prios:
                e["Is Bad"] = new_is_bad
                e["Bad Priorities"] = new_prios
                updated_count += 1
        _refresh_ms_flags(rec)

    for e in unassigned or []:
        ename = e["Engineer List"]
        if ename in eng_lookup:
            info = eng_lookup[ename]
            new_area = info["Area"]
            new_city = get_city_group(new_area)
            new_app = info["App"]
            if e["Area"] != new_area or e["App"] != new_app:
                notes.append(f"{ename}: {e['Area']}/{e['App']} → {new_area}/{new_app}")
                e["Area"] = new_area
                e["City Group"] = new_city
                e["App"] = new_app
                updated_count += 1
        e["Is Bad"] = ename in bad_map
        e["Bad Priorities"] = order_bad_priorities_leader_last(bad_map.get(ename, []), ms_lookup)

    return updated_count, notes


def load_master_data(file_source):
    eng_df_raw = pd.read_excel(file_source, sheet_name="Eng Data")
    ms_df_raw = pd.read_excel(file_source, sheet_name="MS Data")
    bad_df_raw = pd.read_excel(file_source, sheet_name="Bad Eng")

    eng_df = _clean_eng_dataframe(eng_df_raw)
    ms_df = _clean_ms_dataframe(ms_df_raw)
    bad_map = _parse_bad_eng_dataframe(bad_df_raw)
    return eng_df, ms_df, bad_map


def parse_text_list(raw_text: str):
    if not raw_text:
        return []
    lines = []
    normalized = raw_text.replace("\t", "\n").replace(",", "\n")
    for line in normalized.splitlines():
        item = line.strip()
        if item:
            lines.append(item)
    return list(dict.fromkeys(lines))


def extract_names_from_uploaded_file(uploaded_file, key_prefix: str, preferred_keywords: list):
    """Reads an uploaded Excel (.xlsx/.xls) or CSV file and lets the user pick sheet & column."""
    if uploaded_file is None:
        return []
    try:
        fname = uploaded_file.name.lower()
        if fname.endswith(".csv"):
            uploaded_file.seek(0)
            df = pd.read_csv(uploaded_file)
        else:
            uploaded_file.seek(0)
            xls = pd.ExcelFile(uploaded_file)
            sheets = xls.sheet_names
            default_sh_idx = 0
            for idx, s in enumerate(sheets):
                if any(kw in s.lower() for kw in preferred_keywords):
                    default_sh_idx = idx
                    break
            selected_sheet = st.selectbox(
                "Sheet ရွေးပါ",
                options=sheets,
                index=default_sh_idx,
                key=f"{key_prefix}_sheet",
            )
            uploaded_file.seek(0)
            df = pd.read_excel(uploaded_file, sheet_name=selected_sheet)

        if df.empty:
            st.warning("ရွေးထားသော Sheet/File ထဲတွင် Data မရှိပါ။")
            return []

        cols = [str(c) for c in df.columns.tolist()]
        df.columns = cols
        default_col_idx = 0
        for idx, c in enumerate(cols):
            if any(kw in c.lower() for kw in preferred_keywords):
                default_col_idx = idx
                break

        selected_col = st.selectbox(
            "နာမည်ပါသော Column ရွေးပါ",
            options=cols,
            index=default_col_idx,
            key=f"{key_prefix}_col",
        )
        raw_vals = df[selected_col].dropna().astype(str).str.strip().tolist()
        return list(dict.fromkeys([v for v in raw_vals if v != ""]))
    except Exception as exc:
        st.error(f"ဖိုင်ဖတ်ရာတွင် Error ဖြစ်နေပါသည်: {exc}")
        return []


def match_names_case_insensitive(raw_names, master_list):
    lookup = {m.lower(): m for m in master_list}
    matched, unmatched = [], []
    seen = set()
    for name in raw_names:
        key = str(name).strip().lower()
        if key in lookup:
            canonical = lookup[key]
            if canonical not in seen:
                matched.append(canonical)
                seen.add(canonical)
        else:
            unmatched.append(str(name).strip())
    return matched, unmatched


# ==========================================
# CORE ASSIGNMENT ENGINE
# ==========================================
def compute_targets_for_bucket(ms_list, num_engs, zero_leader_name=None):
    targets = {m["MS Name"]: 0 for m in ms_list}
    if num_engs == 0 or not ms_list:
        return targets, num_engs, (num_engs * 10000, 0, 0, 0)

    regulars = [m for m in ms_list if m["Role"] != "Leader"]
    active_leaders = [
        m for m in ms_list if m["Role"] == "Leader" and m["MS Name"] != zero_leader_name
    ]
    zero_leaders = [
        m for m in ms_list if m["Role"] == "Leader" and m["MS Name"] == zero_leader_name
    ]

    rem = num_engs

    def distribute(group, cap_limit):
        nonlocal rem
        if rem <= 0 or not group:
            return
        while rem > 0:
            eligible = [
                m
                for m in group
                if targets[m["MS Name"]] < min(cap_limit, get_hard_cap(m["Role"]))
            ]
            if not eligible:
                break
            eligible.sort(
                key=lambda m: (
                    targets[m["MS Name"]],
                    0 if m["Role"] == "Senior" else 1,
                    m["MS Name"],
                )
            )
            targets[eligible[0]["MS Name"]] += 1
            rem -= 1

    # Stage 1a: Regular MS up to Min 4
    distribute(regulars, 4)
    # Stage 1b: Active Leader up to 3 (normal cap when 2 Leaders exist, 1 is 0 and 1 is 3)
    distribute(active_leaders, 3)
    # Stage 1c: Regular MS up to Average 5
    distribute(regulars, 5)
    # Stage 2: Wake up Zero Leader up to 3 (if regular MS at 5 isn't enough)
    distribute(zero_leaders, 3)
    # Stage 3: Push Leaders up to 5 (when MS list is small & Eng list is large)
    distribute(active_leaders, 5)
    distribute(zero_leaders, 5)
    # Stage 4: Push Senior MS up to 6 (Junior stays strictly <= 5)
    seniors = [m for m in regulars if m["Role"] == "Senior"]
    distribute(seniors, 6)
    # Stage 5: Absolute last resort -> Leaders up to 6
    distribute(active_leaders, 6)
    distribute(zero_leaders, 6)

    overflow = rem
    n_six_leader = sum(
        1 for m in ms_list if m["Role"] == "Leader" and targets[m["MS Name"]] == 6
    )
    n_six_senior = sum(
        1 for m in ms_list if m["Role"] == "Senior" and targets[m["MS Name"]] == 6
    )
    # Penalize wasting ANY MS (Regular OR Leader) on only 1-2 isolated engineers
    # so 1-2 isolated engineers (e.g. MEO G-Chat) always surface in the Dual App Exception Alert!
    n_very_low_any = sum(
        1 for m in ms_list if 0 < targets[m["MS Name"]] <= 2
    )
    n_three_reg = sum(1 for m in regulars if targets[m["MS Name"]] == 3)
    n_unused_reg = sum(1 for m in regulars if targets[m["MS Name"]] == 0)
    n_leader_over_3 = sum(
        max(0, targets[m["MS Name"]] - 3) for m in ms_list if m["Role"] == "Leader"
    )
    n_zero_leader_used = sum(targets[m["MS Name"]] for m in zero_leaders)

    score = (
        overflow * 10000 + n_very_low_any * 25000,
        n_six_leader * 500 + n_six_senior * 100 + n_three_reg * 80,
        n_unused_reg * 40,
        n_zero_leader_used * 15 + n_leader_over_3 * 8,
    )
    return targets, overflow, score


def run_auto_assignment(
    today_eng_names,
    today_ms_names,
    eng_df,
    ms_df,
    bad_map,
    preferred_zero_leader="None",
    selected_gchat_ms=None,
    strict_gchat_ms=True,
    car_share_engs=None,
):
    eng_lookup = eng_df.set_index("Engineer List").to_dict("index")
    ms_lookup = ms_df.set_index("MS Name").to_dict("index")

    car_share_set = set(car_share_engs or [])

    engs = []
    for name in dict.fromkeys(today_eng_names):
        if name in eng_lookup:
            info = eng_lookup[name]
            engs.append(
                {
                    "Engineer List": name,
                    "Area": info["Area"],
                    "City Group": get_city_group(info["Area"]),
                    "App": info["App"],
                    "Is Bad": name in bad_map,
                    "Is Car Share": name in car_share_set,
                    "Bad Priorities": order_bad_priorities_leader_last(
                        bad_map.get(name, []), ms_lookup
                    ),
                }
            )

    ms_all = []
    for name in dict.fromkeys(today_ms_names):
        if name in ms_lookup:
            info = ms_lookup[name]
            ms_all.append(
                {
                    "MS Name": name,
                    "Region": info["Region"],
                    "Role": info["Role"],
                    "Hard Cap": get_hard_cap(info["Role"]),
                }
            )

    if not engs or not ms_all:
        return {}, engs, None, []

    # User-selected G-Chat MS (filtered to today's on-duty MS)
    ms_on_duty_names = {m["MS Name"] for m in ms_all}
    locked_gc_set = {m for m in (selected_gchat_ms or []) if m in ms_on_duty_names}
    use_strict_gc = bool(locked_gc_set) and bool(strict_gchat_ms)

    # Determine Zero Leader: Only set a Leader to 0 if explicitly selected (default "None" = all Leaders active)
    leaders = [m for m in ms_all if m["Role"] == "Leader"]
    zero_leader_name = None
    if (
        leaders
        and preferred_zero_leader
        and preferred_zero_leader != "None"
        and any(m["MS Name"] == preferred_zero_leader for m in leaders)
    ):
        zero_leader_name = preferred_zero_leader

    buckets = defaultdict(list)
    for e in engs:
        buckets[(e["City Group"], e["App"])].append(e)

    mdy_cw = buckets[("Mandalay", "First Byte/Chatwoot")]
    mdy_gc = buckets[("Mandalay", "G-Chat")]
    oc_cw = buckets[("Other City", "First Byte/Chatwoot")]
    oc_gc = buckets[("Other City", "G-Chat")]

    active_leader_dual_buffer = sum(
        3 for m in leaders if m["MS Name"] != zero_leader_name
    )

    def best_app_split(pool, cw_engs, gc_engs, bad_locked_cw=set()):
        cw_n, gc_n = len(cw_engs), len(gc_engs)
        if cw_n == 0 and gc_n == 0:
            return ([], [], {}, {}, 0, (0, 0, 0, 0))

        forced_gc = [m for m in pool if m["MS Name"] in locked_gc_set]
        locked_cw = [
            m for m in pool
            if m["MS Name"] in bad_locked_cw and m["MS Name"] not in locked_gc_set
        ]
        flex = [
            m for m in pool
            if m["MS Name"] not in locked_gc_set and m["MS Name"] not in bad_locked_cw
        ]

        # Strict G-Chat MS mode: ONLY user-selected G-Chat MS go to G-Chat; all others stay in CW
        if use_strict_gc:
            cw_ms = locked_cw + flex
            gc_ms = forced_gc
            t_cw, ov_cw, sc_cw = compute_targets_for_bucket(
                cw_ms, cw_n, zero_leader_name
            )
            t_gc, ov_gc, sc_gc = compute_targets_for_bucket(
                gc_ms, gc_n, zero_leader_name
            )
            spare_cw = sum(
                get_hard_cap(m["Role"]) - t_cw.get(m["MS Name"], 0) for m in cw_ms
            )
            spare_gc = sum(
                get_hard_cap(m["Role"]) - t_gc.get(m["MS Name"], 0) for m in gc_ms
            )
            unabsorbable = max(0, ov_gc - (spare_cw + active_leader_dual_buffer)) + max(0, ov_cw - (spare_gc + active_leader_dual_buffer))
            comb_sc = (
                unabsorbable * 100000 + sc_cw[0] + sc_gc[0],
                sc_cw[1] + sc_gc[1],
                sc_cw[2] + sc_gc[2],
                sc_cw[3] + sc_gc[3],
            )
            return (cw_ms, gc_ms, t_cw, t_gc, ov_cw + ov_gc, comb_sc)

        if cw_n == 0:
            t, ov, sc = compute_targets_for_bucket(pool, gc_n, zero_leader_name)
            return ([], pool, {}, t, ov, sc)
        if gc_n == 0:
            # Keep forced_gc in CW if there are 0 G-Chat engineers in this city
            t, ov, sc = compute_targets_for_bucket(pool, cw_n, zero_leader_name)
            return (pool, [], t, {}, ov, sc)

        flex.sort(
            key=lambda m: (
                0
                if m["Role"] == "Senior"
                else (
                    1
                    if m["Role"] == "Junior"
                    else (2 if m["MS Name"] != zero_leader_name else 3)
                ),
                m["MS Name"],
            )
        )

        best_res = None
        best_sc = None
        for k in range(len(flex) + 1):
            candidates = []
            if k == 0:
                candidates.append((locked_cw + flex, forced_gc))
            elif k == len(flex):
                candidates.append((locked_cw, forced_gc + flex))
            else:
                candidates.append((locked_cw + flex[k:], forced_gc + flex[:k]))
                candidates.append((locked_cw + flex[:-k], forced_gc + flex[-k:]))

            for cw_ms, gc_ms in candidates:
                t_cw, ov_cw, sc_cw = compute_targets_for_bucket(
                    cw_ms, cw_n, zero_leader_name
                )
                t_gc, ov_gc, sc_gc = compute_targets_for_bucket(
                    gc_ms, gc_n, zero_leader_name
                )
                spare_cw = sum(
                    get_hard_cap(m["Role"]) - t_cw.get(m["MS Name"], 0) for m in cw_ms
                )
                spare_gc = sum(
                    get_hard_cap(m["Role"]) - t_gc.get(m["MS Name"], 0) for m in gc_ms
                )
                unabsorbable = max(0, ov_gc - (spare_cw + active_leader_dual_buffer)) + max(0, ov_cw - (spare_gc + active_leader_dual_buffer))
                comb_sc = (
                    unabsorbable * 100000 + sc_cw[0] + sc_gc[0],
                    sc_cw[1] + sc_gc[1],
                    sc_cw[2] + sc_gc[2],
                    sc_cw[3] + sc_gc[3],
                )
                if best_sc is None or comb_sc < best_sc:
                    best_sc = comb_sc
                    best_res = (cw_ms, gc_ms, t_cw, t_gc, ov_cw + ov_gc, comb_sc)
        return best_res

    # Dynamically lock Non-Leader Bad Eng Priority MS into Mandalay CW so Bad Engs spread evenly
    # Exclude any MS explicitly chosen by the user for G-Chat!
    mdy_bad_cw = [e for e in mdy_cw if e["Is Bad"]]
    mdy_bad_locked = set()
    if mdy_bad_cw:
        ordered_unique_prio = []
        seen_p = set()
        for e in mdy_bad_cw:
            for p in e["Bad Priorities"]:
                if p not in seen_p:
                    ordered_unique_prio.append(p)
                    seen_p.add(p)
        ordered_unique_prio = order_bad_priorities_leader_last(ordered_unique_prio, ms_lookup)

        ms_on_duty_map = {m["MS Name"]: m for m in ms_all}
        avail_non_leader = [
            p for p in ordered_unique_prio
            if p in ms_on_duty_map
            and p not in locked_gc_set
            and ms_on_duty_map[p]["Role"] != "Leader"
        ]
        avail_leader = [
            p for p in ordered_unique_prio
            if p in ms_on_duty_map
            and p not in locked_gc_set
            and ms_on_duty_map[p]["Role"] == "Leader"
        ]

        approx_cw_ms_slots = max(1, (len(mdy_cw) + 3) // 4)
        max_non_leader_lock = min(len(avail_non_leader), len(mdy_bad_cw), approx_cw_ms_slots)
        for p in avail_non_leader[:max_non_leader_lock]:
            mdy_bad_locked.add(p)

        if len(mdy_bad_locked) * 3 < len(mdy_bad_cw):
            for p in avail_leader:
                if len(mdy_bad_locked) >= approx_cw_ms_slots:
                    break
                mdy_bad_locked.add(p)
                if len(mdy_bad_locked) * 3 >= len(mdy_bad_cw):
                    break

    # Leaders can handle ANY Area (Mandalay OR Other City), so put ALL Leaders into flex_city_pool alongside YGN MS
    mdy_pool = [m for m in ms_all if m["Role"] != "Leader" and m["Region"] in ("MDY", "BGO")]
    oc_pool = [m for m in ms_all if m["Role"] != "Leader" and m["Region"] == "NPW"]
    flex_city_pool = [m for m in ms_all if m["Role"] == "Leader" or m["Region"] == "YGN"]

    mdy_total = len(mdy_cw) + len(mdy_gc)
    oc_total = len(oc_cw) + len(oc_gc)

    warnings_list = []

    # If user explicitly picked a non-Leader NPW MS for G-Chat when only MDY has G-Chat engineers (or vice versa), route it where G-Chat exists
    if locked_gc_set:
        if len(oc_gc) == 0 and len(mdy_gc) > 0:
            moved_npw_gc = [m for m in oc_pool if m["MS Name"] in locked_gc_set]
            if moved_npw_gc:
                oc_pool = [m for m in oc_pool if m["MS Name"] not in locked_gc_set]
                mdy_pool = mdy_pool + moved_npw_gc
                warnings_list.append(
                    f"Other City G-Chat Engineer မရှိသောကြောင့် ရွေးထားသော G-Chat MS ({', '.join(m['MS Name'] for m in moved_npw_gc)}) ကို Mandalay G-Chat သို့ ချပေးထားပါသည်။"
                )
        elif len(mdy_gc) == 0 and len(oc_gc) > 0:
            moved_mdy_gc = [m for m in mdy_pool if m["MS Name"] in locked_gc_set]
            if moved_mdy_gc:
                mdy_pool = [m for m in mdy_pool if m["MS Name"] not in locked_gc_set]
                oc_pool = oc_pool + moved_mdy_gc
                warnings_list.append(
                    f"Mandalay G-Chat Engineer မရှိသောကြောင့် ရွေးထားသော G-Chat MS ({', '.join(m['MS Name'] for m in moved_mdy_gc)}) ကို Other City G-Chat သို့ ချပေးထားပါသည်။"
                )

    if oc_total == 0:
        res_mdy = best_app_split(ms_all, mdy_cw, mdy_gc, mdy_bad_locked)
        res_oc = ([], [], {}, {}, 0, (0, 0, 0, 0))
    elif mdy_total == 0:
        res_mdy = ([], [], {}, {}, 0, (0, 0, 0, 0))
        res_oc = best_app_split(ms_all, oc_cw, oc_gc, set())
    else:
        flex_gc = sorted(
            [m for m in flex_city_pool if m["MS Name"] in locked_gc_set],
            key=lambda m: (
                1 if m["MS Name"] == zero_leader_name else 0,
                0 if m["Role"] == "Senior" else (1 if m["Role"] == "Junior" else 2),
                0 if m["Region"] == "YGN" else 1,
                m["MS Name"],
            ),
        )
        flex_other = sorted(
            [m for m in flex_city_pool if m["MS Name"] not in locked_gc_set],
            key=lambda m: (
                1 if m["MS Name"] == zero_leader_name else 0,
                1 if m["MS Name"] in mdy_bad_locked else 0,
                0 if m["Role"] == "Senior" else (1 if m["Role"] == "Junior" else 2),
                0 if m["Region"] == "YGN" else 1,
                m["MS Name"],
            ),
        )
        best_city_split = None
        best_city_score = None
        for k_oc_gc in range(len(flex_gc) + 1):
            for k_oc_oth in range(len(flex_other) + 1):
                cand_oc = oc_pool + flex_gc[:k_oc_gc] + flex_other[:k_oc_oth]
                cand_mdy = mdy_pool + flex_gc[k_oc_gc:] + flex_other[k_oc_oth:]
                r_mdy = best_app_split(cand_mdy, mdy_cw, mdy_gc, mdy_bad_locked)
                r_oc = best_app_split(cand_oc, oc_cw, oc_gc, set())
                comb = tuple(a + b for a, b in zip(r_mdy[5], r_oc[5]))
                if best_city_score is None or comb < best_city_score:
                    best_city_score = comb
                    best_city_split = (r_mdy, r_oc)

        # Fallback if Other City still has zero MS (e.g., no NPW, no YGN, and no Leader on duty)
        if best_city_split[1][4] > 0 and len(oc_pool) + len(flex_city_pool) == 0 and len(mdy_pool) > 1:
            warnings_list.append(
                "YGN / NPW MS မပါဝင်သောကြောင့် Other City အတွက် MDY/BGO MS မှ ခွဲဝေပေးထားပါသည်။"
            )
            fallback_oc = [mdy_pool[-1]]
            fallback_mdy = mdy_pool[:-1]
            best_city_split = (
                best_app_split(fallback_mdy, mdy_cw, mdy_gc, mdy_bad_locked),
                best_app_split(fallback_oc, oc_cw, oc_gc, set()),
            )

        res_mdy, res_oc = best_city_split

    assignments = {}
    unassigned = []

    def pack_bucket(city_group, app_name, ms_list, targets, bucket_engs):
        for m in ms_list:
            assignments[m["MS Name"]] = {
                "ms": m,
                "city_group": city_group,
                "app": app_name,
                "target": targets.get(m["MS Name"], 0),
                "engineers": [],
                "is_dual": False,
                "is_multi_city": False,
            }

        remaining_engs = list(bucket_engs)
        placed_names = set()

        # 1. Place Bad Engs first: SPREAD evenly across eligible Priority MS, with Leader strictly LAST
        bad_in_bucket = sorted(
            [e for e in remaining_engs if e["Is Bad"]],
            key=lambda x: (AREA_ORDER.get(x["Area"], 99), x["Engineer List"]),
        )
        if bad_in_bucket:
            def current_bad_cnt(m_name):
                return sum(1 for x in assignments[m_name]["engineers"] if x.get("Is Bad"))

            # Pre-calculate balanced per-MS quotas for Non-Leader Priority MS in this bucket
            # so contiguous area chunks stay pure while distributing Bad Engs evenly!
            non_leader_prio_in_bucket = []
            seen_nl = set()
            for e in bad_in_bucket:
                for p in e["Bad Priorities"]:
                    if (
                        p in assignments
                        and assignments[p]["ms"]["Role"] != "Leader"
                        and assignments[p]["target"] > 0
                        and p not in seen_nl
                    ):
                        non_leader_prio_in_bucket.append(p)
                        seen_nl.add(p)

            nl_quota = {}
            if non_leader_prio_in_bucket:
                n_nl = len(non_leader_prio_in_bucket)
                # Soft cap 3 Bad Engs per Non-Leader MS before spilling to active Leader
                total_for_nl = min(len(bad_in_bucket), n_nl * 3)
                base_q, rem_q = divmod(total_for_nl, n_nl)
                # Put remainder on the LAST slots if Zone-3 is larger at the end, else front
                # Check front vs back area run size for cleaner zone grouping
                front_area = bad_in_bucket[0]["Area"]
                back_area = bad_in_bucket[-1]["Area"]
                front_run = sum(1 for x in bad_in_bucket if x["Area"] == front_area)
                back_run = sum(1 for x in bad_in_bucket if x["Area"] == back_area)
                if back_run > front_run:
                    quotas = [base_q] * (n_nl - rem_q) + [base_q + 1] * rem_q
                else:
                    quotas = [base_q + 1] * rem_q + [base_q] * (n_nl - rem_q)
                for p, q in zip(non_leader_prio_in_bucket, quotas):
                    nl_quota[p] = min(q, assignments[p]["target"])

            # Pass 1: Contiguous balanced fill across Non-Leader Priority MS up to their fair quota
            for e in bad_in_bucket:
                if e["Engineer List"] in placed_names:
                    continue
                nl_cands = [
                    p for p in e["Bad Priorities"]
                    if p in nl_quota
                    and current_bad_cnt(p) < nl_quota[p]
                    and len(assignments[p]["engineers"]) < assignments[p]["target"]
                ]
                if nl_cands:
                    # Fill sequentially in contiguous order (keeps Zone-1/2 together and Zone-3 pure!)
                    chosen_p = nl_cands[0]
                    assignments[chosen_p]["engineers"].append(e)
                    placed_names.add(e["Engineer List"])

            # Pass 2: Spillover (only if Non-Leaders reached soft cap 3 or unavailable) -> Active Leaders (within target)
            for e in bad_in_bucket:
                if e["Engineer List"] in placed_names:
                    continue
                leader_cands = [
                    p for p in e["Bad Priorities"]
                    if p in assignments
                    and assignments[p]["ms"]["Role"] == "Leader"
                    and len(assignments[p]["engineers"]) < assignments[p]["target"]
                ]
                if leader_cands:
                    leader_cands.sort(key=lambda p: (current_bad_cnt(p), len(assignments[p]["engineers"])))
                    chosen_p = leader_cands[0]
                    assignments[chosen_p]["engineers"].append(e)
                    placed_names.add(e["Engineer List"])

            # Pass 3: If still unplaced (e.g., no active Leader slots), use remaining Non-Leader target / hard cap evenly
            for e in bad_in_bucket:
                if e["Engineer List"] in placed_names:
                    continue
                nl_extra = [
                    p for p in e["Bad Priorities"]
                    if p in assignments
                    and assignments[p]["ms"]["Role"] != "Leader"
                    and len(assignments[p]["engineers"]) < assignments[p]["ms"]["Hard Cap"]
                ]
                if nl_extra:
                    nl_extra.sort(
                        key=lambda p: (
                            0 if len(assignments[p]["engineers"]) < assignments[p]["target"] else 1,
                            current_bad_cnt(p),
                            len(assignments[p]["engineers"]),
                        )
                    )
                    chosen_p = nl_extra[0]
                    rec = assignments[chosen_p]
                    rec["engineers"].append(e)
                    rec["target"] = max(rec["target"], len(rec["engineers"]))
                    placed_names.add(e["Engineer List"])

            # Pass 4: Absolute last resort -> Leader Priority MS up to max allowed
            for e in bad_in_bucket:
                if e["Engineer List"] in placed_names:
                    continue
                ldr_extra = [
                    p for p in e["Bad Priorities"]
                    if p in assignments
                    and assignments[p]["ms"]["Role"] == "Leader"
                    and len(assignments[p]["engineers"]) < (
                        3 if assignments[p]["target"] <= 3 else assignments[p]["ms"]["Hard Cap"]
                    )
                ]
                if ldr_extra:
                    ldr_extra.sort(key=lambda p: (current_bad_cnt(p), len(assignments[p]["engineers"])))
                    chosen_p = ldr_extra[0]
                    rec = assignments[chosen_p]
                    rec["engineers"].append(e)
                    rec["target"] = max(rec["target"], len(rec["engineers"]))
                    placed_names.add(e["Engineer List"])

            # Pass 5: If Bad Engs STILL remain (e.g. C-F Priority MS absent/full), spread onto non-Leader SENIOR MS before Juniors!
            for e in bad_in_bucket:
                if e["Engineer List"] in placed_names:
                    continue
                senior_fallback = [
                    m["MS Name"]
                    for m in ms_list
                    if m["Role"] == "Senior"
                    and len(assignments[m["MS Name"]]["engineers"]) < assignments[m["MS Name"]]["target"]
                ]
                if senior_fallback:
                    senior_fallback.sort(
                        key=lambda mn: (
                            current_bad_cnt(mn),
                            0 if any(x["Area"] == e["Area"] for x in assignments[mn]["engineers"]) else 1,
                            len(assignments[mn]["engineers"]),
                            mn,
                        )
                    )
                    assignments[senior_fallback[0]]["engineers"].append(e)
                    placed_names.add(e["Engineer List"])

        remaining_engs = [
            e for e in remaining_engs if e["Engineer List"] not in placed_names
        ]
        area_groups = defaultdict(list)
        for e in remaining_engs:
            area_groups[e["Area"]].append(e)
        for a in area_groups:
            area_groups[a].sort(key=lambda x: x["Engineer List"])

        # 2. Special NPW Rule: NPW Region MS take NPW Area engineers FIRST
        # (If an NPW MS has target == 6, prioritize Car Share NPW engineers onto that 6-count MS)
        if city_group == "Other City" and "NPW" in area_groups:
            npw_ms = sorted(
                [m for m in ms_list if m["Region"] == "NPW"],
                key=lambda m: (-assignments[m["MS Name"]]["target"], m["MS Name"]),
            )
            for m in npw_ms:
                rec = assignments[m["MS Name"]]
                prefer_cs = rec["target"] >= 6
                area_groups["NPW"].sort(
                    key=lambda x: (
                        (0 if x.get("Is Car Share") else 1) if prefer_cs else (1 if x.get("Is Car Share") else 0),
                        x["Engineer List"],
                    )
                )
                while len(rec["engineers"]) < rec["target"] and area_groups["NPW"]:
                    rec["engineers"].append(area_groups["NPW"].pop(0))

        # 2.5. Car Share Priority for 6-Engineer MS:
        # When any MS in this (City Group, App) bucket has target == 6, pack Car Share engineers
        # of the SAME App into those 6-engineer MS first (balanced evenly & contiguous by Area).
        six_ms = [
            m
            for m in ms_list
            if assignments[m["MS Name"]]["target"] >= 6
            and len(assignments[m["MS Name"]]["engineers"]) < assignments[m["MS Name"]]["target"]
        ]
        if six_ms:
            cs_remaining = []
            for a in sorted(area_groups.keys(), key=lambda ar: (AREA_ORDER.get(ar, 99), ar)):
                non_cs_list = []
                for e in area_groups[a]:
                    if e.get("Is Car Share"):
                        cs_remaining.append(e)
                    else:
                        non_cs_list.append(e)
                area_groups[a] = non_cs_list

            if cs_remaining:
                # Water-fill fair Car Share quotas across all 6-count MS in this bucket
                quota_cs = {
                    m["MS Name"]: sum(
                        1 for x in assignments[m["MS Name"]]["engineers"] if x.get("Is Car Share")
                    )
                    for m in six_ms
                }
                free_slots = {
                    m["MS Name"]: assignments[m["MS Name"]]["target"]
                    - len(assignments[m["MS Name"]]["engineers"])
                    for m in six_ms
                }
                need_cs = {m["MS Name"]: 0 for m in six_ms}
                rem_cs_count = len(cs_remaining)

                while rem_cs_count > 0:
                    elig = [m for m in six_ms if free_slots[m["MS Name"]] > 0]
                    if not elig:
                        break
                    elig.sort(
                        key=lambda m: (
                            quota_cs[m["MS Name"]],
                            -free_slots[m["MS Name"]],
                            m["MS Name"],
                        )
                    )
                    chosen_name = elig[0]["MS Name"]
                    quota_cs[chosen_name] += 1
                    need_cs[chosen_name] += 1
                    free_slots[chosen_name] -= 1
                    rem_cs_count -= 1

                # First, fill already-seeded 6-count MS with closest Area Car Share engineers
                for m in six_ms:
                    m_name = m["MS Name"]
                    rec = assignments[m_name]
                    if rec["engineers"] and need_cs[m_name] > 0:
                        seed_ord = AREA_ORDER.get(rec["engineers"][-1]["Area"], 99)
                        while need_cs[m_name] > 0 and cs_remaining:
                            best_i = min(
                                range(len(cs_remaining)),
                                key=lambda i: (
                                    abs(AREA_ORDER.get(cs_remaining[i]["Area"], 99) - seed_ord),
                                    cs_remaining[i]["Engineer List"],
                                ),
                            )
                            rec["engineers"].append(cs_remaining.pop(best_i))
                            need_cs[m_name] -= 1

                # Next, fill empty 6-count MS contiguously along Area-sorted Car Share engineers
                empty_six = [
                    m
                    for m in six_ms
                    if len(assignments[m["MS Name"]]["engineers"]) == 0
                    and need_cs[m["MS Name"]] > 0
                ]
                empty_six.sort(key=lambda m: (-need_cs[m["MS Name"]], m["MS Name"]))

                while empty_six and cs_remaining:
                    front_area = cs_remaining[0]["Area"]
                    run_len = 0
                    for e in cs_remaining:
                        if e["Area"] == front_area:
                            run_len += 1
                        else:
                            break
                    exact_six = [m for m in empty_six if need_cs[m["MS Name"]] == run_len]
                    chosen_m = exact_six[0] if exact_six else empty_six[0]
                    empty_six.remove(chosen_m)

                    m_name = chosen_m["MS Name"]
                    rec = assignments[m_name]
                    while need_cs[m_name] > 0 and cs_remaining:
                        rec["engineers"].append(cs_remaining.pop(0))
                        need_cs[m_name] -= 1

                # Return any leftover Car Share engineers back to area_groups for normal packing
                for e in cs_remaining:
                    area_groups[e["Area"]].append(e)
                for a in area_groups:
                    area_groups[a].sort(key=lambda x: x["Engineer List"])

        # 3. Fill MS already seeded (e.g. by Bad Eng / Car Share) with SAME Area first
        for m in ms_list:
            rec = assignments[m["MS Name"]]
            if rec["engineers"] and len(rec["engineers"]) < rec["target"]:
                seed_area = rec["engineers"][0]["Area"]
                while len(rec["engineers"]) < rec["target"] and area_groups[seed_area]:
                    rec["engineers"].append(area_groups[seed_area].pop(0))

        # 4. Contiguous Area-Pure Packing (keeps max 2 adjacent zones if spillover happens)
        ordered_areas = sorted(
            area_groups.keys(), key=lambda a: (AREA_ORDER.get(a, 99), a)
        )
        ordered_remaining = []
        for a in ordered_areas:
            ordered_remaining.extend(area_groups[a])

        # First finish any partially filled MS using closest matching area from ordered_remaining
        for m in ms_list:
            rec = assignments[m["MS Name"]]
            if rec["engineers"] and len(rec["engineers"]) < rec["target"]:
                last_ord = AREA_ORDER.get(rec["engineers"][-1]["Area"], 99)
                while len(rec["engineers"]) < rec["target"] and ordered_remaining:
                    best_idx = min(
                        range(len(ordered_remaining)),
                        key=lambda i: abs(
                            AREA_ORDER.get(ordered_remaining[i]["Area"], 99) - last_ord
                        ),
                    )
                    rec["engineers"].append(ordered_remaining.pop(best_idx))

        # Next fill empty MS contiguously along ordered_remaining (Zone-1 -> Zone-2 -> Zone-3 -> FiberOps)
        empty_ms = [
            m
            for m in ms_list
            if len(assignments[m["MS Name"]]["engineers"]) == 0
            and assignments[m["MS Name"]]["target"] > 0
        ]
        # Sort empty MS by target descending so larger full blocks grab pure zones cleanly
        empty_ms.sort(
            key=lambda m: (-assignments[m["MS Name"]]["target"], m["MS Name"])
        )

        # Smart contiguous assignment: pick target that fits current front area cleanly if possible
        while empty_ms and ordered_remaining:
            front_area = ordered_remaining[0]["Area"]
            run_len = 0
            for e in ordered_remaining:
                if e["Area"] == front_area:
                    run_len += 1
                else:
                    break
            # Prefer exact match to run_len, else largest target <= run_len, else first empty_ms
            exact = [m for m in empty_ms if assignments[m["MS Name"]]["target"] == run_len]
            if exact:
                chosen_m = exact[0]
            else:
                chosen_m = empty_ms[0]
            empty_ms.remove(chosen_m)

            rec = assignments[chosen_m["MS Name"]]
            while len(rec["engineers"]) < rec["target"] and ordered_remaining:
                rec["engineers"].append(ordered_remaining.pop(0))

        # Any remaining engineers in this bucket become unassigned (Dual Exception Alert)
        unassigned.extend(ordered_remaining)

    pack_bucket("Mandalay", "First Byte/Chatwoot", res_mdy[0], res_mdy[2], mdy_cw)
    pack_bucket("Mandalay", "G-Chat", res_mdy[1], res_mdy[3], mdy_gc)
    pack_bucket("Other City", "First Byte/Chatwoot", res_oc[0], res_oc[2], oc_cw)
    pack_bucket("Other City", "G-Chat", res_oc[1], res_oc[3], oc_gc)

    # Keep overflow/isolated Dual engineers in `unassigned` so the Dual MS Selection Alert ALWAYS asks the user
    # which MS (Leader or Regular MS) should handle them — and then auto-reduces that Dual MS's load!

    for rec in assignments.values():
        _refresh_ms_flags(rec)

    six_cs_notes = []
    for m_name, rec in sorted(assignments.items()):
        if len(rec["engineers"]) >= 6:
            cs_cnt = sum(1 for e in rec["engineers"] if e.get("Is Car Share"))
            if cs_cnt > 0:
                six_cs_notes.append(f"{m_name} ({cs_cnt}/{len(rec['engineers'])} Car Share)")
    if six_cs_notes:
        warnings_list.append(
            "🚗 6 ယောက်ကိုင် MS များသို့ App တူ Car Share Engineer များ ဦးစားပေး ထည့်သွင်းထားပါသည်: "
            + " | ".join(six_cs_notes)
        )

    return assignments, unassigned, zero_leader_name, warnings_list


# ==========================================
# POST-ASSIGNMENT: SIMPLE LEAVE REBALANCE
# ==========================================
def process_simple_leave(assignments, leave_eng_name, auto_rebalance=True):
    """
    Removes leave_eng_name and rebalances the affected MS:
    1. If affected MS drops to < 5 (e.g. 5->4 or 4->3) and is NOT a Leader:
       - First look for a compatible MS (same City Group, same App) with 6 engineers -> move 1 over!
       - Else look for a compatible active Leader (with > 0 engineers) -> move 1 over!
       - Else if affected MS dropped below Min 4 (i.e. 3), look for a compatible MS with 5 engineers -> move 1 over!
    Returns (updated_assignments, change_log_list)
    """
    asgn = copy.deepcopy(assignments)
    changes = []

    affected_ms = None
    removed_eng = None
    for ms_name, rec in asgn.items():
        for i, e in enumerate(rec["engineers"]):
            if e["Engineer List"] == leave_eng_name:
                affected_ms = ms_name
                removed_eng = rec["engineers"].pop(i)
                break
        if affected_ms:
            break

    if not affected_ms:
        return asgn, [{"Action": "Error", "Detail": f"{leave_eng_name} ကို လက်ရှိ Assign ထဲတွင် မတွေ့ပါ။"}]

    rec_aff = asgn[affected_ms]
    old_cnt = len(rec_aff["engineers"]) + 1
    new_cnt = len(rec_aff["engineers"])

    changes.append(
        {
            "Type": "Leave Removed",
            "Engineer": removed_eng["Engineer List"],
            "Area": removed_eng["Area"],
            "App": removed_eng["App"],
            "From MS": affected_ms,
            "To MS": "❌ Leave (Removed)",
            "Note": f"{affected_ms}: {old_cnt} → {new_cnt} ယောက်",
        }
    )

    # Rebalance only if affected MS is non-Leader and dropped below 5 (e.g. 4 or 3)
    if auto_rebalance and rec_aff["ms"]["Role"] != "Leader" and new_cnt < 5:
        target_city = rec_aff["city_group"]
        target_app = rec_aff["app"]
        aff_areas = [e["Area"] for e in rec_aff["engineers"]]
        pref_area_ord = (
            AREA_ORDER.get(aff_areas[0], 99) if aff_areas else AREA_ORDER.get(removed_eng["Area"], 99)
        )

        def pick_donor_eng(donor_ms_list):
            best = None
            for d_name in donor_ms_list:
                d_rec = asgn[d_name]
                for idx, eng in enumerate(d_rec["engineers"]):
                    # Must match affected MS's city group and app
                    if eng["City Group"] != target_city or eng["App"] != target_app:
                        continue
                    # Strictly keep Bad Eng on their Column C-F Priority MS only
                    if eng["Is Bad"] and affected_ms not in eng["Bad Priorities"]:
                        continue
                    bad_penalty = 0
                    # Avoid moving NPW eng away from NPW MS if non-NPW exists
                    npw_penalty = 1 if (d_rec["ms"]["Region"] == "NPW" and eng["Area"] == "NPW") else 0
                    area_dist = abs(AREA_ORDER.get(eng["Area"], 99) - pref_area_ord)
                    cs_keep_penalty = 1 if (len(d_rec["engineers"]) >= 6 and eng.get("Is Car Share")) else 0
                    score = (bad_penalty, npw_penalty, cs_keep_penalty, area_dist, eng["Engineer List"])
                    if best is None or score < best[0]:
                        best = (score, d_name, idx)
            return best

        # Priority 1: Compatible MS currently holding 6 engineers (pick_donor_eng checks each eng's exact City & App)
        six_ms = [
            m
            for m, r in asgn.items()
            if m != affected_ms
            and len(r["engineers"]) == 6
        ]
        donor = pick_donor_eng(six_ms)

        # Priority 2: Compatible active Leader holding >= 1 engineer (Leaders may hold Any Area / Dual App)
        if donor is None:
            leader_ms = [
                m
                for m, r in asgn.items()
                if m != affected_ms
                and r["ms"]["Role"] == "Leader"
                and len(r["engineers"]) >= 1
            ]
            donor = pick_donor_eng(leader_ms)

        # Priority 3: If affected MS fell below Minimum 4 (i.e. <= 3), pull from a 5-count MS
        if donor is None and new_cnt < 4:
            five_ms = [
                m
                for m, r in asgn.items()
                if m != affected_ms
                and r["city_group"] == target_city
                and r["ms"]["Role"] != "Leader"
                and len(r["engineers"]) == 5
            ]
            donor = pick_donor_eng(five_ms)

        if donor is not None:
            _, d_name, idx = donor
            moved_eng = asgn[d_name]["engineers"].pop(idx)
            rec_aff["engineers"].append(moved_eng)
            # Refresh dual flags
            _refresh_dual_flag(asgn[d_name])
            _refresh_dual_flag(rec_aff)
            changes.append(
                {
                    "Type": "Rebalanced (Moved)",
                    "Engineer": moved_eng["Engineer List"],
                    "Area": moved_eng["Area"],
                    "App": moved_eng["App"],
                    "From MS": d_name,
                    "To MS": affected_ms,
                    "Note": f"{d_name}: {len(asgn[d_name]['engineers'])+1} → {len(asgn[d_name]['engineers'])} | {affected_ms}: {new_cnt} → {len(rec_aff['engineers'])}",
                }
            )
        else:
            changes.append(
                {
                    "Type": "Info",
                    "Engineer": "-",
                    "Area": "-",
                    "App": "-",
                    "From MS": "-",
                    "To MS": affected_ms,
                    "Note": f"6 ယောက်ကိုင်ထားသော MS သို့မဟုတ် Leader မရှိတော့ပါ ({affected_ms} သည် {new_cnt} ယောက်ဖြင့် ဆက်ရှိနေပါမည်)",
                }
            )

    _refresh_dual_flag(rec_aff)
    return asgn, changes


# ==========================================
# POST-ASSIGNMENT: REPLACEMENT LEAVE + SWAP
# ==========================================
def process_manual_same_app_replace(assignments, leave_eng_name, replace_eng_dict):
    """
    Directly replaces leave_eng_name in-place on their current MS with replace_eng_dict (Same App).
    Returns (updated_assignments, changes_list).
    """
    asgn = copy.deepcopy(assignments)
    changes = []

    orig_ms = None
    orig_eng = None
    orig_idx = None
    for ms_name, rec in asgn.items():
        for i, e in enumerate(rec["engineers"]):
            if e["Engineer List"] == leave_eng_name:
                orig_ms = ms_name
                orig_eng = e
                orig_idx = i
                break
        if orig_ms:
            break

    if not orig_ms:
        return asgn, [{"Type": "Error", "Note": f"{leave_eng_name} ကို လက်ရှိ Assign ထဲတွင် မတွေ့ပါ။"}]

    rec_orig = asgn[orig_ms]
    rec_orig["engineers"][orig_idx] = replace_eng_dict
    _sync_ms_primary_meta(rec_orig)

    changes.append(
        {
            "Type": "🔄 Same-App Replace",
            "Engineer": f"{leave_eng_name} → {replace_eng_dict['Engineer List']}",
            "Area": f"{orig_eng['Area']} → {replace_eng_dict['Area']}",
            "App": replace_eng_dict["App"],
            "From MS": orig_ms,
            "To MS": orig_ms,
            "Note": f"Drag & Drop Table မှ App တူ ({replace_eng_dict['App']}) တိုက်ရိုက် အစားထိုးပြီးပါပြီ။",
        }
    )
    return asgn, changes


def extract_changed_ms_and_badges(changes, assignments):
    """
    Extracts ordered unique MS names touched by `changes` (that exist in `assignments`)
    plus visual tags for newly replaced/swapped/moved engineers for the Changed-Only Static Color Table.
    """
    touched_ms = []
    eng_badges = {}

    for ch in changes or []:
        for col in ("From MS", "To MS"):
            m = ch.get(col)
            if m and m in assignments and m not in touched_ms:
                touched_ms.append(m)

        ctype = str(ch.get("Type", ""))
        eng_field = str(ch.get("Engineer", "")).strip()
        if not eng_field or eng_field == "-":
            continue
        if "→" in eng_field:
            new_eng = eng_field.split("→")[-1].strip()
            if new_eng:
                eng_badges[new_eng] = "🆕 Replaced"
        elif ch.get("From MS") == "Replacement" or any(k in ctype for k in ("App-Matched", "Leader Any-Area", "Dual Exception")):
            eng_badges[eng_field] = "🆕 Replaced"
        elif "Swap" in ctype:
            eng_badges[eng_field] = "🔄 Swapped"
        elif any(k in ctype for k in ("Rebalanced", "Drag & Drop", "Manual Move", "Dual Load Relief")):
            eng_badges[eng_field] = "➡️ Moved"

    return touched_ms, eng_badges


def _record_changes_to_session(changes, new_asgn, merge_with_pending_dual=False):
    """Records changes into change_history and updates latest_changed_ms / all_changed_ms / changed_eng_badges."""
    ts = now_mmt().strftime("%I:%M:%S %p")
    for ch in changes:
        ch["Time"] = ts
        st.session_state.change_history.insert(0, ch)

    touched_ms, new_badges = extract_changed_ms_and_badges(changes, new_asgn)
    if merge_with_pending_dual and st.session_state.get("pending_dual_origin_ms"):
        merged = list(st.session_state.pending_dual_origin_ms)
        for m in touched_ms:
            if m not in merged:
                merged.append(m)
        touched_ms = merged
        st.session_state.pending_dual_origin_ms = []

    if touched_ms:
        st.session_state.latest_changed_ms = touched_ms
        all_list = list(st.session_state.get("all_changed_ms", []))
        for m in touched_ms:
            if m not in all_list:
                all_list.append(m)
        st.session_state.all_changed_ms = all_list

    if new_badges:
        cur_badges = dict(st.session_state.get("changed_eng_badges", {}))
        cur_badges.update(new_badges)
        st.session_state.changed_eng_badges = cur_badges


def _push_undo_snapshot(action_label: str):
    """Saves a deep snapshot of current assignments, change_history, and changed-table state before any edit."""
    if st.session_state.get("assignments") is None:
        return
    snap = {
        "label": str(action_label or "Edit"),
        "assignments": copy.deepcopy(st.session_state.assignments),
        "unassigned": copy.deepcopy(st.session_state.get("unassigned", [])),
        "change_history": copy.deepcopy(st.session_state.get("change_history", [])),
        "car_share_list": sorted(list(st.session_state.get("car_share_set", set()))),
        "last_applied_car_share": (
            list(st.session_state.last_applied_car_share)
            if st.session_state.get("last_applied_car_share") is not None
            else None
        ),
        "cs_swap_notice": st.session_state.get("cs_swap_notice"),
        "latest_changed_ms": copy.deepcopy(st.session_state.get("latest_changed_ms", [])),
        "all_changed_ms": copy.deepcopy(st.session_state.get("all_changed_ms", [])),
        "changed_eng_badges": copy.deepcopy(st.session_state.get("changed_eng_badges", {})),
        "pending_dual_origin_ms": copy.deepcopy(st.session_state.get("pending_dual_origin_ms", [])),
    }
    stack = list(st.session_state.get("undo_stack", []))
    stack.append(snap)
    if len(stack) > MAX_UNDO_STEPS:
        stack = stack[-MAX_UNDO_STEPS:]
    st.session_state.undo_stack = stack


def _perform_undo() -> bool:
    """Pops the latest snapshot from undo_stack and restores assignments & Change Log completely."""
    stack = list(st.session_state.get("undo_stack", []))
    if not stack:
        return False
    snap = stack.pop()
    st.session_state.undo_stack = stack
    st.session_state.assignments = snap.get("assignments")
    st.session_state.unassigned = snap.get("unassigned", [])
    st.session_state.change_history = snap.get("change_history", [])
    st.session_state.car_share_set = set(snap.get("car_share_list", []))
    lac = snap.get("last_applied_car_share")
    st.session_state.last_applied_car_share = tuple(lac) if isinstance(lac, list) else None
    st.session_state.cs_swap_notice = snap.get("cs_swap_notice")
    st.session_state.latest_changed_ms = snap.get("latest_changed_ms", [])
    st.session_state.all_changed_ms = snap.get("all_changed_ms", [])
    st.session_state.changed_eng_badges = snap.get("changed_eng_badges", {})
    st.session_state.pending_dual_origin_ms = snap.get("pending_dual_origin_ms", [])
    st.session_state.undo_notice = (
        f"↩️ Undo လုပ်ပြီးပါပြီ ({snap.get('label', 'Last Edit')}) — Change Log ထဲမှလည်း ဖယ်ရှားပြီးပါပြီ။"
    )
    st.session_state.manual_editor_ver = st.session_state.get("manual_editor_ver", 0) + 1
    _persist_current_state()
    return True


def _inject_global_ctrl_z_shortcut(can_undo: bool):
    """Attaches a safe Ctrl+Z / Cmd+Z shortcut on the main Streamlit window to trigger the Undo button."""
    can_undo_js = "true" if can_undo else "false"
    components.html(
        f"""
        <script>
        (function() {{
          try {{
            const pWin = window.parent;
            if (!pWin || !pWin.document) return;
            pWin.__dutyCanUndo = {can_undo_js};
            if (pWin.__dutyCtrlZListenerBound) return;
            pWin.__dutyCtrlZListenerBound = true;
            pWin.document.addEventListener("keydown", function(e) {{
              if (!(e.ctrlKey || e.metaKey) || e.shiftKey || e.altKey) return;
              if (!e.key || e.key.toLowerCase() !== "z") return;
              const ae = pWin.document.activeElement;
              if (ae) {{
                const tag = (ae.tagName || "").toLowerCase();
                if (tag === "input" || tag === "textarea" || tag === "select" || ae.isContentEditable) {{
                  return;
                }}
              }}
              if (!pWin.__dutyCanUndo) return;
              const btns = Array.from(pWin.document.querySelectorAll("button"));
              const undoBtn = btns.find(function(b) {{
                return !b.disabled && b.innerText && b.innerText.indexOf("↩️ Undo") !== -1;
              }});
              if (undoBtn) {{
                e.preventDefault();
                e.stopPropagation();
                undoBtn.click();
              }}
            }}, true);
          }} catch (err) {{}}
        }})();
        </script>
        """,
        height=0,
        width=0,
    )


def _refresh_dual_flag(rec):
    _refresh_ms_flags(rec)


def process_replacement_leave(assignments, leave_eng_name, replace_eng_dict, zero_leader_name=None):
    """
    Replaces leave_eng_name with replace_eng_dict.
    - If same City Group & same App: direct in-place replacement!
    - If different App (or City Group):
      1. Try moving replace_eng to a compatible MS (matching replace_eng's City Group & App) with room (< hard_cap),
         AND rebalance original MS (pulling from 6-count or Leader or 5-count MS of original App if needed).
      2. Or if a Dual MS exists holding an engineer of original App, swap cleanly!
      3. If NO compatible MS has room for replace_eng -> return needs_dual_prompt=True so UI asks user to pick a Dual MS!
    Returns (updated_assignments, changes_list, pending_dual_eng_or_None)
    """
    asgn = copy.deepcopy(assignments)
    changes = []

    orig_ms = None
    orig_eng = None
    orig_idx = None
    for ms_name, rec in asgn.items():
        for i, e in enumerate(rec["engineers"]):
            if e["Engineer List"] == leave_eng_name:
                orig_ms = ms_name
                orig_eng = e
                orig_idx = i
                break
        if orig_ms:
            break

    if not orig_ms:
        return asgn, [{"Type": "Error", "Note": f"{leave_eng_name} ကို မတွေ့ပါ။"}], None

    rec_orig = asgn[orig_ms]

    # Case 1: Direct replacement (Same City & App, OR orig_ms is a Leader who can handle Any Area & Dual App)
    is_orig_leader = rec_orig["ms"]["Role"] == "Leader"
    same_city_and_app = (
        replace_eng_dict["City Group"] == rec_orig["city_group"]
        and replace_eng_dict["App"] == rec_orig["app"]
    )
    if same_city_and_app or is_orig_leader:
        rec_orig["engineers"][orig_idx] = replace_eng_dict
        _refresh_ms_flags(rec_orig)
        note_msg = (
            "App နှင့် City တူသောကြောင့် တိုက်ရိုက် အစားထိုးပြီးပါပြီ။"
            if same_city_and_app
            else "👑 Leader သည် Any Area / Dual App ကိုင်နိုင်သောကြောင့် တိုက်ရိုက် အစားထိုးပြီးပါပြီ။"
        )
        changes.append(
            {
                "Type": "Direct Replace" if same_city_and_app else "Leader Direct Replace",
                "Engineer": f"{leave_eng_name} → {replace_eng_dict['Engineer List']}",
                "Area": f"{orig_eng['Area']} → {replace_eng_dict['Area']}",
                "App": replace_eng_dict["App"],
                "From MS": orig_ms,
                "To MS": orig_ms,
                "Note": note_msg,
            }
        )
        return asgn, changes, None

    # Case 2: Different App (or City Group) -> Remove leaving eng first, then try Swap / Rebalance
    rec_orig["engineers"].pop(orig_idx)
    _refresh_dual_flag(rec_orig)
    changes.append(
        {
            "Type": "Leave Removed",
            "Engineer": leave_eng_name,
            "Area": orig_eng["Area"],
            "App": orig_eng["App"],
            "From MS": orig_ms,
            "To MS": "❌ Leave (Replaced)",
            "Note": f"Replacement ({replace_eng_dict['Engineer List']}) သည် App/City မတူသောကြောင့် Swap ရှာနေပါသည်။",
        }
    )

    rep_city = replace_eng_dict["City Group"]
    rep_app = replace_eng_dict["App"]

    # Check if a Dual MS or Leader already holds an engineer matching orig_ms's (city_group, app) -> pure swap!
    for ms_name, rec in asgn.items():
        if ms_name != orig_ms and (rec["ms"]["Role"] == "Leader" or (rec["is_dual"] and rec["city_group"] == rep_city)):
            for idx, e in enumerate(rec["engineers"]):
                if e["City Group"] == rec_orig["city_group"] and e["App"] == rec_orig["app"]:
                    swapped = rec["engineers"].pop(idx)
                    rec["engineers"].append(replace_eng_dict)
                    rec_orig["engineers"].append(swapped)
                    _refresh_dual_flag(rec)
                    _refresh_dual_flag(rec_orig)
                    changes.append(
                        {
                            "Type": "App Swap",
                            "Engineer": replace_eng_dict["Engineer List"],
                            "Area": replace_eng_dict["Area"],
                            "App": rep_app,
                            "From MS": "Replacement",
                            "To MS": ms_name,
                            "Note": f"Dual MS ({ms_name}) နှင့် Swap လုပ်ပြီးပါပြီ။",
                        }
                    )
                    changes.append(
                        {
                            "Type": "App Swap",
                            "Engineer": swapped["Engineer List"],
                            "Area": swapped["Area"],
                            "App": swapped["App"],
                            "From MS": ms_name,
                            "To MS": orig_ms,
                            "Note": f"{ms_name} မှ {orig_ms} သို့ App တူအောင် ပြောင်းထားပါသည်။",
                        }
                    )
                    return asgn, changes, None

    # Next: find a target MS matching replace_eng's (City Group, App) with spare capacity (< Hard Cap)
    target_candidates = [
        m
        for m, r in asgn.items()
        if r["city_group"] == rep_city
        and r["app"] == rep_app
        and len(r["engineers"]) < r["ms"]["Hard Cap"]
    ]

    if target_candidates:
        # Prefer lowest count (non-Leader under 5 first, then Leader, then Senior to 6) + closest Area
        rep_area_ord = AREA_ORDER.get(replace_eng_dict["Area"], 99)

        def cand_key(m):
            r = asgn[m]
            cnt = len(r["engineers"])
            is_six = 1 if cnt >= 5 else 0
            is_leader = 1 if r["ms"]["Role"] == "Leader" else 0
            areas = [e["Area"] for e in r["engineers"]]
            dist = min((abs(AREA_ORDER.get(a, 99) - rep_area_ord) for a in areas), default=0)
            return (is_six, is_leader, cnt, dist, m)

        target_candidates.sort(key=cand_key)
        chosen_target = target_candidates[0]
        asgn[chosen_target]["engineers"].append(replace_eng_dict)
        _refresh_dual_flag(asgn[chosen_target])

        changes.append(
            {
                "Type": "App-Matched Assign",
                "Engineer": replace_eng_dict["Engineer List"],
                "Area": replace_eng_dict["Area"],
                "App": rep_app,
                "From MS": "Replacement",
                "To MS": chosen_target,
                "Note": f"App တူသော {chosen_target} ထံသို့ ထည့်သွင်းပြီးပါပြီ ({len(asgn[chosen_target]['engineers'])-1} → {len(asgn[chosen_target]['engineers'])})",
            }
        )

        # Helper to rebalance orig_ms if it is non-Leader and dropped below 5
        def _rebalance_orig():
            if rec_orig["ms"]["Role"] == "Leader" or len(rec_orig["engineers"]) >= 5:
                return
            orig_city, orig_app = rec_orig["city_group"], rec_orig["app"]
            donor_pools = [
                [m for m, r in asgn.items() if m != orig_ms and len(r["engineers"]) == 6],
                [m for m, r in asgn.items() if m != orig_ms and r["ms"]["Role"] == "Leader" and len(r["engineers"]) >= 1],
            ]
            if len(rec_orig["engineers"]) < 4:
                donor_pools.append(
                    [m for m, r in asgn.items() if m != orig_ms and r["ms"]["Role"] != "Leader" and len(r["engineers"]) == 5]
                )
            for pool in donor_pools:
                for d_name in pool:
                    for idx, e in enumerate(asgn[d_name]["engineers"]):
                        if e["City Group"] == orig_city and e["App"] == orig_app:
                            if e["Is Bad"] and orig_ms not in e["Bad Priorities"]:
                                continue
                            eng_mv = asgn[d_name]["engineers"].pop(idx)
                            rec_orig["engineers"].append(eng_mv)
                            _refresh_ms_flags(asgn[d_name])
                            _refresh_ms_flags(rec_orig)
                            changes.append(
                                {
                                    "Type": "Rebalanced (Swap)",
                                    "Engineer": eng_mv["Engineer List"],
                                    "Area": eng_mv["Area"],
                                    "App": eng_mv["App"],
                                    "From MS": d_name,
                                    "To MS": orig_ms,
                                    "Note": f"{orig_ms} Balance ညှိရန် {d_name} မှ ပြောင်းထားပါသည်။",
                                }
                            )
                            return

        _rebalance_orig()
        return asgn, changes, None

    # Case 2b: No single-App MS has room -> Try active Leaders (Any Area / Dual App OK!)
    active_leader_cands = [
        m
        for m, r in asgn.items()
        if r["ms"]["Role"] == "Leader"
        and m != zero_leader_name
        and len(r["engineers"]) < r["ms"]["Hard Cap"]
    ]
    if active_leader_cands:
        active_leader_cands.sort(
            key=lambda m: (
                0 if len(asgn[m]["engineers"]) < 3 else (1 if len(asgn[m]["engineers"]) < 5 else 2),
                len(asgn[m]["engineers"]),
                0 if asgn[m]["city_group"] == rep_city else 1,
                0 if asgn[m]["app"] == rep_app else 1,
                m,
            )
        )
        chosen_ldr = active_leader_cands[0]
        if len(asgn[chosen_ldr]["engineers"]) == 0:
            asgn[chosen_ldr]["city_group"] = rep_city
            asgn[chosen_ldr]["app"] = rep_app
        asgn[chosen_ldr]["engineers"].append(replace_eng_dict)
        _refresh_ms_flags(asgn[chosen_ldr])
        changes.append(
            {
                "Type": "👑 Leader Any-Area/Dual Assign",
                "Engineer": replace_eng_dict["Engineer List"],
                "Area": replace_eng_dict["Area"],
                "App": rep_app,
                "From MS": "Replacement",
                "To MS": chosen_ldr,
                "Note": f"Leader ({chosen_ldr}) သည် Any Area / Dual App ကိုင်နိုင်သောကြောင့် ထည့်သွင်းပြီးပါပြီ ({len(asgn[chosen_ldr]['engineers'])-1} → {len(asgn[chosen_ldr]['engineers'])})",
            }
        )
        # Rebalance orig_ms if needed
        if rec_orig["ms"]["Role"] != "Leader" and len(rec_orig["engineers"]) < 5:
            orig_city, orig_app = rec_orig["city_group"], rec_orig["app"]
            donor_pools = [
                [m for m, r in asgn.items() if m != orig_ms and len(r["engineers"]) == 6],
                [m for m, r in asgn.items() if m != orig_ms and r["ms"]["Role"] == "Leader" and len(r["engineers"]) >= 1],
            ]
            if len(rec_orig["engineers"]) < 4:
                donor_pools.append(
                    [m for m, r in asgn.items() if m != orig_ms and r["ms"]["Role"] != "Leader" and len(r["engineers"]) == 5]
                )
            for pool in donor_pools:
                moved = False
                for d_name in pool:
                    for idx, e in enumerate(asgn[d_name]["engineers"]):
                        if e["City Group"] == orig_city and e["App"] == orig_app:
                            if e["Is Bad"] and orig_ms not in e["Bad Priorities"]:
                                continue
                            eng_mv = asgn[d_name]["engineers"].pop(idx)
                            rec_orig["engineers"].append(eng_mv)
                            _refresh_ms_flags(asgn[d_name])
                            _refresh_ms_flags(rec_orig)
                            changes.append(
                                {
                                    "Type": "Rebalanced (Swap)",
                                    "Engineer": eng_mv["Engineer List"],
                                    "Area": eng_mv["Area"],
                                    "App": eng_mv["App"],
                                    "From MS": d_name,
                                    "To MS": orig_ms,
                                    "Note": f"{orig_ms} Balance ညှိရန် {d_name} မှ ပြောင်းထားပါသည်။",
                                }
                            )
                            moved = True
                            break
                    if moved:
                        break
                if moved:
                    break
        return asgn, changes, None

    # Case 3: No compatible target-App MS or active Leader has room -> Ask User for Dual MS!
    changes.append(
        {
            "Type": "⚠️ Dual MS Required",
            "Engineer": replace_eng_dict["Engineer List"],
            "Area": replace_eng_dict["Area"],
            "App": rep_app,
            "From MS": "Replacement",
            "To MS": "Pending Dual Selection",
            "Note": f"{rep_app} ကိုင်သော MS များ ပြည့်နေပြီ (သို့) မရှိပါ။ Dual ကိုင်ပေးမည့် MS ရွေးချယ်ပေးပါ။",
        }
    )
    return asgn, changes, replace_eng_dict


# ==========================================
# POST-ASSIGNMENT: MANUAL MS EDIT / SWAP (SINGLE, FULL MS, BULK)
# ==========================================
def _sync_ms_primary_meta(rec):
    """Updates an MS record's primary city_group & app based on its current engineers and refreshes flags."""
    engs = rec["engineers"]
    if engs:
        cities = [e["City Group"] for e in engs]
        apps = [e["App"] for e in engs]
        if rec["city_group"] not in cities:
            rec["city_group"] = max(set(cities), key=cities.count)
        if rec["app"] not in apps:
            rec["app"] = max(set(apps), key=apps.count)
    rec["target"] = max(len(engs), 0)
    _refresh_ms_flags(rec)


def _ensure_ms_entry(asgn, ms_name, ms_lookup, default_city="Mandalay", default_app="First Byte/Chatwoot"):
    if ms_name not in asgn and ms_name in ms_lookup:
        info = ms_lookup[ms_name]
        asgn[ms_name] = {
            "ms": {
                "MS Name": ms_name,
                "Region": info["Region"],
                "Role": info["Role"],
                "Hard Cap": get_hard_cap(info["Role"]),
            },
            "city_group": default_city,
            "app": default_app,
            "target": 0,
            "engineers": [],
            "is_dual": False,
            "is_multi_city": False,
        }


def process_manual_single_move(assignments, eng_name, target_ms_name, ms_lookup):
    """Moves a single engineer from their current MS to target_ms_name."""
    asgn = copy.deepcopy(assignments)
    changes = []

    src_ms = None
    moved_eng = None
    for ms_name, rec in asgn.items():
        for i, e in enumerate(rec["engineers"]):
            if e["Engineer List"] == eng_name:
                src_ms = ms_name
                moved_eng = rec["engineers"].pop(i)
                break
        if src_ms:
            break

    if not src_ms:
        return asgn, [{"Type": "Error", "Note": f"{eng_name} ကို လက်ရှိ Assign ထဲတွင် မတွေ့ပါ။"}]
    if src_ms == target_ms_name:
        return asgn, []

    _ensure_ms_entry(
        asgn,
        target_ms_name,
        ms_lookup,
        default_city=moved_eng["City Group"],
        default_app=moved_eng["App"],
    )
    if len(asgn[target_ms_name]["engineers"]) == 0:
        asgn[target_ms_name]["city_group"] = moved_eng["City Group"]
        asgn[target_ms_name]["app"] = moved_eng["App"]

    asgn[target_ms_name]["engineers"].append(moved_eng)
    _sync_ms_primary_meta(asgn[src_ms])
    _sync_ms_primary_meta(asgn[target_ms_name])

    note_parts = [
        f"{src_ms}: {len(asgn[src_ms]['engineers'])+1} → {len(asgn[src_ms]['engineers'])}",
        f"{target_ms_name}: {len(asgn[target_ms_name]['engineers'])-1} → {len(asgn[target_ms_name]['engineers'])}",
    ]
    if len(asgn[target_ms_name]["engineers"]) > asgn[target_ms_name]["ms"]["Hard Cap"]:
        note_parts.append("⚠️ Over Max Cap")
    if asgn[target_ms_name]["is_dual"]:
        note_parts.append("🔀 Dual App")

    changes.append(
        {
            "Type": "Manual Move",
            "Engineer": moved_eng["Engineer List"],
            "Area": moved_eng["Area"],
            "App": moved_eng["App"],
            "From MS": src_ms,
            "To MS": target_ms_name,
            "Note": " | ".join(note_parts),
        }
    )
    return asgn, changes


def process_manual_full_ms_swap(assignments, ms_a_name, ms_b_name, ms_lookup):
    """Swaps ALL assigned engineers (plus city_group & app block) between ms_a_name and ms_b_name."""
    asgn = copy.deepcopy(assignments)
    changes = []

    if ms_a_name == ms_b_name:
        return asgn, []

    _ensure_ms_entry(asgn, ms_a_name, ms_lookup)
    _ensure_ms_entry(asgn, ms_b_name, ms_lookup)

    rec_a = asgn[ms_a_name]
    rec_b = asgn[ms_b_name]

    engs_a = list(rec_a["engineers"])
    engs_b = list(rec_b["engineers"])
    city_a, app_a = rec_a["city_group"], rec_a["app"]
    city_b, app_b = rec_b["city_group"], rec_b["app"]

    rec_a["engineers"] = engs_b
    rec_b["engineers"] = engs_a

    if engs_b:
        rec_a["city_group"], rec_a["app"] = city_b, app_b
    if engs_a:
        rec_b["city_group"], rec_b["app"] = city_a, app_a

    _sync_ms_primary_meta(rec_a)
    _sync_ms_primary_meta(rec_b)

    for e in engs_a:
        changes.append(
            {
                "Type": "Manual Full MS Swap",
                "Engineer": e["Engineer List"],
                "Area": e["Area"],
                "App": e["App"],
                "From MS": ms_a_name,
                "To MS": ms_b_name,
                "Note": f"MS Group တစ်ခုလုံး လဲလှယ်ပြီး ({ms_a_name} ↔ {ms_b_name})",
            }
        )
    for e in engs_b:
        changes.append(
            {
                "Type": "Manual Full MS Swap",
                "Engineer": e["Engineer List"],
                "Area": e["Area"],
                "App": e["App"],
                "From MS": ms_b_name,
                "To MS": ms_a_name,
                "Note": f"MS Group တစ်ခုလုံး လဲလှယ်ပြီး ({ms_a_name} ↔ {ms_b_name})",
            }
        )

    return asgn, changes


def rebalance_dual_ms_load(assignments, dual_ms_name):
    """
    Reduces load on a Dual-App MS by offloading primary-app engineers to compatible non-Dual MS
    who currently have < 5 engineers (e.g., 4-count MS -> 5-count MS).
    - Target max load for a Leader holding Dual: 3
    - Target max load for a Senior/Junior holding Dual: 4
    Returns (updated_assignments, relief_changes_list)
    """
    asgn = copy.deepcopy(assignments)
    changes = []

    if dual_ms_name not in asgn:
        return asgn, changes

    rec = asgn[dual_ms_name]
    is_leader = rec["ms"]["Role"] == "Leader"
    target_load = 3 if is_leader else 4

    while len(rec["engineers"]) > target_load:
        # Identify primary-app engineers (prefer offloading primary-app ones, NOT the Dual exception ones)
        primary_app = rec["app"]
        primary_eng_indices = [
            i for i, e in enumerate(rec["engineers"]) if e["App"] == primary_app
        ]
        if not primary_eng_indices:
            break

        # Build candidate (eng_idx, receiver_ms) pairs
        best_move = None
        for idx in primary_eng_indices:
            eng = rec["engineers"][idx]
            e_city = eng["City Group"]
            e_app = eng["App"]
            e_ord = AREA_ORDER.get(eng["Area"], 99)
            is_bad = bool(eng.get("Is Bad"))
            bad_prios = eng.get("Bad Priorities", [])

            for recv_name, r_rec in asgn.items():
                if recv_name == dual_ms_name:
                    continue
                if r_rec["ms"]["Role"] == "Leader":
                    continue
                if r_rec["is_dual"]:
                    continue
                if r_rec["city_group"] != e_city or r_rec["app"] != e_app:
                    continue
                # Only offload to MS currently under 5 (e.g., 4-count -> 5-count), respecting Junior cap 5
                max_recv_cap = min(5, r_rec["ms"]["Hard Cap"])
                if len(r_rec["engineers"]) >= max_recv_cap:
                    continue

                # Bad Eng protection tiers:
                # Tier 0: Non-Bad engineer (best!)
                # Tier 1: Bad Eng moving to another Bad Priority MS
                # Tier 2: Bad Eng moving to a Senior MS (acceptable when relieving a Dual Leader!)
                # Tier 3: Bad Eng moving to a Junior MS (only allowed if relieving a Dual Leader and no Senior has <5)
                if not is_bad:
                    bad_tier = 0
                elif recv_name in bad_prios:
                    bad_tier = 1
                elif r_rec["ms"]["Role"] == "Senior":
                    bad_tier = 2
                elif is_leader:
                    bad_tier = 3
                else:
                    continue  # Don't push Bad Eng from non-Leader onto Junior

                recv_areas = [x["Area"] for x in r_rec["engineers"]]
                area_dist = min(
                    (abs(AREA_ORDER.get(a, 99) - e_ord) for a in recv_areas),
                    default=0,
                )
                role_pref = 0 if r_rec["ms"]["Role"] == "Senior" else 1
                score = (
                    bad_tier,
                    len(r_rec["engineers"]),
                    area_dist,
                    role_pref,
                    recv_name,
                    eng["Engineer List"],
                )
                if best_move is None or score < best_move[0]:
                    best_move = (score, idx, recv_name)

        if best_move is None:
            break

        _, chosen_idx, recv_name = best_move
        moved_eng = rec["engineers"].pop(chosen_idx)
        asgn[recv_name]["engineers"].append(moved_eng)
        _sync_ms_primary_meta(rec)
        _sync_ms_primary_meta(asgn[recv_name])

        changes.append(
            {
                "Type": "⚖️ Dual Load Relief",
                "Engineer": moved_eng["Engineer List"],
                "Area": moved_eng["Area"],
                "App": moved_eng["App"],
                "From MS": dual_ms_name,
                "To MS": recv_name,
                "Note": (
                    f"Dual ကိုင်ထားသော {dual_ms_name} ({rec['ms']['Role']}) ကို Load လျှော့ပေးပြီး "
                    f"{dual_ms_name}: {len(rec['engineers'])+1} → {len(rec['engineers'])} | "
                    f"{recv_name}: {len(asgn[recv_name]['engineers'])-1} → {len(asgn[recv_name]['engineers'])}"
                ),
            }
        )

    return asgn, changes


def assign_dual_engineers_with_relief(assignments, unassigned_list, selections, auto_reduce_load=True):
    """
    Assigns selected Dual engineers to chosen MS.
    If auto_reduce_load=True, automatically offloads excess primary engineers to <5 non-Dual MS
    so Dual MS (especially Leaders -> <=3, Regular MS -> <=4) don't get overloaded,
    AND makes room if a chosen MS was temporarily at capacity!
    """
    asgn = copy.deepcopy(assignments)
    changes = []
    remaining_unassigned = []
    touched_ms = []

    for eng in unassigned_list:
        target_ms = selections.get(eng["Engineer List"])
        if not target_ms or target_ms not in asgn:
            remaining_unassigned.append(eng)
            continue

        rec = asgn[target_ms]
        # If target_ms is currently at Hard Cap and auto_reduce_load is enabled, try freeing 1 slot first!
        if len(rec["engineers"]) >= rec["ms"]["Hard Cap"] and auto_reduce_load:
            # Temporarily offload 1 primary engineer if possible
            asgn, pre_relief = rebalance_dual_ms_load(asgn, target_ms)
            changes.extend(pre_relief)
            rec = asgn[target_ms]

        if len(rec["engineers"]) < rec["ms"]["Hard Cap"]:
            if len(rec["engineers"]) == 0:
                rec["city_group"] = eng["City Group"]
                rec["app"] = eng["App"]
            rec["engineers"].append(eng)
            _refresh_ms_flags(rec)
            if target_ms not in touched_ms:
                touched_ms.append(target_ms)
            changes.append(
                {
                    "Type": "Dual Exception Assigned",
                    "Engineer": eng["Engineer List"],
                    "Area": eng["Area"],
                    "App": eng["App"],
                    "From MS": "Dual Alert",
                    "To MS": target_ms,
                    "Note": f"Dual App ({rec['app']} + {eng['App']}) အဖြစ် ထည့်သွင်းပြီးပါပြီ။",
                }
            )
        else:
            remaining_unassigned.append(eng)

    if auto_reduce_load:
        for t_ms in touched_ms:
            asgn, relief_changes = rebalance_dual_ms_load(asgn, t_ms)
            changes.extend(relief_changes)

    return asgn, remaining_unassigned, changes


def apply_car_share_swap_to_existing(assignments, car_share_eng_names):
    """
    Updates `Is Car Share` flags on existing assignments WITHOUT re-running Auto Assign,
    and performs 1-to-1 App- & City-matched swaps to move Car Share engineers from <6 MS
    into 6-engineer MS while preserving all existing MS counts, Dual status, Bad Eng priorities,
    and manual edits.
    Returns (updated_assignments, changes_list, summary_info_dict).
    """
    asgn = copy.deepcopy(assignments)
    cs_set = set(car_share_eng_names or [])
    changes = []

    # Step 1: Refresh `Is Car Share` tag on all currently assigned engineers
    tagged_count = 0
    for rec in asgn.values():
        for e in rec["engineers"]:
            is_cs = e["Engineer List"] in cs_set
            e["Is Car Share"] = is_cs
            if is_cs:
                tagged_count += 1

    six_ms_names = sorted(
        [m for m, r in asgn.items() if len(r["engineers"]) >= 6]
    )
    if not six_ms_names:
        return asgn, changes, {
            "tagged_count": tagged_count,
            "six_ms_count": 0,
            "swaps_done": 0,
            "six_ms_summary": [],
        }

    def _bad_ok(eng, cur_ms, dest_ms):
        if not eng.get("Is Bad"):
            return True
        prios = eng.get("Bad Priorities", [])
        if not prios:
            return True
        # If currently on a priority MS, only allow moving to another priority MS
        if cur_ms in prios:
            return dest_ms in prios
        return True

    swaps_done = 0
    # Step 2: Fair round-robin 1-to-1 swaps into 6-count MS (fewest Car Share first)
    while True:
        # Order 6-count MS by fewest current Car Share engineers first for fair spread
        ordered_six = sorted(
            six_ms_names,
            key=lambda m: (
                sum(1 for e in asgn[m]["engineers"] if e.get("Is Car Share")),
                m,
            ),
        )

        best_global_swap = None
        chosen_six_ms = None

        for six_m in ordered_six:
            rec_six = asgn[six_m]
            six_non_cs_indices = [
                i for i, e in enumerate(rec_six["engineers"]) if not e.get("Is Car Share")
            ]
            if not six_non_cs_indices:
                continue

            best_for_this_six = None
            six_areas = {e["Area"] for e in rec_six["engineers"]}

            for idx_six in six_non_cs_indices:
                eng_six = rec_six["engineers"][idx_six]
                e_city = eng_six["City Group"]
                e_app = eng_six["App"]
                e_ord = AREA_ORDER.get(eng_six["Area"], 99)

                for donor_m, rec_donor in asgn.items():
                    if donor_m == six_m or len(rec_donor["engineers"]) >= 6:
                        continue
                    donor_areas = {e["Area"] for e in rec_donor["engineers"]}

                    for idx_d, cs_eng in enumerate(rec_donor["engineers"]):
                        if not cs_eng.get("Is Car Share"):
                            continue
                        # Exact App & City Group match preserves both MS's App/City/Dual status
                        if cs_eng["App"] != e_app or cs_eng["City Group"] != e_city:
                            continue
                        # Preserve Bad Eng Priority constraints on both sides
                        if not _bad_ok(eng_six, six_m, donor_m):
                            continue
                        if not _bad_ok(cs_eng, donor_m, six_m):
                            continue

                        # NPW region MS preference: avoid pulling NPW eng off NPW MS unless replaced by NPW
                        npw_pen = 0
                        if rec_donor["ms"]["Region"] == "NPW" and cs_eng["Area"] == "NPW" and eng_six["Area"] != "NPW":
                            npw_pen = 1
                        if rec_six["ms"]["Region"] == "NPW" and eng_six["Area"] == "NPW" and cs_eng["Area"] != "NPW":
                            npw_pen = 1

                        # Area purity scoring: exact same Area = 0 (best!), adjacent/shared area next
                        same_area = 0 if eng_six["Area"] == cs_eng["Area"] else 1
                        cs_ord = AREA_ORDER.get(cs_eng["Area"], 99)
                        area_dist = abs(e_ord - cs_ord)
                        fits_existing = (
                            (0 if cs_eng["Area"] in six_areas else 1)
                            + (0 if eng_six["Area"] in donor_areas else 1)
                        )
                        bad_pen = (1 if eng_six.get("Is Bad") else 0) + (1 if cs_eng.get("Is Bad") else 0)
                        leader_pen = 1 if rec_donor["ms"]["Role"] == "Leader" else 0

                        score = (
                            bad_pen,
                            npw_pen,
                            same_area,
                            area_dist,
                            fits_existing,
                            leader_pen,
                            donor_m,
                            cs_eng["Engineer List"],
                        )
                        if best_for_this_six is None or score < best_for_this_six[0]:
                            best_for_this_six = (score, idx_six, donor_m, idx_d)

            if best_for_this_six is not None:
                best_global_swap = best_for_this_six
                chosen_six_ms = six_m
                break  # Give this fewest-CS 6-count MS 1 swap, then re-sort for fair round-robin

        if best_global_swap is None or chosen_six_ms is None:
            break

        _, idx_six, donor_m, idx_d = best_global_swap
        eng_out = asgn[chosen_six_ms]["engineers"][idx_six]
        eng_in = asgn[donor_m]["engineers"][idx_d]

        asgn[chosen_six_ms]["engineers"][idx_six] = eng_in
        asgn[donor_m]["engineers"][idx_d] = eng_out

        _sync_ms_primary_meta(asgn[chosen_six_ms])
        _sync_ms_primary_meta(asgn[donor_m])
        swaps_done += 1

        changes.append(
            {
                "Type": "🚗 Car Share Swap",
                "Engineer": eng_in["Engineer List"],
                "Area": eng_in["Area"],
                "App": eng_in["App"],
                "From MS": donor_m,
                "To MS": chosen_six_ms,
                "Note": f"6 ယောက် MS ({chosen_six_ms}) ထဲသို့ Car Share ထည့်ပြီး {eng_out['Engineer List']} နှင့် Swap လုပ်ပြီးပါပြီ။",
            }
        )
        changes.append(
            {
                "Type": "🚗 Car Share Swap",
                "Engineer": eng_out["Engineer List"],
                "Area": eng_out["Area"],
                "App": eng_out["App"],
                "From MS": chosen_six_ms,
                "To MS": donor_m,
                "Note": f"{eng_in['Engineer List']} (Car Share) နှင့် နေရာချင်း Swap လုပ်ပြီးပါပြီ။",
            }
        )

    six_summary = [
        f"{m} ({sum(1 for e in asgn[m]['engineers'] if e.get('Is Car Share'))}/{len(asgn[m]['engineers'])} Car Share)"
        for m in six_ms_names
    ]

    return asgn, changes, {
        "tagged_count": tagged_count,
        "six_ms_count": len(six_ms_names),
        "swaps_done": swaps_done,
        "six_ms_summary": six_summary,
    }


# ==========================================
# EXCEL EXPORT (COLOR-CODED LIKE SCREENSHOT)
# ==========================================
def build_excel_export(assignments, unassigned):
    wb = Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    thin_side = Side(style="thin", color="000000")
    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    header_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    header_font = Font(bold=True, size=11, color="000000")
    bold_font = Font(bold=True, size=10, color="000000")

    tab_specs = [
        ("MDY Chatwoot", "Mandalay", "First Byte/Chatwoot", "MDY CW"),
        ("MDY Google Chat", "Mandalay", "G-Chat", "MDY G-Chat"),
        ("Other City Chatwoot", "Other City", "First Byte/Chatwoot", "Other City CW"),
        ("Other City Google Chat", "Other City", "G-Chat", "Other City G-Chat"),
    ]

    for tab_title, city_grp, app_grp, banner_label in tab_specs:
        ms_items = [
            (ms_name, rec)
            for ms_name, rec in assignments.items()
            if rec["city_group"] == city_grp and rec["app"] == app_grp
        ]
        # Skip Other City Google Chat tab only if completely empty
        if tab_title == "Other City Google Chat" and not ms_items:
            continue

        ws = wb.create_sheet(title=tab_title)

        # Header Row (matching screenshot: Eng Name | Banner/MS Name | Area | App/Note)
        headers = ["Engineer Name", banner_label, "Area", "App", "Note"]
        for c_idx, h_text in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=c_idx, value=h_text)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border_all

        # Sort MS blocks by primary Area order then MS Name
        def ms_sort_key(item):
            ms_name, rec = item
            if rec["engineers"]:
                first_ord = min(AREA_ORDER.get(e["Area"], 99) for e in rec["engineers"])
            else:
                first_ord = 999
            return (first_ord, ms_name)

        ms_items.sort(key=ms_sort_key)

        row_cursor = 2
        for color_idx, (ms_name, rec) in enumerate(ms_items):
            bg_hex, fg_hex = MS_PALETTE[color_idx % len(MS_PALETTE)]
            fill = PatternFill(
                start_color=bg_hex.lstrip("#"), end_color=bg_hex.lstrip("#"), fill_type="solid"
            )
            font = Font(color=fg_hex.lstrip("#"), size=10, bold=False)

            eng_list = sorted(
                rec["engineers"],
                key=lambda e: (AREA_ORDER.get(e["Area"], 99), e["Engineer List"]),
            )
            # Keep 6-row block layout (or exact + 1 blank colored spacer like screenshot)
            block_rows = max(6, len(eng_list)) if len(eng_list) > 0 else 1

            if len(eng_list) == 0:
                vals = ["(0 Assigned - Off Duty / Standby)", ms_name, "-", rec["app"], rec["ms"]["Role"]]
                for c_idx, val in enumerate(vals, start=1):
                    cell = ws.cell(row=row_cursor, column=c_idx, value=val)
                    cell.fill = PatternFill(start_color="EEEEEE", end_color="EEEEEE", fill_type="solid")
                    cell.font = Font(italic=True, color="555555", size=10)
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    cell.border = border_all
                row_cursor += 1
                continue

            for slot in range(block_rows):
                if slot < len(eng_list):
                    e = eng_list[slot]
                    note_parts = []
                    if e.get("Is Bad"):
                        note_parts.append("Bad Eng Priority")
                    if e.get("Is Car Share"):
                        note_parts.append("Car Share")
                    if e["App"] != rec["app"]:
                        note_parts.append("DUAL APP")
                    if e["City Group"] != rec["city_group"]:
                        note_parts.append(f"ANY AREA ({e['City Group']})")
                    vals = [
                        e["Engineer List"],
                        ms_name,
                        e["Area"],
                        e["App"],
                        ", ".join(note_parts),
                    ]
                else:
                    vals = ["", "", "", "", ""]

                for c_idx, val in enumerate(vals, start=1):
                    cell = ws.cell(row=row_cursor, column=c_idx, value=val)
                    if c_idx in (1, 2):
                        cell.fill = fill
                        cell.font = font
                    else:
                        cell.font = Font(size=10, color="000000")
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    cell.border = border_all
                row_cursor += 1

        # Auto-fit columns
        col_widths = [26, 26, 14, 22, 20]
        for idx, w in enumerate(col_widths, start=1):
            ws.column_dimensions[get_column_letter(idx)].width = w

    # Summary Tab
    ws_sum = wb.create_sheet(title="MS Summary")
    sum_headers = ["MS Name", "Region", "Role", "City Group", "App", "Assigned Count", "Max Cap", "Car Share", "Dual?", "Areas"]
    for c_idx, h in enumerate(sum_headers, start=1):
        cell = ws_sum.cell(row=1, column=c_idx, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border_all

    for r_idx, (ms_name, rec) in enumerate(
        sorted(assignments.items(), key=lambda x: (x[1]["city_group"], x[1]["app"], x[0])), start=2
    ):
        area_counts = pd.Series([e["Area"] for e in rec["engineers"]]).value_counts().to_dict() if rec["engineers"] else {}
        area_str = ", ".join(f"{k}: {v}" for k, v in area_counts.items()) if area_counts else "-"
        vals = [
            ms_name,
            rec["ms"]["Region"],
            rec["ms"]["Role"],
            _get_display_city_group(rec),
            rec["app"],
            len(rec["engineers"]),
            rec["ms"]["Hard Cap"],
            sum(1 for e in rec["engineers"] if e.get("Is Car Share")),
            "Yes (Dual)" if rec["is_dual"] else "No",
            area_str,
        ]
        for c_idx, val in enumerate(vals, start=1):
            cell = ws_sum.cell(row=r_idx, column=c_idx, value=val)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border_all

    for idx, w in enumerate([26, 10, 10, 14, 22, 15, 10, 11, 12, 30], start=1):
        ws_sum.column_dimensions[get_column_letter(idx)].width = w

    if unassigned:
        ws_un = wb.create_sheet(title="Pending Dual Alert")
        for c_idx, h in enumerate(["Engineer List", "Area", "City Group", "App"], start=1):
            cell = ws_un.cell(row=1, column=c_idx, value=h)
            cell.fill = PatternFill(start_color="FF9999", end_color="FF9999", fill_type="solid")
            cell.font = bold_font
            cell.border = border_all
        for r_idx, e in enumerate(unassigned, start=2):
            for c_idx, k in enumerate(["Engineer List", "Area", "City Group", "App"], start=1):
                cell = ws_un.cell(row=r_idx, column=c_idx, value=e[k])
                cell.border = border_all

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ==========================================
# HTML TABLE RENDERER (SCREENSHOT STYLE)
# ==========================================
def render_colored_assignment_html(ms_items, banner_label, extra_eng_tags=None, ms_color_map=None):
    if not ms_items:
        return "<p style='color:gray;'>No assignments in this category.</p>"

    def ms_sort_key(item):
        ms_name, rec = item
        first_ord = (
            min(AREA_ORDER.get(e["Area"], 99) for e in rec["engineers"])
            if rec["engineers"]
            else 999
        )
        return (first_ord, ms_name)

    ms_items = sorted(ms_items, key=ms_sort_key)

    html = [
        "<table style='border-collapse:collapse; width:100%; font-family:Arial, sans-serif; font-size:13px;'>",
        "<thead><tr style='background-color:#FFFF00; color:#000; font-weight:bold;'>"
        f"<th style='border:1px solid #333; padding:6px;'>Engineer Name</th>"
        f"<th style='border:1px solid #333; padding:6px;'>{banner_label}</th>"
        f"<th style='border:1px solid #333; padding:6px;'>Area</th>"
        f"<th style='border:1px solid #333; padding:6px;'>App</th>"
        f"<th style='border:1px solid #333; padding:6px;'>Tag</th>"
        "</tr></thead><tbody>",
    ]

    for idx, (ms_name, rec) in enumerate(ms_items):
        if ms_color_map and ms_name in ms_color_map:
            bg, fg = ms_color_map[ms_name]
        else:
            bg, fg = MS_PALETTE[idx % len(MS_PALETTE)]
        engs = sorted(
            rec["engineers"],
            key=lambda e: (AREA_ORDER.get(e["Area"], 99), e["Engineer List"]),
        )
        role_badge = f" ({rec['ms']['Role']} - {rec['ms']['Region']})"
        if not engs:
            html.append(
                "<tr style='background-color:#f2f2f2; color:#555; font-style:italic;'>"
                f"<td style='border:1px solid #999; padding:5px; text-align:center;'>0 Assigned (Standby)</td>"
                f"<td style='border:1px solid #999; padding:5px; text-align:center;'>{ms_name}{role_badge}</td>"
                "<td style='border:1px solid #999; padding:5px; text-align:center;'>-</td>"
                f"<td style='border:1px solid #999; padding:5px; text-align:center;'>{rec['app']}</td>"
                "<td style='border:1px solid #999; padding:5px; text-align:center;'>Leader 0</td>"
                "</tr>"
            )
            continue

        for e in engs:
            tags = []
            if e.get("Is Bad"):
                tags.append("⭐ Bad Eng")
            if e.get("Is Car Share"):
                tags.append("🚗 Car Share")
            if e["App"] != rec["app"]:
                tags.append("🔀 DUAL")
            if e["City Group"] != rec["city_group"]:
                tags.append(f"🌐 {e['City Group']}")
            if extra_eng_tags and e["Engineer List"] in extra_eng_tags:
                tags.append(extra_eng_tags[e["Engineer List"]])
            tag_str = " ".join(tags)
            html.append(
                "<tr>"
                f"<td style='border:1px solid #333; padding:5px; text-align:center; background-color:{bg}; color:{fg}; font-weight:500;'>{e['Engineer List']}</td>"
                f"<td style='border:1px solid #333; padding:5px; text-align:center; background-color:{bg}; color:{fg}; font-weight:600;'>{ms_name}</td>"
                f"<td style='border:1px solid #333; padding:5px; text-align:center; background-color:#fff; color:#000;'>{e['Area']}</td>"
                f"<td style='border:1px solid #333; padding:5px; text-align:center; background-color:#fff; color:#000;'>{e['App']}</td>"
                f"<td style='border:1px solid #333; padding:5px; text-align:center; background-color:#fff; color:#d9534f; font-weight:bold;'>{tag_str}</td>"
                "</tr>"
            )
        # Visual thin separator row between MS blocks
        html.append(
            f"<tr style='height:8px; background-color:{bg}; opacity:0.45;'>"
            "<td colspan='2' style='border:1px solid #333;'></td>"
            "<td colspan='3' style='border:1px solid #ccc; background-color:#fafafa;'></td>"
            "</tr>"
        )

    html.append("</tbody></table>")
    return "".join(html)


def _compute_tab_ms_color_map(asgn):
    """Maps each MS Name to its exact (bg, fg) color from its main City/App tab."""
    cmap = {}
    for city_g in ("Mandalay", "Other City"):
        for app_g in ("First Byte/Chatwoot", "G-Chat"):
            items = [
                (m, r)
                for m, r in asgn.items()
                if r["city_group"] == city_g and r["app"] == app_g
            ]
            sorted_it = _sort_ms_items_for_display(items)
            for idx, (m_name, _) in enumerate(sorted_it):
                cmap[m_name] = MS_PALETTE[idx % len(MS_PALETTE)]
    return cmap


def _sort_ms_items_for_display(ms_items):
    def ms_sort_key(item):
        ms_name, rec = item
        first_ord = (
            min(AREA_ORDER.get(e["Area"], 99) for e in rec["engineers"])
            if rec["engineers"]
            else 999
        )
        return (first_ord, ms_name)

    return sorted(ms_items, key=ms_sort_key)


DRAG_BOARD_HTML = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<style>
  * {
    box-sizing: border-box;
    user-select: none;
    -webkit-user-select: none;
  }
  input, button, select {
    user-select: text;
    -webkit-user-select: text;
  }
  html, body {
    margin: 0;
    padding: 0;
    background: transparent;
    font-family: Arial, Helvetica, sans-serif;
    font-size: 13px;
    color: #111;
    overflow: hidden;
  }
  .board-wrap {
    width: 100%;
    position: relative;
    padding: 2px 2px 6px 2px;
  }
  .hint-bar {
    display: flex;
    justify-content: space-between;
    align-items: center;
    flex-wrap: wrap;
    gap: 8px;
    padding: 6px 10px;
    margin-bottom: 6px;
    background: rgba(255, 255, 255, 0.08);
    border: 1px solid rgba(150, 150, 150, 0.35);
    border-radius: 6px;
    color: #e6e9f0;
    font-size: 12px;
  }
  .hint-bar.light-theme {
    background: #f5f7fa;
    color: #333;
    border-color: #d0d7de;
  }
  .hint-right {
    display: flex;
    align-items: center;
    gap: 8px;
  }
  .height-select {
    background: rgba(0, 0, 0, 0.25);
    color: inherit;
    border: 1px solid rgba(180, 180, 180, 0.4);
    border-radius: 4px;
    padding: 2px 6px;
    font-size: 11px;
    cursor: pointer;
  }
  .hint-bar.light-theme .height-select {
    background: #ffffff;
    color: #222;
    border-color: #bbb;
  }
  .undo-inline-btn {
    background: #334155;
    color: #f8fafc;
    border: 1px solid #64748b;
    border-radius: 4px;
    padding: 2px 8px;
    font-size: 11.5px;
    font-weight: 700;
    cursor: pointer;
    white-space: nowrap;
    transition: all 0.12s ease;
  }
  .undo-inline-btn:hover:not(:disabled) {
    background: #f59e0b;
    color: #111827;
    border-color: #d97706;
  }
  .undo-inline-btn:disabled {
    opacity: 0.42;
    cursor: not-allowed;
  }
  .hint-bar.light-theme .undo-inline-btn {
    background: #e2e8f0;
    color: #1e293b;
    border-color: #94a3b8;
  }
  .pick-banner {
    display: none;
    justify-content: space-between;
    align-items: center;
    gap: 10px;
    padding: 8px 12px;
    margin-bottom: 6px;
    background: #ff4b4b;
    color: #ffffff;
    border-radius: 6px;
    font-size: 12px;
    font-weight: 700;
    box-shadow: 0 2px 8px rgba(0, 0, 0, 0.25);
  }
  .pick-banner.show {
    display: flex;
  }
  .pick-cancel-btn {
    background: rgba(255, 255, 255, 0.2);
    color: #ffffff;
    border: 1px solid rgba(255, 255, 255, 0.65);
    border-radius: 4px;
    padding: 3px 10px;
    font-size: 12px;
    font-weight: 700;
    cursor: pointer;
    white-space: nowrap;
  }
  .pick-cancel-btn:hover {
    background: rgba(255, 255, 255, 0.35);
  }
  .scroll-shell {
    position: relative;
    width: 100%;
  }
  .board-scroll {
    width: 100%;
    max-height: 500px;
    overflow-y: auto;
    overflow-x: auto;
    border: 1px solid #333;
    border-radius: 4px;
    background: #ffffff;
    position: relative;
  }
  .board-scroll.full-height {
    max-height: none;
    overflow-y: visible;
  }
  .board-scroll::-webkit-scrollbar {
    width: 12px;
    height: 12px;
  }
  .board-scroll::-webkit-scrollbar-track {
    background: #232733;
  }
  .board-scroll::-webkit-scrollbar-thumb {
    background: #7682a3;
    border-radius: 6px;
  }
  .board-scroll::-webkit-scrollbar-thumb:hover {
    background: #9aa6c9;
  }
  .scroll-indicator {
    display: none;
    position: fixed;
    left: 4px;
    right: 18px;
    z-index: 9000;
    pointer-events: none;
    text-align: center;
    font-size: 11px;
    font-weight: 700;
    color: #ffffff;
    padding: 5px 8px;
    letter-spacing: 0.3px;
    border-radius: 4px;
    transition: background 0.1s ease;
  }
  .scroll-indicator.top {
    background: linear-gradient(to bottom, rgba(35, 45, 75, 0.72), rgba(35, 45, 75, 0.15));
  }
  .scroll-indicator.bottom {
    background: linear-gradient(to top, rgba(35, 45, 75, 0.72), rgba(35, 45, 75, 0.15));
  }
  .scroll-indicator.visible {
    display: block;
  }
  .scroll-indicator.top.scrolling {
    background: linear-gradient(to bottom, rgba(255, 59, 48, 0.96), rgba(255, 59, 48, 0.3));
  }
  .scroll-indicator.bottom.scrolling {
    background: linear-gradient(to top, rgba(255, 59, 48, 0.96), rgba(255, 59, 48, 0.3));
  }
  .grid-header {
    display: grid;
    grid-template-columns: 30px 2.0fr 2.0fr 0.95fr 1.45fr 1.15fr 92px;
    background-color: #FFFF00;
    color: #000000;
    font-weight: 700;
    border-bottom: 2px solid #222;
    position: sticky;
    top: 0;
    z-index: 30;
  }
  .grid-header > div {
    padding: 7px 6px;
    text-align: center;
    border-right: 1px solid #333;
  }
  .grid-header > div:last-child {
    border-right: none;
  }
  .ms-block {
    position: relative;
  }
  .ms-block.drop-hover {
    outline: 3px dashed #ff3b30 !important;
    outline-offset: -3px;
    box-shadow: inset 0 0 0 3px rgba(255, 59, 48, 0.25);
    z-index: 15;
  }
  body.has-picked-eng .ms-block.pick-target {
    cursor: pointer;
  }
  body.has-picked-eng .ms-block.pick-target:hover {
    outline: 3px solid #ff3b30 !important;
    outline-offset: -3px;
    box-shadow: inset 0 0 0 3px rgba(255, 59, 48, 0.22);
    z-index: 15;
  }
  .drop-banner {
    display: none;
    position: absolute;
    top: 0;
    left: 0;
    right: 0;
    z-index: 25;
    pointer-events: none;
    background: rgba(255, 59, 48, 0.95);
    color: #ffffff;
    font-weight: 700;
    font-size: 12px;
    text-align: center;
    padding: 4px 8px;
    letter-spacing: 0.2px;
    box-shadow: 0 2px 6px rgba(0, 0, 0, 0.28);
  }
  .ms-block.drop-hover .drop-banner,
  body.has-picked-eng .ms-block.pick-target:hover .drop-banner {
    display: block;
  }
  .eng-row {
    display: grid;
    grid-template-columns: 30px 2.0fr 2.0fr 0.95fr 1.45fr 1.15fr 92px;
    border-bottom: 1px solid #333;
    cursor: grab;
    touch-action: none;
    transition: opacity 0.1s ease, filter 0.1s ease;
  }
  .eng-row:hover {
    filter: brightness(0.96);
  }
  body.is-pointer-dragging,
  body.is-pointer-dragging * {
    cursor: grabbing !important;
  }
  .eng-row.is-dragging {
    opacity: 0.32;
    outline: 2px dashed #333;
  }
  .eng-row.is-picked {
    outline: 3px solid #ff3b30;
    outline-offset: -2px;
    box-shadow: inset 0 0 0 2px #ffffff;
    filter: brightness(1.06);
  }
  .eng-row > div {
    padding: 5px 6px;
    text-align: center;
    border-right: 1px solid #333;
    display: flex;
    align-items: center;
    justify-content: center;
    word-break: break-word;
  }
  .eng-row > div:last-child {
    border-right: none;
  }
  .grip-cell {
    font-size: 15px;
    font-weight: 700;
    opacity: 0.72;
  }
  .eng-row:hover .grip-cell {
    opacity: 1;
  }
  .ms-name-cell {
    font-weight: 700;
    gap: 5px;
    flex-wrap: wrap;
  }
  .cap-pill {
    font-size: 10px;
    font-weight: 700;
    padding: 1px 5px;
    border-radius: 10px;
    background: rgba(0, 0, 0, 0.15);
    color: inherit;
    white-space: nowrap;
  }
  .cap-pill.over-cap {
    background: #d92d20;
    color: #ffffff;
  }
  .white-cell {
    background-color: #ffffff;
    color: #000000;
  }
  .tag-cell {
    background-color: #ffffff;
    color: #d9534f;
    font-weight: 700;
    font-size: 12px;
  }
  .action-cell {
    background-color: #ffffff;
    gap: 5px;
    padding: 3px 4px !important;
    cursor: default;
  }
  .row-act-btn {
    border: 1px solid #bbb;
    border-radius: 5px;
    padding: 2px 7px;
    font-size: 12px;
    line-height: 1.3;
    cursor: pointer;
    background: #f8f9fb;
    color: #111;
    transition: all 0.12s ease;
  }
  .row-act-btn.replace-btn {
    border-color: #3b82f6;
    background: #eff6ff;
    color: #1d4ed8;
  }
  .row-act-btn.replace-btn:hover {
    background: #2563eb;
    color: #ffffff;
  }
  .row-act-btn.leave-btn {
    border-color: #ef4444;
    background: #fef2f2;
    color: #b91c1c;
  }
  .row-act-btn.leave-btn:hover {
    background: #dc2626;
    color: #ffffff;
  }
  .empty-row {
    display: grid;
    grid-template-columns: 30px 2.0fr 2.0fr 0.95fr 1.45fr 1.15fr 92px;
    background-color: #f0f2f6;
    color: #555;
    font-style: italic;
    border-bottom: 1px solid #333;
    cursor: pointer;
  }
  .empty-row > div {
    padding: 7px 6px;
    text-align: center;
    border-right: 1px solid #999;
    display: flex;
    align-items: center;
    justify-content: center;
  }
  .empty-row > div:last-child {
    border-right: none;
  }
  .ms-sep {
    display: grid;
    grid-template-columns: 30px 2.0fr 2.0fr 0.95fr 1.45fr 1.15fr 92px;
    height: 9px;
    border-bottom: 1px solid #333;
  }
  .ms-sep .sep-colored {
    grid-column: 1 / span 3;
    opacity: 0.55;
    border-right: 1px solid #333;
  }
  .ms-sep .sep-light {
    grid-column: 4 / span 4;
    background-color: #f7f7f7;
  }
  .drag-ghost {
    display: none;
    position: fixed;
    top: 0;
    left: 0;
    z-index: 10000;
    pointer-events: none;
    padding: 7px 12px;
    border-radius: 6px;
    border: 2px solid #111;
    box-shadow: 0 8px 22px rgba(0, 0, 0, 0.38);
    font-size: 12px;
    font-weight: 700;
    max-width: 380px;
    line-height: 1.35;
  }
  .drag-ghost .ghost-sub {
    font-size: 11px;
    font-weight: 600;
    margin-top: 2px;
    opacity: 0.92;
  }
  .saving-overlay {
    display: none;
    position: fixed;
    inset: 0;
    background: rgba(0, 0, 0, 0.32);
    z-index: 25000;
    align-items: center;
    justify-content: center;
    color: #fff;
    font-weight: 700;
    font-size: 15px;
  }
  .saving-overlay.show {
    display: flex;
  }

  /* Inline Action Modal (Leave Remove & Same-App Replace) */
  .modal-backdrop {
    display: none;
    position: fixed;
    inset: 0;
    background: rgba(15, 20, 32, 0.72);
    z-index: 20000;
    align-items: center;
    justify-content: center;
    padding: 12px;
  }
  .modal-backdrop.open {
    display: flex;
  }
  .modal-card {
    background: #1b202c;
    color: #f1f5f9;
    border: 1px solid #3b4459;
    border-radius: 10px;
    width: 100%;
    max-width: 470px;
    max-height: 92%;
    display: flex;
    flex-direction: column;
    box-shadow: 0 14px 36px rgba(0, 0, 0, 0.52);
    overflow: hidden;
  }
  .modal-card.light-theme {
    background: #ffffff;
    color: #111827;
    border-color: #cbd5e1;
  }
  .modal-head {
    padding: 11px 14px;
    border-bottom: 1px solid rgba(148, 163, 184, 0.25);
    display: flex;
    justify-content: space-between;
    align-items: center;
    font-weight: 700;
    font-size: 14px;
  }
  .modal-close-x {
    background: transparent;
    border: none;
    color: inherit;
    font-size: 16px;
    cursor: pointer;
    padding: 2px 6px;
    opacity: 0.75;
  }
  .modal-close-x:hover {
    opacity: 1;
  }
  .modal-body {
    padding: 12px 14px;
    overflow-y: auto;
    font-size: 13px;
  }
  .modal-info-box {
    padding: 8px 10px;
    border-radius: 6px;
    background: rgba(59, 130, 246, 0.14);
    border: 1px solid rgba(59, 130, 246, 0.35);
    margin-bottom: 10px;
    font-size: 12px;
    line-height: 1.45;
  }
  .modal-search {
    width: 100%;
    padding: 7px 10px;
    border-radius: 6px;
    border: 1px solid #64748b;
    background: #0f1420;
    color: #f8fafc;
    font-size: 13px;
    margin-bottom: 8px;
    outline: none;
  }
  .modal-card.light-theme .modal-search {
    background: #ffffff;
    color: #111827;
    border-color: #94a3b8;
  }
  .modal-search:focus {
    border-color: #3b82f6;
  }
  .cand-list {
    max-height: 215px;
    overflow-y: auto;
    border: 1px solid rgba(148, 163, 184, 0.3);
    border-radius: 6px;
  }
  .cand-item {
    display: flex;
    justify-content: space-between;
    align-items: center;
    padding: 7px 10px;
    border-bottom: 1px solid rgba(148, 163, 184, 0.18);
    cursor: pointer;
    font-size: 12.5px;
    transition: background 0.1s ease;
  }
  .cand-item:last-child {
    border-bottom: none;
  }
  .cand-item:hover {
    background: rgba(59, 130, 246, 0.18);
  }
  .cand-item.selected {
    background: #2563eb;
    color: #ffffff;
    font-weight: 700;
  }
  .cand-badge {
    font-size: 11px;
    padding: 2px 6px;
    border-radius: 10px;
    background: rgba(148, 163, 184, 0.22);
    white-space: nowrap;
  }
  .cand-item.selected .cand-badge {
    background: rgba(255, 255, 255, 0.25);
    color: #ffffff;
  }
  .modal-check-row {
    display: flex;
    align-items: flex-start;
    gap: 8px;
    font-size: 12.5px;
    line-height: 1.4;
    cursor: pointer;
    padding: 6px 4px;
  }
  .modal-foot {
    padding: 10px 14px;
    border-top: 1px solid rgba(148, 163, 184, 0.25);
    display: flex;
    justify-content: flex-end;
    gap: 8px;
  }
  .m-btn {
    padding: 6px 14px;
    border-radius: 6px;
    border: 1px solid transparent;
    font-size: 12.5px;
    font-weight: 700;
    cursor: pointer;
  }
  .m-btn.cancel {
    background: transparent;
    color: inherit;
    border-color: rgba(148, 163, 184, 0.45);
  }
  .m-btn.primary {
    background: #2563eb;
    color: #ffffff;
  }
  .m-btn.primary:disabled {
    opacity: 0.45;
    cursor: not-allowed;
  }
  .m-btn.danger {
    background: #dc2626;
    color: #ffffff;
  }
</style>
</head>
<body>
<div class="board-wrap" id="boardWrap">
  <div class="hint-bar" id="hintBar">
    <span>🖱️ <b>Drag &amp; Drop / Click ရွှေ့</b> | <b>🔄</b> Same-App Replace | <b>❌</b> Leave Remove</span>
    <div class="hint-right">
      <button type="button" id="undoInlineBtn" class="undo-inline-btn" disabled title="Ctrl+Z">↩️ Undo (0)</button>
      <label style="font-size:11px;">Height:
        <select id="heightSelect" class="height-select">
          <option value="500" selected>Compact (500px)</option>
          <option value="680">Tall (680px)</option>
          <option value="full">Full (No Inner Scroll)</option>
        </select>
      </label>
      <span id="statusText">Ready</span>
    </div>
  </div>
  <div class="pick-banner" id="pickBanner">
    <span id="pickBannerText"></span>
    <button type="button" class="pick-cancel-btn" id="pickCancelBtn">✖ Cancel</button>
  </div>
  <div class="scroll-shell">
    <div class="board-scroll" id="boardScroll">
      <div id="board"></div>
    </div>
  </div>
</div>

<!-- Inline Modal for Leave Remove & Same-App Replace -->
<div class="modal-backdrop" id="actionModalBackdrop">
  <div class="modal-card" id="actionModalCard">
    <div class="modal-head">
      <span id="modalTitle">Action</span>
      <button type="button" class="modal-close-x" id="modalCloseX">✖</button>
    </div>
    <div class="modal-body" id="modalBody"></div>
    <div class="modal-foot" id="modalFoot"></div>
  </div>
</div>

<div class="scroll-indicator top" id="scrollIndTop">▲ အပေါ် Scroll တက်ရန် ဒီနားထိဆွဲတင်ပါ (Auto-Scroll Up)</div>
<div class="scroll-indicator bottom" id="scrollIndBottom">▼ အောက် Scroll ဆင်းရန် ဒီနားထိဆွဲချပါ (Auto-Scroll Down)</div>
<div class="drag-ghost" id="dragGhost"></div>
<div class="saving-overlay" id="savingOverlay">⏳ Update လုပ်နေပါသည်...</div>

<script>
(function() {
  function sendMsg(type, data) {
    window.parent.postMessage(
      Object.assign({ isStreamlitMessage: true, type: type }, data || {}),
      "*"
    );
  }

  let lastSentHeight = 0;
  function updateHeight() {
    const wrap = document.getElementById("boardWrap");
    const h = wrap ? Math.ceil(wrap.getBoundingClientRect().height) : 120;
    const targetH = Math.max(h + 10, 120);
    if (Math.abs(targetH - lastSentHeight) >= 2) {
      lastSentHeight = targetH;
      sendMsg("streamlit:setFrameHeight", { height: targetH });
    }
  }

  let pendingDrag = null;
  let activeDrag = null;
  let pickedEng = null;
  let pointerX = 0;
  let pointerY = 0;
  let currentHoverBlock = null;
  let currentHoverMs = null;
  let rafId = null;
  let lastRenderSig = "";
  let currentBoardKey = "default";
  let groupsByMs = {};
  let unassignedMaster = [];
  let undoCountAvailable = 0;
  let parentListenersAttached = false;
  let usedPointerCapture = false;
  let modalOpen = false;
  let isLightTheme = false;

  const boardWrap = document.getElementById("boardWrap");
  const scrollBox = document.getElementById("boardScroll");
  const indTop = document.getElementById("scrollIndTop");
  const indBottom = document.getElementById("scrollIndBottom");
  const heightSelect = document.getElementById("heightSelect");
  const undoInlineBtn = document.getElementById("undoInlineBtn");

  function triggerBoardUndo() {
    if (undoCountAvailable <= 0) return;
    statusEl.textContent = "Undoing...";
    emitComponentAction({ action: "undo_last" });
  }

  undoInlineBtn.addEventListener("click", function(e) {
    e.stopPropagation();
    triggerBoardUndo();
  });
  const pickBanner = document.getElementById("pickBanner");
  const pickBannerText = document.getElementById("pickBannerText");
  const pickCancelBtn = document.getElementById("pickCancelBtn");
  const ghostEl = document.getElementById("dragGhost");
  const statusEl = document.getElementById("statusText");
  const overlayEl = document.getElementById("savingOverlay");

  const modalBackdrop = document.getElementById("actionModalBackdrop");
  const modalCard = document.getElementById("actionModalCard");
  const modalTitle = document.getElementById("modalTitle");
  const modalBody = document.getElementById("modalBody");
  const modalFoot = document.getElementById("modalFoot");
  const modalCloseX = document.getElementById("modalCloseX");

  function canAccessParent() {
    try {
      return !!(window.parent && window.parent !== window && window.parent.document && window.frameElement);
    } catch (err) {
      return false;
    }
  }

  function escapeHtml(str) {
    return String(str == null ? "" : str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function saveScrollPos() {
    try {
      sessionStorage.setItem("dnd_scroll_" + currentBoardKey, String(scrollBox.scrollTop));
    } catch (err) {}
  }

  function emitComponentAction(payload) {
    saveScrollPos();
    closeActionModal();
    clearPickedEng();
    overlayEl.classList.add("show");
    const evtId = String(Date.now()) + "_" + Math.random().toString(36).slice(2, 9);
    sendMsg("streamlit:setComponentValue", {
      value: Object.assign({ event_id: evtId }, payload),
      dataType: "json"
    });
  }

  function closeActionModal() {
    modalOpen = false;
    modalBackdrop.classList.remove("open");
    modalBody.innerHTML = "";
    modalFoot.innerHTML = "";
  }

  modalCloseX.addEventListener("click", closeActionModal);
  modalBackdrop.addEventListener("click", function(e) {
    if (e.target === modalBackdrop) closeActionModal();
  });

  function openLeaveModal(eng, msName) {
    clearPickedEng();
    modalOpen = true;
    modalCard.classList.toggle("light-theme", isLightTheme);
    modalTitle.textContent = "❌ Leave Engineer ဖယ်ရှားရန်";

    modalBody.innerHTML =
      "<div class='modal-info-box'>" +
        "<b>Engineer:</b> " + escapeHtml(eng.name) + "<br/>" +
        "<b>Current MS:</b> " + escapeHtml(msName) + " &nbsp;|&nbsp; <b>Area:</b> " + escapeHtml(eng.area) + " &nbsp;|&nbsp; <b>App:</b> " + escapeHtml(eng.app) +
      "</div>" +
      "<label class='modal-check-row'>" +
        "<input type='checkbox' id='leaveAutoRebalanceChk' checked style='margin-top:2px; cursor:pointer;' />" +
        "<span><b>⚖️ Auto-Rebalance လုပ်မည်</b><br/><span style='opacity:0.8; font-size:11.5px;'>(5→4 သို့မဟုတ် 4→3 ဖြစ်သွားပါက 6 ယောက် MS / Leader ဆီမှ 1 ယောက် Auto ပြန်ညှိပေးပါမည်)</span></span>" +
      "</label>";

    modalFoot.innerHTML =
      "<button type='button' class='m-btn cancel' id='btnLeaveCancel'>Cancel</button>" +
      "<button type='button' class='m-btn danger' id='btnLeaveConfirm'>❌ Confirm Leave Remove</button>";

    document.getElementById("btnLeaveCancel").addEventListener("click", closeActionModal);
    document.getElementById("btnLeaveConfirm").addEventListener("click", function() {
      const autoReb = !!document.getElementById("leaveAutoRebalanceChk").checked;
      statusEl.textContent = "Removing: " + eng.name;
      emitComponentAction({
        action: "leave_eng",
        engineer: eng.name,
        from_ms: msName,
        auto_rebalance: autoReb
      });
    });

    modalBackdrop.classList.add("open");
  }

  function openSameAppReplaceModal(eng, msName) {
    clearPickedEng();
    modalOpen = true;
    modalCard.classList.toggle("light-theme", isLightTheme);
    modalTitle.textContent = "🔄 Engineer Replace (Same App)";

    const sameAppCands = (unassignedMaster || [])
      .filter(function(c) { return c.app === eng.app; })
      .sort(function(a, b) {
        const aSameCity = a.city_group === eng.city_group ? 0 : 1;
        const bSameCity = b.city_group === eng.city_group ? 0 : 1;
        if (aSameCity !== bSameCity) return aSameCity - bSameCity;
        const aSameArea = a.area === eng.area ? 0 : 1;
        const bSameArea = b.area === eng.area ? 0 : 1;
        if (aSameArea !== bSameArea) return aSameArea - bSameArea;
        return a.name.localeCompare(b.name);
      });

    let selectedCandName = null;

    modalBody.innerHTML =
      "<div class='modal-info-box'>" +
        "<b>ခွင့်ယူမည့်သူ:</b> " + escapeHtml(eng.name) + " (" + escapeHtml(msName) + ")<br/>" +
        "<b>Area:</b> " + escapeHtml(eng.area) + " &nbsp;|&nbsp; <b>App:</b> " + escapeHtml(eng.app) + " (App တူသာ ပြထားပါသည်)" +
      "</div>" +
      "<input type='text' id='repSearchInput' class='modal-search' placeholder='🔍 အစားဝင်မည့် Engineer နာမည် သို့မဟုတ် Area ရိုက်ရှာပါ...' />" +
      "<div class='cand-list' id='repCandList'></div>";

    modalFoot.innerHTML =
      "<button type='button' class='m-btn cancel' id='btnRepCancel'>Cancel</button>" +
      "<button type='button' class='m-btn primary' id='btnRepConfirm' disabled>✅ Confirm Replace</button>";

    const searchInput = document.getElementById("repSearchInput");
    const listEl = document.getElementById("repCandList");
    const confirmBtn = document.getElementById("btnRepConfirm");

    function renderCandList(query) {
      const q = (query || "").trim().toLowerCase();
      const filtered = sameAppCands.filter(function(c) {
        if (!q) return true;
        return c.name.toLowerCase().includes(q) || c.area.toLowerCase().includes(q) || c.city_group.toLowerCase().includes(q);
      });
      listEl.innerHTML = "";
      if (filtered.length === 0) {
        listEl.innerHTML = "<div style='padding:14px; text-align:center; opacity:0.75; font-size:12px;'>App တူ (" + escapeHtml(eng.app) + ") လွတ်နေသော Engineer မတွေ့ပါ။</div>";
        return;
      }
      filtered.forEach(function(c) {
        const item = document.createElement("div");
        item.className = "cand-item" + (selectedCandName === c.name ? " selected" : "");
        const cityNote = c.city_group === eng.city_group ? c.area : (c.area + " • " + c.city_group);
        item.innerHTML =
          "<span>" + escapeHtml(c.name) + "</span>" +
          "<span class='cand-badge'>" + escapeHtml(cityNote) + "</span>";
        item.addEventListener("click", function() {
          selectedCandName = c.name;
          confirmBtn.disabled = false;
          renderCandList(searchInput.value);
        });
        item.addEventListener("dblclick", function() {
          selectedCandName = c.name;
          statusEl.textContent = "Replacing: " + eng.name + " → " + c.name;
          emitComponentAction({
            action: "replace_same_app",
            leave_eng: eng.name,
            from_ms: msName,
            replace_eng: c.name
          });
        });
        listEl.appendChild(item);
      });
    }

    searchInput.addEventListener("input", function() {
      renderCandList(searchInput.value);
    });
    document.getElementById("btnRepCancel").addEventListener("click", closeActionModal);
    confirmBtn.addEventListener("click", function() {
      if (!selectedCandName) return;
      statusEl.textContent = "Replacing: " + eng.name + " → " + selectedCandName;
      emitComponentAction({
        action: "replace_same_app",
        leave_eng: eng.name,
        from_ms: msName,
        replace_eng: selectedCandName
      });
    });

    renderCandList("");
    modalBackdrop.classList.add("open");
    setTimeout(function() {
      try { searchInput.focus(); } catch (err) {}
    }, 40);
  }

  function applyHeightMode(mode) {
    if (mode === "full") {
      scrollBox.classList.add("full-height");
      scrollBox.style.maxHeight = "none";
    } else {
      scrollBox.classList.remove("full-height");
      scrollBox.style.maxHeight = String(mode) + "px";
    }
    try {
      sessionStorage.setItem("dnd_height_mode_v3", String(mode));
    } catch (err) {}
    setTimeout(updateHeight, 30);
  }

  try {
    const savedMode = sessionStorage.getItem("dnd_height_mode_v3");
    if (savedMode && (savedMode === "500" || savedMode === "680" || savedMode === "full")) {
      heightSelect.value = savedMode;
      applyHeightMode(savedMode);
    }
  } catch (err) {}

  heightSelect.addEventListener("change", function() {
    applyHeightMode(heightSelect.value);
  });

  function findParentScroller() {
    if (!canAccessParent()) return null;
    try {
      const pWin = window.parent;
      let el = window.frameElement ? window.frameElement.parentElement : null;
      while (el && el !== pWin.document.body && el !== pWin.document.documentElement) {
        const style = pWin.getComputedStyle(el);
        const oy = style ? style.overflowY : "";
        if ((oy === "auto" || oy === "scroll" || oy === "overlay") && el.scrollHeight > el.clientHeight + 5) {
          return el;
        }
        el = el.parentElement;
      }
      const doc = pWin.document;
      if (doc.scrollingElement && doc.scrollingElement.scrollHeight > doc.scrollingElement.clientHeight + 5) {
        return doc.scrollingElement;
      }
      if (doc.documentElement && doc.documentElement.scrollHeight > doc.documentElement.clientHeight + 5) {
        return doc.documentElement;
      }
    } catch (err) {}
    return null;
  }

  function getVisibleScrollBounds() {
    const rect = scrollBox.getBoundingClientRect();
    let visTop = rect.top;
    let visBot = rect.bottom;
    let fRect = null;
    let pWinH = window.innerHeight;

    if (canAccessParent()) {
      try {
        fRect = window.frameElement.getBoundingClientRect();
        pWinH = window.parent.innerHeight || window.innerHeight;
        const visibleParentTop = 64;
        const visibleParentBot = pWinH - 6;
        visTop = Math.max(rect.top, visibleParentTop - fRect.top);
        visBot = Math.min(rect.bottom, visibleParentBot - fRect.top);
      } catch (err) {
        fRect = null;
      }
    }
    return { rect: rect, visTop: visTop, visBot: visBot, fRect: fRect, pWinH: pWinH };
  }

  function formatDropBannerText(engInfo, msName) {
    const grp = groupsByMs[msName];
    if (!grp || !engInfo) return "";
    const nextCnt = grp.engineers.length + 1;
    let extraWarn = "";
    if (nextCnt > grp.hard_cap) extraWarn += " ⚠️ Over Cap!";
    if (grp.engineers.length > 0 && engInfo.app !== grp.app) extraWarn += " 🔀 Dual";
    if (grp.engineers.length > 0 && engInfo.city_group !== grp.city_group && grp.role !== "Leader") {
      extraWarn += " 🌐 Multi-City";
    }
    return (
      "⬇️ Move [" + engInfo.engineer + "] → " + msName +
      " (" + grp.engineers.length + " → " + nextCnt + "/" + grp.hard_cap + ")" + extraWarn
    );
  }

  function commitMove(engName, fromMs, toMs) {
    if (!engName || !toMs || fromMs === toMs) return;
    statusEl.textContent = "Moved " + engName + " → " + toMs;
    emitComponentAction({
      action: "move_eng",
      engineer: engName,
      from_ms: fromMs,
      to_ms: toMs
    });
  }

  function clearPickedEng() {
    pickedEng = null;
    document.body.classList.remove("has-picked-eng");
    pickBanner.classList.remove("show");
    document.querySelectorAll(".eng-row.is-picked").forEach(el => el.classList.remove("is-picked"));
    document.querySelectorAll(".ms-block.pick-target").forEach(el => el.classList.remove("pick-target"));
    statusEl.textContent = "Ready";
    setTimeout(updateHeight, 20);
  }

  function setPickedEng(engInfo, rowEl) {
    clearPickedEng();
    pickedEng = engInfo;
    document.body.classList.add("has-picked-eng");
    if (rowEl) rowEl.classList.add("is-picked");
    pickBannerText.textContent =
      "📌 Selected: " + engInfo.engineer + " (" + engInfo.from_ms + ") — အပေါ်/အောက် Scroll ဆွဲပြီး ထည့်ချင်တဲ့ MS Block ပေါ် Click တစ်ချက်နှိပ်ပါ";
    pickBanner.classList.add("show");
    statusEl.textContent = "Selected: " + engInfo.engineer;

    document.querySelectorAll(".ms-block").forEach(b => {
      const mName = b.dataset.msName;
      if (mName && mName !== engInfo.from_ms) {
        b.classList.add("pick-target");
        const db = b.querySelector(".drop-banner");
        if (db) db.textContent = formatDropBannerText(engInfo, mName);
      }
    });
    setTimeout(updateHeight, 20);
  }

  pickCancelBtn.addEventListener("click", function(e) {
    e.stopPropagation();
    clearPickedEng();
  });

  function clearHoverBlock() {
    if (currentHoverBlock) {
      currentHoverBlock.classList.remove("drop-hover");
      currentHoverBlock = null;
    }
    currentHoverMs = null;
  }

  function updateGhostPosition() {
    if (!activeDrag) return;
    const bounds = getVisibleScrollBounds();
    const minY = Math.max(6, bounds.visTop);
    const maxY = Math.max(minY + 10, Math.min(window.innerHeight - 54, bounds.visBot - 44));
    const gx = Math.max(6, Math.min(window.innerWidth - 260, pointerX + 14));
    const gy = Math.max(minY, Math.min(maxY, pointerY - 20));
    ghostEl.style.transform = "translate3d(" + gx + "px, " + gy + "px, 0)";
  }

  function updateGhostLabel(targetInfoText) {
    if (!activeDrag) return;
    const line1 = "⠿ " + escapeHtml(activeDrag.engineer) + " (" + escapeHtml(activeDrag.area) + ")";
    const line2 = targetInfoText
      ? "<div class='ghost-sub'>" + escapeHtml(targetInfoText) + "</div>"
      : "<div class='ghost-sub'>From: " + escapeHtml(activeDrag.from_ms) + "</div>";
    ghostEl.innerHTML = line1 + line2;
  }

  function updateHoverTarget() {
    if (!activeDrag) return;
    const bounds = getVisibleScrollBounds();
    const rect = bounds.rect;
    const probeX = Math.max(rect.left + 20, Math.min(rect.right - 20, pointerX));
    const minProbeY = Math.max(rect.top + 36, bounds.visTop + 4);
    const maxProbeY = Math.max(minProbeY + 4, Math.min(rect.bottom - 8, bounds.visBot - 4));
    const probeY = Math.max(minProbeY, Math.min(maxProbeY, pointerY));

    const el = document.elementFromPoint(probeX, probeY);
    const block = el ? el.closest(".ms-block") : null;

    if (!block || block.dataset.msName === activeDrag.from_ms) {
      clearHoverBlock();
      updateGhostLabel("");
      return;
    }

    const msName = block.dataset.msName;
    const grp = groupsByMs[msName];
    if (!grp) {
      clearHoverBlock();
      updateGhostLabel("");
      return;
    }

    if (currentHoverBlock !== block) {
      clearHoverBlock();
      currentHoverBlock = block;
      currentHoverMs = msName;
      block.classList.add("drop-hover");
    }

    const bannerTxt = formatDropBannerText(activeDrag, msName);
    const dropBanner = block.querySelector(".drop-banner");
    if (dropBanner) {
      dropBanner.textContent = bannerTxt;
    }
    updateGhostLabel(bannerTxt);
  }

  function applyWheelDelta(deltaY) {
    if (!deltaY) return;
    const canInner =
      !scrollBox.classList.contains("full-height") &&
      scrollBox.scrollHeight > scrollBox.clientHeight + 2;

    let remaining = deltaY;
    if (canInner) {
      const before = scrollBox.scrollTop;
      const maxTop = scrollBox.scrollHeight - scrollBox.clientHeight;
      scrollBox.scrollTop = Math.max(0, Math.min(maxTop, before + deltaY));
      const consumed = scrollBox.scrollTop - before;
      remaining = deltaY - consumed;
    }

    if (Math.abs(remaining) > 0.5) {
      const pScroller = findParentScroller();
      if (pScroller) {
        pScroller.scrollTop += remaining;
      }
    }

    updateGhostPosition();
    updateHoverTarget();
  }

  function handleWheelEvent(e) {
    if (!activeDrag || modalOpen) return;
    e.preventDefault();
    e.stopPropagation();
    let dy = e.deltaY || 0;
    if (e.deltaMode === 1) {
      dy *= 36;
    } else if (e.deltaMode === 2) {
      dy *= 300;
    }
    applyWheelDelta(dy);
  }

  function tickAutoScroll() {
    if (!activeDrag) {
      rafId = null;
      return;
    }

    const bounds = getVisibleScrollBounds();
    const visTop = bounds.visTop;
    const visBot = bounds.visBot;
    const canInner =
      !scrollBox.classList.contains("full-height") &&
      scrollBox.scrollHeight > scrollBox.clientHeight + 2;
    const maxTop = Math.max(0, scrollBox.scrollHeight - scrollBox.clientHeight);
    const pScroller = findParentScroller();

    const zoneSize = Math.min(120, Math.max(76, Math.round((visBot - visTop) * 0.23)));
    const topZone = visTop + zoneSize;
    const botZone = visBot - zoneSize;

    const canScrollUpNow =
      (canInner && scrollBox.scrollTop > 0) ||
      (pScroller && pScroller.scrollTop > 0 && (!bounds.fRect || bounds.fRect.top < 72));
    const canScrollDownNow =
      (canInner && scrollBox.scrollTop < maxTop) ||
      (pScroller && (!bounds.fRect || bounds.fRect.bottom > bounds.pWinH - 12));

    let scrolledUp = false;
    let scrolledDown = false;

    if (pointerY <= topZone) {
      const dist = Math.max(0, topZone - pointerY);
      const speed = Math.min(26, Math.max(6, Math.round(6 + (dist / zoneSize) * 20)));
      if (canInner && scrollBox.scrollTop > 0) {
        scrollBox.scrollTop = Math.max(0, scrollBox.scrollTop - speed);
        scrolledUp = true;
      } else if (pScroller && pScroller.scrollTop > 0 && (!bounds.fRect || bounds.fRect.top < 72)) {
        pScroller.scrollTop = Math.max(0, pScroller.scrollTop - speed);
        scrolledUp = true;
      }
    } else if (pointerY >= botZone) {
      const dist = Math.max(0, pointerY - botZone);
      const speed = Math.min(26, Math.max(6, Math.round(6 + (dist / zoneSize) * 20)));
      if (canInner && scrollBox.scrollTop < maxTop) {
        scrollBox.scrollTop = Math.min(maxTop, scrollBox.scrollTop + speed);
        scrolledDown = true;
      } else if (pScroller && (!bounds.fRect || bounds.fRect.bottom > bounds.pWinH - 12)) {
        const prevP = pScroller.scrollTop;
        pScroller.scrollTop = prevP + speed;
        if (pScroller.scrollTop !== prevP) {
          scrolledDown = true;
        }
      }
    }

    if (canScrollUpNow) {
      indTop.style.top = Math.max(4, Math.round(visTop + 34)) + "px";
      indTop.classList.add("visible");
      indTop.classList.toggle("scrolling", scrolledUp);
      indTop.textContent = scrolledUp
        ? "▲ Auto-Scrolling Up..."
        : "▲ အပေါ် Scroll တက်ရန် ဒီနားထိဆွဲတင်ပါ";
    } else {
      indTop.classList.remove("visible", "scrolling");
    }

    if (canScrollDownNow) {
      indBottom.style.top = Math.max(40, Math.round(visBot - 28)) + "px";
      indBottom.classList.add("visible");
      indBottom.classList.toggle("scrolling", scrolledDown);
      indBottom.textContent = scrolledDown
        ? "▼ Auto-Scrolling Down..."
        : "▼ အောက် Scroll ဆင်းရန် ဒီနားထိဆွဲချပါ";
    } else {
      indBottom.classList.remove("visible", "scrolling");
    }

    if (scrolledUp || scrolledDown) {
      updateGhostPosition();
      updateHoverTarget();
    }

    rafId = requestAnimationFrame(tickAutoScroll);
  }

  function onParentPointerMove(e) {
    if (modalOpen || (!pendingDrag && !activeDrag)) return;
    try {
      const fRect = window.frameElement.getBoundingClientRect();
      handlePointerMoveCoords(e.clientX - fRect.left, e.clientY - fRect.top, e);
    } catch (err) {}
  }

  function onParentPointerUp() {
    if (activeDrag) {
      finishDrag(true);
    } else {
      pendingDrag = null;
    }
  }

  function onParentWheel(e) {
    if (!activeDrag || modalOpen) return;
    handleWheelEvent(e);
  }

  function attachParentListeners() {
    if (parentListenersAttached || !canAccessParent()) return;
    try {
      window.parent.addEventListener("pointermove", onParentPointerMove, { capture: true, passive: false });
      window.parent.addEventListener("pointerup", onParentPointerUp, { capture: true });
      window.parent.addEventListener("pointercancel", onParentPointerUp, { capture: true });
      window.parent.addEventListener("wheel", onParentWheel, { capture: true, passive: false });
      parentListenersAttached = true;
    } catch (err) {
      parentListenersAttached = false;
    }
  }

  function detachParentListeners() {
    if (!parentListenersAttached) return;
    try {
      window.parent.removeEventListener("pointermove", onParentPointerMove, { capture: true });
      window.parent.removeEventListener("pointerup", onParentPointerUp, { capture: true });
      window.parent.removeEventListener("pointercancel", onParentPointerUp, { capture: true });
      window.parent.removeEventListener("wheel", onParentWheel, { capture: true });
    } catch (err) {}
    parentListenersAttached = false;
  }

  function handlePointerMoveCoords(cx, cy, rawEvent) {
    if (modalOpen || (!pendingDrag && !activeDrag)) return;
    pointerX = cx;
    pointerY = cy;

    if (pendingDrag && !activeDrag) {
      const movedDist = Math.hypot(pointerX - pendingDrag.startX, pointerY - pendingDrag.startY);
      if (movedDist < 6) return;

      clearPickedEng();
      activeDrag = pendingDrag;
      pendingDrag = null;

      activeDrag.rowEl.classList.add("is-dragging");
      document.body.classList.add("is-pointer-dragging");

      attachParentListeners();
      if (!parentListenersAttached) {
        try {
          boardWrap.setPointerCapture(activeDrag.pointerId);
          usedPointerCapture = true;
        } catch (err) {
          usedPointerCapture = false;
        }
      }

      ghostEl.style.backgroundColor = activeDrag.bg;
      ghostEl.style.color = activeDrag.fg;
      ghostEl.style.display = "block";
      updateGhostLabel("");
      statusEl.textContent = "Dragging: " + activeDrag.engineer + " (" + activeDrag.from_ms + ")";

      if (rafId === null) {
        rafId = requestAnimationFrame(tickAutoScroll);
      }
    }

    if (activeDrag) {
      if (rawEvent && rawEvent.cancelable) {
        rawEvent.preventDefault();
      }
      updateGhostPosition();
      updateHoverTarget();
    }
  }

  function finishDrag(shouldCommit) {
    if (rafId !== null) {
      cancelAnimationFrame(rafId);
      rafId = null;
    }
    detachParentListeners();
    if (usedPointerCapture && activeDrag) {
      try {
        boardWrap.releasePointerCapture(activeDrag.pointerId);
      } catch (err) {}
    }
    usedPointerCapture = false;

    indTop.classList.remove("visible", "scrolling");
    indBottom.classList.remove("visible", "scrolling");
    document.body.classList.remove("is-pointer-dragging");
    ghostEl.style.display = "none";

    const dragInfo = activeDrag;
    const targetMs = currentHoverMs;

    if (dragInfo && dragInfo.rowEl) {
      dragInfo.rowEl.classList.remove("is-dragging");
    }

    clearHoverBlock();
    pendingDrag = null;
    activeDrag = null;

    if (shouldCommit && dragInfo && targetMs && targetMs !== dragInfo.from_ms) {
      commitMove(dragInfo.engineer, dragInfo.from_ms, targetMs);
    } else {
      statusEl.textContent = "Ready";
    }
  }

  function handleSimpleClickOnRow(engInfo, rowEl) {
    if (!pickedEng) {
      setPickedEng(engInfo, rowEl);
      return;
    }
    if (pickedEng.from_ms === engInfo.from_ms) {
      if (pickedEng.engineer === engInfo.engineer) {
        clearPickedEng();
      } else {
        setPickedEng(engInfo, rowEl);
      }
      return;
    }
    commitMove(pickedEng.engineer, pickedEng.from_ms, engInfo.from_ms);
  }

  window.addEventListener("pointermove", function(e) {
    handlePointerMoveCoords(e.clientX, e.clientY, e);
  }, { capture: true, passive: false });

  window.addEventListener("pointerup", function() {
    if (modalOpen) {
      pendingDrag = null;
      return;
    }
    if (activeDrag) {
      finishDrag(true);
    } else if (pendingDrag) {
      const clicked = pendingDrag;
      pendingDrag = null;
      handleSimpleClickOnRow(clicked, clicked.rowEl);
    }
  }, { capture: true });

  window.addEventListener("pointercancel", function() {
    if (activeDrag) {
      finishDrag(false);
    } else {
      pendingDrag = null;
    }
  }, { capture: true });

  window.addEventListener("keydown", function(e) {
    if ((e.ctrlKey || e.metaKey) && !e.shiftKey && !e.altKey && e.key && e.key.toLowerCase() === "z") {
      const ae = document.activeElement;
      const tag = ae ? (ae.tagName || "").toLowerCase() : "";
      if (tag !== "input" && tag !== "textarea" && tag !== "select" && !modalOpen && undoCountAvailable > 0) {
        e.preventDefault();
        e.stopPropagation();
        triggerBoardUndo();
        return;
      }
    }
    if (e.key === "Escape") {
      if (modalOpen) { closeActionModal(); return; }
      if (activeDrag) finishDrag(false);
      if (pickedEng) clearPickedEng();
      return;
    }
    if (!activeDrag || modalOpen) return;
    if (e.key === "ArrowDown" || e.key === "PageDown") {
      e.preventDefault();
      applyWheelDelta(e.key === "PageDown" ? 220 : 60);
    } else if (e.key === "ArrowUp" || e.key === "PageUp") {
      e.preventDefault();
      applyWheelDelta(e.key === "PageUp" ? -220 : -60);
    }
  });

  document.addEventListener("wheel", handleWheelEvent, { capture: true, passive: false });
  scrollBox.addEventListener("wheel", handleWheelEvent, { capture: true, passive: false });

  window.addEventListener("beforeunload", detachParentListeners);

  function renderBoard(args, theme) {
    const groups = args.groups || [];
    const bannerLabel = args.banner_label || "MS Name";
    const showGroupInfo = !!args.show_group_info;
    unassignedMaster = args.unassigned_master || [];
    undoCountAvailable = Number(args.undo_count || 0);
    const lastUndoLabel = args.last_undo_label || "";
    undoInlineBtn.disabled = undoCountAvailable <= 0;
    undoInlineBtn.textContent = "↩️ Undo (" + undoCountAvailable + ")";
    undoInlineBtn.title = undoCountAvailable > 0
      ? ("Undo: " + lastUndoLabel + " (Ctrl+Z)")
      : "Undo လုပ်စရာ မရှိသေးပါ (Ctrl+Z)";
    currentBoardKey = args.board_key || bannerLabel;

    isLightTheme = !!(theme && theme.base === "light");
    const hintBar = document.getElementById("hintBar");
    hintBar.classList.toggle("light-theme", isLightTheme);

    overlayEl.classList.remove("show");

    const sig = JSON.stringify({ groups, bannerLabel, showGroupInfo, unassignedMaster });
    if (sig === lastRenderSig) {
      updateHeight();
      return;
    }
    lastRenderSig = sig;
    groupsByMs = {};
    clearPickedEng();
    closeActionModal();

    const prevScrollTop = scrollBox.scrollTop;
    const board = document.getElementById("board");
    board.innerHTML = "";

    const header = document.createElement("div");
    header.className = "grid-header";
    header.innerHTML =
      "<div>⠿</div>" +
      "<div>Engineer Name</div>" +
      "<div>" + escapeHtml(bannerLabel) + "</div>" +
      "<div>Area</div>" +
      "<div>App</div>" +
      "<div>Tag</div>" +
      "<div>Action</div>";
    board.appendChild(header);

    groups.forEach((grp) => {
      groupsByMs[grp.ms_name] = grp;

      const block = document.createElement("div");
      block.className = "ms-block";
      block.dataset.msName = grp.ms_name;

      const dropBanner = document.createElement("div");
      dropBanner.className = "drop-banner";
      block.appendChild(dropBanner);

      const bg = grp.bg;
      const fg = grp.fg;
      const roleIcon = grp.role === "Leader" ? "👑 " : "";
      const capClass = grp.engineers.length > grp.hard_cap ? "cap-pill over-cap" : "cap-pill";
      const capText = grp.engineers.length + "/" + grp.hard_cap;
      const groupBadge = showGroupInfo
        ? " <span class='cap-pill'>" + escapeHtml(grp.city_group) + " • " + escapeHtml(grp.app === "First Byte/Chatwoot" ? "CW" : grp.app) + "</span>"
        : "";

      if (grp.engineers.length === 0) {
        const emptyRow = document.createElement("div");
        emptyRow.className = "empty-row";
        emptyRow.innerHTML =
          "<div>➕</div>" +
          "<div>0 Assigned (ဒီပေါ် ဆွဲချ / Click နှိပ်နိုင်သည်)</div>" +
          "<div style='font-weight:700;'>" + escapeHtml(roleIcon + grp.ms_name) + " (" + escapeHtml(grp.role) + " - " + escapeHtml(grp.region) + ") " + groupBadge + "</div>" +
          "<div>-</div>" +
          "<div>" + escapeHtml(grp.app) + "</div>" +
          "<div>Standby / 0</div>" +
          "<div>-</div>";

        emptyRow.addEventListener("click", function() {
          if (pickedEng && pickedEng.from_ms !== grp.ms_name) {
            commitMove(pickedEng.engineer, pickedEng.from_ms, grp.ms_name);
          }
        });
        block.appendChild(emptyRow);
      } else {
        grp.engineers.forEach((eng, idx) => {
          const row = document.createElement("div");
          row.className = "eng-row";

          const capBadge = idx === 0
            ? "<span class='" + capClass + "'>" + escapeHtml(capText) + "</span>" + groupBadge
            : "";

          row.innerHTML =
            "<div class='grip-cell' style='background:" + bg + "; color:" + fg + ";' title='ဖိဆွဲချ သို့မဟုတ် Click နှိပ်ပြီး ရွှေ့နိုင်သည်'>⠿</div>" +
            "<div style='background:" + bg + "; color:" + fg + "; font-weight:500;'>" + escapeHtml(eng.name) + "</div>" +
            "<div class='ms-name-cell' style='background:" + bg + "; color:" + fg + ";'>" +
              "<span>" + escapeHtml(roleIcon + grp.ms_name) + "</span>" + capBadge +
            "</div>" +
            "<div class='white-cell'>" + escapeHtml(eng.area) + "</div>" +
            "<div class='white-cell'>" + escapeHtml(eng.app) + "</div>" +
            "<div class='tag-cell'>" + escapeHtml(eng.tag || "") + "</div>" +
            "<div class='action-cell'>" +
              "<button type='button' class='row-act-btn replace-btn' title='Engineer Replace (Same App)'>🔄</button>" +
              "<button type='button' class='row-act-btn leave-btn' title='Leave Engineer ဖယ်ရှားရန်'>❌</button>" +
            "</div>";

          const repBtn = row.querySelector(".replace-btn");
          const lvBtn = row.querySelector(".leave-btn");
          const actCell = row.querySelector(".action-cell");

          [actCell, repBtn, lvBtn].forEach(function(el) {
            el.addEventListener("pointerdown", function(e) {
              e.stopPropagation();
            });
          });

          repBtn.addEventListener("click", function(e) {
            e.stopPropagation();
            openSameAppReplaceModal(eng, grp.ms_name);
          });

          lvBtn.addEventListener("click", function(e) {
            e.stopPropagation();
            openLeaveModal(eng, grp.ms_name);
          });

          row.addEventListener("pointerdown", function(e) {
            if (e.button !== 0 || modalOpen) return;
            if (e.target && e.target.closest(".action-cell")) return;
            e.preventDefault();
            pointerX = e.clientX;
            pointerY = e.clientY;
            pendingDrag = {
              engineer: eng.name,
              from_ms: grp.ms_name,
              area: eng.area,
              app: eng.app,
              city_group: eng.city_group,
              bg: bg,
              fg: fg,
              startX: e.clientX,
              startY: e.clientY,
              rowEl: row,
              pointerId: e.pointerId
            };
          });

          block.appendChild(row);
        });
      }

      const sep = document.createElement("div");
      sep.className = "ms-sep";
      sep.innerHTML =
        "<div class='sep-colored' style='background:" + bg + ";'></div>" +
        "<div class='sep-light'></div>";
      block.appendChild(sep);

      board.appendChild(block);
    });

    // Restore scroll position cleanly after drop/re-render
    let targetScroll = prevScrollTop;
    try {
      const savedScroll = sessionStorage.getItem("dnd_scroll_" + currentBoardKey);
      if (savedScroll !== null) {
        targetScroll = Number(savedScroll) || 0;
        sessionStorage.removeItem("dnd_scroll_" + currentBoardKey);
      }
    } catch (err) {}
    if (targetScroll > 0) {
      scrollBox.scrollTop = targetScroll;
    }

    setTimeout(updateHeight, 30);
    setTimeout(updateHeight, 150);
  }

  window.addEventListener("message", function(event) {
    if (event.data && event.data.type === "streamlit:render") {
      renderBoard(event.data.args || {}, event.data.theme || null);
    }
  });

  window.addEventListener("resize", updateHeight);
  if (typeof ResizeObserver !== "undefined") {
    try {
      const ro = new ResizeObserver(function() { updateHeight(); });
      const wEl = document.getElementById("boardWrap");
      if (wEl) ro.observe(wEl);
    } catch (err) {}
  }
  if (typeof IntersectionObserver !== "undefined") {
    try {
      const io = new IntersectionObserver(function(entries) {
        if (entries.some(function(e) { return e.isIntersecting; })) {
          updateHeight();
        }
      });
      const iEl = document.getElementById("boardWrap");
      if (iEl) io.observe(iEl);
    } catch (err) {}
  }
  sendMsg("streamlit:componentReady", { apiVersion: 1 });
})();
</script>
</body>
</html>
"""

DRAG_BOARD_HASH = hashlib.md5(DRAG_BOARD_HTML.encode("utf-8")).hexdigest()[:10]


@st.cache_resource
def _get_drag_board_component(comp_hash: str):
    """Caches custom component keyed explicitly by HTML content hash so updates load immediately."""
    comp_dir = os.path.join(tempfile.gettempdir(), f"st_duty_drag_board_{comp_hash}")
    os.makedirs(comp_dir, exist_ok=True)
    index_path = os.path.join(comp_dir, "index.html")
    with open(index_path, "w", encoding="utf-8") as f:
        f.write(DRAG_BOARD_HTML)
    return components.declare_component(f"duty_drag_board_{comp_hash}", path=comp_dir)


def _build_drag_groups_payload(sorted_items):
    """Builds JSON-serializable MS block payload for the native HTML5 Drag & Drop board."""
    groups = []
    for idx, (ms_name, rec) in enumerate(sorted_items):
        bg, fg = MS_PALETTE[idx % len(MS_PALETTE)]
        engs_sorted = sorted(
            rec["engineers"],
            key=lambda e: (AREA_ORDER.get(e["Area"], 99), e["Engineer List"]),
        )
        eng_rows = []
        for e in engs_sorted:
            tags = []
            if e.get("Is Bad"):
                tags.append("⭐ Bad Eng")
            if e.get("Is Car Share"):
                tags.append("🚗 Car Share")
            if e["App"] != rec["app"]:
                tags.append("🔀 DUAL")
            if e["City Group"] != rec["city_group"]:
                tags.append(f"🌐 {e['City Group']}")
            eng_rows.append(
                {
                    "name": e["Engineer List"],
                    "area": e["Area"],
                    "app": e["App"],
                    "city_group": e["City Group"],
                    "tag": " ".join(tags),
                }
            )
        groups.append(
            {
                "ms_name": ms_name,
                "role": rec["ms"]["Role"],
                "region": rec["ms"]["Region"],
                "city_group": rec["city_group"],
                "app": rec["app"],
                "hard_cap": rec["ms"]["Hard Cap"],
                "is_dual": bool(rec["is_dual"]),
                "bg": bg,
                "fg": fg,
                "engineers": eng_rows,
            }
        )
    return groups


def render_tab_with_drag_and_table(
    asgn,
    items,
    banner_label,
    tab_key,
    ms_lookup,
    eng_df=None,
    bad_map=None,
    show_group_info=False,
):
    """Renders Static Color Table (default) or Interactive Mouse Drag & Drop Table (with Leave & Same-App Replace)."""
    if not items:
        st.info("ဒီ Category ထဲတွင် Assign ချထားသော MS မရှိသေးပါ။")
        return

    if show_group_info:
        sorted_items = sorted(
            items,
            key=lambda it: (
                0 if it[1]["city_group"] == "Mandalay" else 1,
                0 if it[1]["app"] == "First Byte/Chatwoot" else 1,
                min(AREA_ORDER.get(e["Area"], 99) for e in it[1]["engineers"])
                if it[1]["engineers"]
                else 999,
                it[0],
            ),
        )
    else:
        sorted_items = _sort_ms_items_for_display(items)

    view_mode = st.radio(
        "View Mode",
        ["🎨 Static Color Table (Copy Text)", "🖱️ Drag & Drop Table (Edit / Leave / Same-App Replace)"],
        index=0,
        horizontal=True,
        key=f"view_mode_{tab_key}",
        label_visibility="collapsed",
    )

    if view_mode.startswith("🎨"):
        st.markdown(render_colored_assignment_html(sorted_items, banner_label), unsafe_allow_html=True)
        return

    # Build unassigned master engineers list for inline Same-App Replace modal
    unassigned_master_payload = []
    if eng_df is not None:
        assigned_names_now = {
            e["Engineer List"] for r in asgn.values() for e in r["engineers"]
        }
        for _, row_e in eng_df.iterrows():
            en = row_e["Engineer List"]
            if en not in assigned_names_now:
                unassigned_master_payload.append(
                    {
                        "name": en,
                        "area": row_e["Area"],
                        "city_group": get_city_group(row_e["Area"]),
                        "app": row_e["App"],
                    }
                )

    drag_board = _get_drag_board_component(DRAG_BOARD_HASH)
    groups_payload = _build_drag_groups_payload(sorted_items)
    cur_undo_stack = st.session_state.get("undo_stack", [])
    drag_event = drag_board(
        groups=groups_payload,
        banner_label=banner_label,
        show_group_info=show_group_info,
        unassigned_master=unassigned_master_payload,
        undo_count=len(cur_undo_stack),
        last_undo_label=(cur_undo_stack[-1]["label"] if cur_undo_stack else ""),
        board_key=tab_key,
        key=f"native_dnd_{tab_key}",
        default=None,
    )

    if (
        isinstance(drag_event, dict)
        and drag_event.get("event_id")
        and drag_event.get("event_id") != st.session_state.last_drag_event_id
    ):
        st.session_state.last_drag_event_id = drag_event["event_id"]
        act = drag_event.get("action")

        if act == "undo_last":
            if _perform_undo():
                st.rerun()

        elif act == "move_eng":
            eng_name = drag_event.get("engineer")
            to_ms = drag_event.get("to_ms")
            if eng_name and to_ms:
                new_asgn, changes = process_manual_single_move(
                    asgn, eng_name, to_ms, ms_lookup
                )
                if changes:
                    _push_undo_snapshot(f"Drag & Drop: {eng_name} → {to_ms}")
                    for ch in changes:
                        ch["Type"] = "🖱️ Drag & Drop"
                    st.session_state.assignments = new_asgn
                    st.session_state.undo_notice = None
                    _record_changes_to_session(changes, new_asgn)
                    st.session_state.manual_editor_ver += 1
                    _persist_current_state()
                    st.rerun()

        elif act == "leave_eng":
            eng_name = drag_event.get("engineer")
            auto_reb = bool(drag_event.get("auto_rebalance", True))
            if eng_name:
                new_asgn, changes = process_simple_leave(
                    asgn, eng_name, auto_rebalance=auto_reb
                )
                if changes:
                    _push_undo_snapshot(f"Leave Remove: {eng_name}")
                    st.session_state.assignments = new_asgn
                    st.session_state.undo_notice = None
                    _record_changes_to_session(changes, new_asgn)
                    st.session_state.manual_editor_ver += 1
                    _persist_current_state()
                    st.rerun()

        elif act == "replace_same_app":
            leave_eng = drag_event.get("leave_eng")
            replace_eng = drag_event.get("replace_eng")
            if leave_eng and replace_eng and eng_df is not None:
                eng_lookup_full = eng_df.set_index("Engineer List").to_dict("index")
                if replace_eng in eng_lookup_full:
                    info = eng_lookup_full[replace_eng]
                    bmap = bad_map or {}
                    rep_dict = {
                        "Engineer List": replace_eng,
                        "Area": info["Area"],
                        "City Group": get_city_group(info["Area"]),
                        "App": info["App"],
                        "Is Bad": replace_eng in bmap,
                        "Is Car Share": replace_eng in st.session_state.car_share_set,
                        "Bad Priorities": order_bad_priorities_leader_last(
                            bmap.get(replace_eng, []),
                            ms_lookup,
                        ),
                    }
                    new_asgn, changes = process_manual_same_app_replace(
                        asgn, leave_eng, rep_dict
                    )
                    if changes:
                        _push_undo_snapshot(f"Same-App Replace: {leave_eng} → {replace_eng}")
                        st.session_state.assignments = new_asgn
                        st.session_state.undo_notice = None
                        _record_changes_to_session(changes, new_asgn)
                        st.session_state.manual_editor_ver += 1
                        _persist_current_state()
                        st.rerun()


# ==========================================
# MAIN STREAMLIT APP
# ==========================================
def main():
    st.title("📋 Daily Duty Auto-Assign Portal")
    st.caption(
        "Ground Engineers နှင့် Backend MS Support များကို Area, App, Role Capacity နှင့် Bad Eng Priority များအတိုင်း Auto တွဲပေးသော Portal"
    )

    # Session state initialization
    for key, default in [
        ("assignments", None),
        ("unassigned", []),
        ("zero_leader", None),
        ("warnings", []),
        ("change_history", []),
        ("pending_replace_dual", None),
        ("manual_editor_ver", 0),
        ("last_drag_event_id", None),
        ("car_share_set", set()),
        ("last_applied_car_share", None),
        ("cs_swap_notice", None),
        ("latest_changed_ms", []),
        ("all_changed_ms", []),
        ("changed_eng_badges", {}),
        ("pending_dual_origin_ms", []),
        ("undo_stack", []),
        ("undo_notice", None),
        ("_hydrated_from_disk", False),
        ("_browser_checked", False),
        ("_cloud_checked", False),
        ("_force_cloud_reload", False),
        ("_cloud_sync_ok", False),
        ("_cloud_sync_error", None),
        ("_cloud_last_sync_at", None),
        ("_remote_sync_toast", None),
        ("_load_req_id", f"init_{int(time.time() * 1000)}"),
        ("_pending_clear_id", None),
        ("_confirm_manual_clear", False),
        ("_last_saved_sig", ""),
        ("_last_saved_time", None),
        ("_last_saved_epoch", 0),
        ("_browser_sync_payload", None),
        ("_browser_sync_seq", 0),
        ("_last_imported_backup_sig", ""),
        ("_restored_source_label", ""),
        ("saved_eng_upload_names", []),
        ("saved_ms_upload_names", []),
        ("saved_cs_upload_names", []),
        ("saved_eng_upload_fname", ""),
        ("saved_ms_upload_fname", ""),
        ("saved_cs_upload_fname", ""),
    ]:
        if key not in st.session_state:
            st.session_state[key] = default

    # Step 0A: Load Shared Cloud State (Google Sheet 'Portal State') + Server Disk BEFORE widgets!
    # Works across ALL laptops with zero backup file needed, and NEVER clears overnight.
    active_gs_url = st.session_state.get("gsheet_url_input", DEFAULT_GSHEET_URL)
    active_state_tab = st.session_state.get("gsheet_state_tab_input", DEFAULT_GSHEET_STATE_TAB)
    active_webhook_url = _get_sync_webhook_url()
    cloud_transport_key, cloud_transport_label = get_cloud_sync_transport(active_gs_url)

    if st.session_state._force_cloud_reload:
        st.session_state._force_cloud_reload = False
        fetch_cloud_state_meta.clear()
        load_cloud_state_full.clear()
        cloud_latest = load_cloud_state_full(active_gs_url, active_state_tab, webhook_url=active_webhook_url)
        if isinstance(cloud_latest, dict):
            if cloud_latest.get("cleared"):
                # Teammate manually cleared on another laptop -> clear this laptop cleanly too!
                clear_portal_state()
                clear_req_id = f"clear_{int(time.time() * 1000)}"
                saved_toast = "🗑️ တခြား Laptop မှ Manual Reset လုပ်လိုက်သောကြောင့် Sync ရှင်းလင်းပြီးပါပြီ။"
                for k in list(st.session_state.keys()):
                    del st.session_state[k]
                st.session_state._hydrated_from_disk = True
                st.session_state._cloud_checked = True
                st.session_state._browser_checked = True
                st.session_state._pending_clear_id = clear_req_id
                st.session_state._remote_sync_toast = saved_toast
                st.rerun()
            elif _has_meaningful_state(cloud_latest):
                _apply_saved_state_to_session(cloud_latest)
                save_portal_state(cloud_latest)
                st.session_state._cloud_sync_ok = True
                st.session_state._cloud_last_sync_at = cloud_latest.get("saved_at")
                st.session_state._restored_source_label = "☁️ Google Sheet (Shared Team Sync)"
                st.session_state._browser_sync_seq = int(time.time() * 1000)

    if not st.session_state._hydrated_from_disk:
        disk_saved = load_portal_state()
        if _has_meaningful_state(disk_saved):
            _apply_saved_state_to_session(disk_saved)
            st.session_state._restored_source_label = "💾 Server Cache"
        st.session_state._hydrated_from_disk = True

    if not st.session_state._cloud_checked:
        cloud_saved = load_cloud_state_full(active_gs_url, active_state_tab, webhook_url=active_webhook_url)
        st.session_state._cloud_checked = True
        if isinstance(cloud_saved, dict):
            cl_ep = int(cloud_saved.get("saved_epoch") or 0)
            cur_ep = int(st.session_state.get("_last_saved_epoch") or 0)
            if cloud_saved.get("cleared"):
                st.session_state._cloud_cleared_epoch = cl_ep
                if cl_ep >= cur_ep:
                    # Cloud was manually cleared more recently than server disk -> clear disk & skip resurrecting old localStorage
                    clear_portal_state()
                    st.session_state.assignments = None
                    st.session_state.change_history = []
                    st.session_state._last_saved_epoch = cl_ep
                    st.session_state._last_saved_time = None
                    st.session_state._last_saved_sig = ""
                    st.session_state._browser_sync_payload = None
            elif _has_meaningful_state(cloud_saved):
                cur_has = _has_meaningful_state(_build_current_state_payload())
                if (not cur_has) or (cl_ep >= cur_ep):
                    _apply_saved_state_to_session(cloud_saved)
                    save_portal_state(cloud_saved)
                    st.session_state._cloud_sync_ok = True
                    st.session_state._cloud_last_sync_at = cloud_saved.get("saved_at")
                    st.session_state._restored_source_label = "☁️ Google Sheet (Shared Team Sync)"
                    st.session_state._browser_checked = True  # Cloud already has the authoritative shared state!

    # Step 0B: Permanent Browser localStorage Sync Bridge (FIXED position BEFORE any widgets!)
    # Acts as instant local fallback when Cloud Sync isn't configured yet, and mirrors Cloud state locally.
    state_bridge = _get_state_bridge_component()

    if st.session_state._pending_clear_id:
        bridge_resp = state_bridge(
            mode="clear",
            req_id=st.session_state._pending_clear_id,
            payload=None,
            key="duty_state_bridge",
            default=None,
        )
        if (
            isinstance(bridge_resp, dict)
            and bridge_resp.get("action") == "cleared"
            and bridge_resp.get("req_id") == st.session_state._pending_clear_id
        ):
            st.session_state._pending_clear_id = None
    elif not st.session_state._browser_checked:
        bridge_resp = state_bridge(
            mode="load",
            req_id=st.session_state._load_req_id,
            payload=None,
            key="duty_state_bridge",
            default=None,
        )
        if (
            isinstance(bridge_resp, dict)
            and bridge_resp.get("action") == "loaded"
            and bridge_resp.get("req_id") == st.session_state._load_req_id
        ):
            st.session_state._browser_checked = True
            browser_saved = bridge_resp.get("state") if bridge_resp.get("found") else None
            cloud_cleared_ep = int(st.session_state.get("_cloud_cleared_epoch") or 0)
            if _has_meaningful_state(browser_saved):
                cur_ep = int(st.session_state.get("_last_saved_epoch") or 0)
                br_ep = int(browser_saved.get("saved_epoch") or 0)
                cur_has = _has_meaningful_state(_build_current_state_payload())
                if br_ep <= cloud_cleared_ep:
                    # Cloud was manually cleared AFTER this browser copy -> do NOT resurrect old browser data!
                    st.session_state._pending_clear_id = f"clear_stale_{int(time.time() * 1000)}"
                elif (not cur_has) or (br_ep > cur_ep):
                    _apply_saved_state_to_session(browser_saved)
                    save_portal_state(browser_saved)
                    st.session_state._restored_source_label = "🖥️ Browser Storage"
                    # If Cloud Write is available, push restored browser state up to Cloud so teammates see it too!
                    if cloud_transport_key in ("gspread", "webhook"):
                        save_cloud_state(browser_saved, active_gs_url, active_state_tab, webhook_url=active_webhook_url)
                elif cur_has and cur_ep > br_ep:
                    st.session_state._browser_sync_seq = int(time.time() * 1000)
                    st.rerun()
            elif _has_meaningful_state(_build_current_state_payload()):
                st.session_state._browser_sync_seq = int(time.time() * 1000)
                st.rerun()
        else:
            # Wait briefly (~100ms) for browser localStorage check ONLY if Cloud & Disk had no data yet
            if not _has_meaningful_state(_build_current_state_payload()):
                st.info("⏳ သိမ်းထားသော Plan Data ကို စစ်ဆေးပြန်ယူနေပါသည်...")
                if st.button("⏭️ Skip / အသစ်စမည်", key="btn_skip_browser_restore"):
                    st.session_state._browser_checked = True
                    st.rerun()
                st.stop()
    else:
        # Already hydrated -> Check if widget inputs changed on this rerun, persist & push to Cloud + Browser!
        _persist_current_state()
        sync_payload = st.session_state.get("_browser_sync_payload")
        if _has_meaningful_state(sync_payload):
            sync_sig = st.session_state.get("_last_saved_sig", "")
            sync_seq = st.session_state.get("_browser_sync_seq", 0)
            state_bridge(
                mode="save",
                req_id=f"save_{sync_seq}_{sync_sig[:10]}",
                payload=sync_payload,
                key="duty_state_bridge",
                default=None,
            )
        else:
            state_bridge(
                mode="idle",
                req_id="idle",
                payload=None,
                key="duty_state_bridge",
                default=None,
            )

    if st.session_state.get("_remote_sync_toast"):
        st.toast(st.session_state._remote_sync_toast, icon="☁️")
        st.session_state._remote_sync_toast = None

    # ------------------------------------------
    # SIDEBAR: MASTER DATA & SETTINGS
    # ------------------------------------------
    with st.sidebar:
        st.header("⚙️ Master Data")

        eng_master_source_mode = st.radio(
            "Master Data ယူမည့်နေရာ",
            ["🌐 Google Sheet (Live Sync)", "📄 Excel File Only"],
            index=0,
            key="eng_master_source_mode",
            help="Google Sheet ကို ရွေးထားပါက Eng Data, MS Data နှင့် Bad Eng ၃ ခုလုံးကို Sheet ထဲမှ တိုက်ရိုက် Live ဆွဲဖတ်ပေးပါမည်။ Excel ဖိုင် မလိုအပ်ပါ။",
        )

        gsheet_url = st.session_state.get("gsheet_url_input", DEFAULT_GSHEET_URL)
        gsheet_eng_tab = st.session_state.get("gsheet_tab_input", DEFAULT_GSHEET_ENG_TAB)
        gsheet_ms_tab = st.session_state.get("gsheet_ms_tab_input", DEFAULT_GSHEET_MS_TAB)
        gsheet_bad_tab = st.session_state.get("gsheet_bad_tab_input", DEFAULT_GSHEET_BAD_TAB)
        manual_sync_clicked = False

        eng_df = None
        ms_df = None
        bad_map = {}
        gsheet_synced_at = None
        gs_auth_mode = None

        if eng_master_source_mode.startswith("🌐"):
            if st.button(
                "🔄 Sync Google Sheet Now (Data အသစ်ဆွဲမည်)",
                type="primary",
                use_container_width=True,
                key="btn_sync_gsheet_now",
            ):
                load_all_master_from_gsheet.clear()
                manual_sync_clicked = True

            with st.expander("🔧 Google Sheet Link / Tabs ချိန်ညှိရန်"):
                gsheet_url = st.text_input(
                    "Google Sheet URL",
                    value=gsheet_url,
                    key="gsheet_url_input",
                )
                gsheet_eng_tab = st.text_input(
                    "Eng Data Tab Name",
                    value=gsheet_eng_tab,
                    key="gsheet_tab_input",
                )
                gsheet_ms_tab = st.text_input(
                    "MS Data Tab Name",
                    value=gsheet_ms_tab,
                    key="gsheet_ms_tab_input",
                )
                gsheet_bad_tab = st.text_input(
                    "Bad Eng Tab Name",
                    value=gsheet_bad_tab,
                    key="gsheet_bad_tab_input",
                )
                gsheet_state_tab = st.text_input(
                    "Shared Plan State Tab Name",
                    value=st.session_state.get("gsheet_state_tab_input", DEFAULT_GSHEET_STATE_TAB),
                    key="gsheet_state_tab_input",
                )
                st.text_input(
                    "Apps Script Sync URL (Optional — Service Account မသုံးလျှင်)",
                    value=st.session_state.get("sync_webhook_url_input", DEFAULT_SYNC_WEBHOOK_URL),
                    placeholder="https://script.google.com/macros/s/.../exec",
                    key="sync_webhook_url_input",
                )
                st.caption(
                    "Master Data Auto-Sync: 60 စက္ကန့်တစ်ခါ | Shared Team Plan Sync: 15 စက္ကန့်တစ်ခါ စစ်ပေးပါသည်။"
                )

            try:
                eng_df, ms_df, bad_map, gs_auth_mode, gsheet_synced_at = load_all_master_from_gsheet(
                    gsheet_url,
                    eng_tab=gsheet_eng_tab,
                    ms_tab=gsheet_ms_tab,
                    bad_tab=gsheet_bad_tab,
                )

                # Sync live assignments if Eng Data / MS Data / Bad Eng changed in Google Sheet
                if st.session_state.assignments is not None:
                    upd_cnt, upd_notes = sync_live_assignments_with_master(
                        st.session_state.assignments,
                        st.session_state.unassigned,
                        eng_df,
                        bad_map,
                        ms_df,
                    )
                    if upd_cnt > 0:
                        _persist_current_state()
                        st.info(
                            f"🔄 Google Sheet အသစ်အတိုင်း လက်ရှိ Assign များ ({upd_cnt} ချက်) ကို Update လုပ်ပြီးပါပြီ။"
                        )
                    elif manual_sync_clicked:
                        st.toast(
                            f"✅ Sync ပြီးပါပြီ! ({len(eng_df)} Eng | {len(ms_df)} MS | {len(bad_map)} Bad Eng)",
                            icon="🔄",
                        )
                elif manual_sync_clicked:
                    st.toast(
                        f"✅ Sync ပြီးပါပြီ! ({len(eng_df)} Eng | {len(ms_df)} MS | {len(bad_map)} Bad Eng)",
                        icon="🔄",
                    )

                st.success(
                    f"✅ Google Sheet Live Synced!\n\n"
                    f"• Source: 🌐 **{gs_auth_mode}**\n"
                    f"• Engineers (`{gsheet_eng_tab}`): **{len(eng_df)}**\n"
                    f"• MS Support (`{gsheet_ms_tab}`): **{len(ms_df)}**\n"
                    f"• Bad Eng Rules (`{gsheet_bad_tab}`): **{len(bad_map)}**\n"
                    f"• Last Sync: **{gsheet_synced_at}** (Auto 60s)"
                )
            except Exception as gs_exc:
                st.error(f"⚠️ Google Sheet ချိတ်မရသေးပါ:\n\n{gs_exc}")
                # Graceful fallback to local/uploaded Excel only if Google Sheet fails
                default_path = "Data For Daily Duty Assign Portal.xlsx"
                fallback_excel = st.file_uploader(
                    "ယာယီ Master Excel File တင်သုံးရန် (Fallback)",
                    type=["xlsx"],
                    key="fallback_excel_uploader",
                )
                fallback_src = fallback_excel if fallback_excel is not None else (
                    default_path if os.path.exists(default_path) else None
                )
                if fallback_src is not None:
                    try:
                        eng_df, ms_df, bad_map = load_master_data(fallback_src)
                        st.info(
                            f"📄 Excel Fallback ဖြင့် ယာယီဖွင့်ထားပါသည် "
                            f"({len(eng_df)} Eng | {len(ms_df)} MS | {len(bad_map)} Bad Eng)"
                        )
                    except Exception as xl_exc:
                        st.error(f"Fallback Excel ဖတ်ရာတွင် Error: {xl_exc}")
                        st.stop()
                else:
                    st.stop()
        else:
            uploaded_master = st.file_uploader(
                "Master Excel File တင်ရန် (Eng Data / MS Data / Bad Eng)",
                type=["xlsx"],
                help="Excel ဖိုင်တင်သုံးလိုပါက ဤနေရာတွင် Upload တင်ပါ။",
                key="excel_only_master_uploader",
            )
            default_path = "Data For Daily Duty Assign Portal.xlsx"
            master_source = uploaded_master if uploaded_master is not None else (
                default_path if os.path.exists(default_path) else None
            )
            if master_source is None:
                st.error("Master Excel file မတွေ့ပါ။ Excel ဖိုင် Upload တင်ပေးပါ (သို့မဟုတ် Google Sheet Mode ပြန်ရွေးပါ)။")
                st.stop()
            try:
                eng_df, ms_df, bad_map = load_master_data(master_source)
                st.success(
                    f"✅ Master Excel Loaded!\n\n"
                    f"• Engineers: **{len(eng_df)}**\n"
                    f"• MS Support: **{len(ms_df)}**\n"
                    f"• Bad Eng Rules: **{len(bad_map)}**"
                )
            except Exception as exc:
                st.error(f"Master Excel ဖတ်ရာတွင် Error ဖြစ်နေပါသည်: {exc}")
                st.stop()

        st.divider()
        st.subheader("👑 Leader 0-Assign Setting")
        leader_names = ms_df[ms_df["Role"] == "Leader"]["MS Name"].tolist()
        zl_options = ["None"] + leader_names
        if (
            "preferred_zero_leader_widget" in st.session_state
            and st.session_state["preferred_zero_leader_widget"] not in zl_options
        ):
            st.session_state["preferred_zero_leader_widget"] = "None"
        preferred_zero_leader = st.selectbox(
            "Assign 0 ထားမည့် Leader (Optional)",
            options=zl_options,
            key="preferred_zero_leader_widget",
            help="None ထားပါက မည်သည့် Leader ကိုမှ Assign 0 မထားဘဲ Duty ရှိသော Leader အားလုံးကို ပုံမှန်အတိုင်း Assign ချပေးပါမည်။ 0 ထားလိုသော Leader ရှိမှသာ ရွေးပေးပါ။",
        )

        st.divider()
        st.subheader("☁️ Team Cloud Sync (Multi-Laptop)")

        cur_t_key, cur_t_label = get_cloud_sync_transport(gsheet_url)
        cur_state_tab = st.session_state.get("gsheet_state_tab_input", DEFAULT_GSHEET_STATE_TAB)
        cur_wh_url = _get_sync_webhook_url()

        if cur_t_key in ("gspread", "webhook"):
            if st.session_state.get("_cloud_sync_error"):
                st.warning(f"⚠️ Cloud Sync Warning: {st.session_state._cloud_sync_error}")
            else:
                st.success(
                    f"☁️ **Multi-Laptop Sync Active!**\n\n"
                    f"• Backend: **{cur_t_label}**\n"
                    f"• Shared Tab: **`{cur_state_tab}`**\n"
                    f"• Last Saved: **{st.session_state._last_saved_time or '-'}**\n\n"
                    "🔒 Manual Clear မလုပ်မချင်း ညဘက် Auto မပျက်ဘဲ Laptop တိုင်းတွင် တူတူပေါ်ပါမည်။"
                )
            live_auto_sync = st.toggle(
                "⚡ Live Team Auto-Sync (15s)",
                value=True,
                key="live_auto_sync_toggle",
                help="On ထားပါက တခြား Laptop မှ Edit လုပ်လိုက်သည်နှင့် 15 စက္ကန့်အတွင်း ဤ Laptop တွင် Auto Update ပြပေးပါမည်။",
            )
            if st.button("🔄 Pull Latest Team Plan Now", use_container_width=True, key="btn_sidebar_pull_cloud"):
                st.session_state._force_cloud_reload = True
                st.session_state._remote_sync_toast = "☁️ Google Sheet မှ နောက်ဆုံး Team Plan ကို ဆွဲယူပြီးပါပြီ!"
                st.rerun()
        else:
            live_auto_sync = False
            st.warning(
                "💻 **Local Save Mode (ဤ Laptop တစ်လုံးတည်းသာ)**\n\n"
                "တခြား Laptop များနှင့်ပါ Real-Time Sync ဖြစ်ပြီး Backup မလိုဘဲ အမြဲပေါ်နေစေရန် Streamlit Cloud Secrets ထဲတွင် **`portal_sync_url`** (Apps Script) သို့မဟုတ် **`[gcp_service_account]`** ထည့်ပေးပါ။"
            )
            if st.session_state._last_saved_time:
                st.caption(f"✅ Local Saved at: **{st.session_state._last_saved_time}**")

        if not st.session_state.get("_confirm_manual_clear", False):
            if st.button("🗑️ Manual Reset / Clear All Data", use_container_width=True, key="btn_ask_manual_clear"):
                st.session_state._confirm_manual_clear = True
                st.rerun()
        else:
            st.warning("⚠️ လက်ရှိ Plan နှင့် Assign အားလုံးကို (Laptop အားလုံးမှပါ) အပြီးဖျက်မှာ သေချာပါသလား?")
            mc1, mc2 = st.columns(2)
            with mc1:
                if st.button("✅ ဖျက်မည်", type="primary", use_container_width=True, key="btn_confirm_manual_clear"):
                    clear_portal_state()
                    clear_cloud_state(gsheet_url, cur_state_tab, webhook_url=cur_wh_url)
                    clear_req_id = f"clear_{int(time.time() * 1000)}"
                    for k in list(st.session_state.keys()):
                        del st.session_state[k]
                    st.session_state._hydrated_from_disk = True
                    st.session_state._cloud_checked = True
                    st.session_state._browser_checked = True
                    st.session_state._pending_clear_id = clear_req_id
                    st.rerun()
            with mc2:
                if st.button("❌ Cancel", use_container_width=True, key="btn_cancel_manual_clear"):
                    st.session_state._confirm_manual_clear = False
                    st.rerun()

        with st.expander("📦 Backup ဖိုင် သိမ်း/ပြန်ထည့် (PC ပြောင်းသုံးရန်)"):
            cur_backup_payload = _build_current_state_payload()
            if _has_meaningful_state(cur_backup_payload):
                cur_backup_payload["saved_at"] = st.session_state._last_saved_time or now_mmt().strftime("%Y-%m-%d %I:%M:%S %p")
                cur_backup_payload["saved_epoch"] = st.session_state._last_saved_epoch or int(time.time() * 1000)
                backup_bytes = json.dumps(cur_backup_payload, ensure_ascii=False, indent=2).encode("utf-8")
                st.download_button(
                    "⬇️ လက်ရှိ Plan ကို Backup ဖိုင်သိမ်း (.json)",
                    data=backup_bytes,
                    file_name=f"Daily_Duty_Plan_Backup_{now_mmt().strftime('%Y-%m-%d')}.json",
                    mime="application/json",
                    use_container_width=True,
                    key="btn_dl_plan_backup",
                )
            uploaded_backup = st.file_uploader(
                "Backup ဖိုင် (.json) ပြန်ထည့်ရန်",
                type=["json"],
                key="upload_plan_backup_json",
            )
            if uploaded_backup is not None:
                raw_bk = uploaded_backup.getvalue()
                bk_sig = hashlib.md5(raw_bk).hexdigest()
                if bk_sig != st.session_state.get("_last_imported_backup_sig"):
                    try:
                        bk_data = json.loads(raw_bk.decode("utf-8"))
                        if isinstance(bk_data, dict) and _has_meaningful_state(bk_data):
                            bk_data["saved_epoch"] = int(time.time() * 1000)
                            bk_data["saved_at"] = now_mmt().strftime("%Y-%m-%d %I:%M:%S %p")
                            save_portal_state(bk_data)
                            st.session_state._last_imported_backup_sig = bk_sig
                            # Re-hydrate cleanly on rerun before widgets are instantiated
                            for k in list(st.session_state.keys()):
                                if k not in ("_last_imported_backup_sig",):
                                    del st.session_state[k]
                            st.session_state._hydrated_from_disk = False
                            st.session_state._browser_checked = True
                            st.session_state._browser_sync_seq = int(time.time() * 1000)
                            st.rerun()
                        else:
                            st.error("Backup ဖိုင်ထဲတွင် Plan Data မတွေ့ပါ။")
                    except Exception as bk_exc:
                        st.error(f"Backup ဖိုင် ဖတ်မရပါ: {bk_exc}")

        with st.expander("📖 Master Data ကြည့်ရန်"):
            st.write(f"**Eng Data ({len(eng_df)} ယောက်)**")
            eng_search_q = st.text_input(
                "Engineer ရှာကြည့်ရန်",
                placeholder="နာမည် သို့မဟုတ် Area ရိုက်ရှာပါ...",
                key="sidebar_eng_search",
            )
            if eng_search_q.strip():
                q_low = eng_search_q.strip().lower()
                filtered_eng_view = eng_df[
                    eng_df["Engineer List"].str.lower().str.contains(q_low, na=False)
                    | eng_df["Area"].str.lower().str.contains(q_low, na=False)
                    | eng_df["App"].str.lower().str.contains(q_low, na=False)
                ]
            else:
                filtered_eng_view = eng_df
            st.dataframe(filtered_eng_view, use_container_width=True, hide_index=True, height=220)
            st.write("**MS Data**")
            st.dataframe(ms_df, use_container_width=True, hide_index=True)
            st.write("**Bad Eng Priority**")
            ms_lookup_side = ms_df.set_index("MS Name").to_dict("index")
            bad_rows = [
                {
                    "Eng Name": k,
                    "Effective Priority (Leader Last)": " → ".join(
                        order_bad_priorities_leader_last(v, ms_lookup_side)
                    ),
                }
                for k, v in bad_map.items()
            ]
            st.dataframe(pd.DataFrame(bad_rows), use_container_width=True, hide_index=True)

    # ------------------------------------------
    # STEP 1: DAILY INPUT (INDEPENDENT TEXT OR EXCEL FOR BOTH ENG & MS)
    # ------------------------------------------
    st.subheader("1️⃣ ယနေ့ Daily Duty List ထည့်သွင်းရန်")

    today_eng_raw = []
    today_ms_raw = []
    eng_uploaded_file = None

    in_col1, in_col2 = st.columns(2)

    with in_col1:
        with st.container(border=True):
            st.markdown("#### 👷‍♂️ Ground Engineer List")
            eng_input_mode = st.radio(
                "Engineer List ထည့်ပုံ",
                ["✍️ စာနဲ့ (Copy/Paste)", "📁 Excel / CSV ဖိုင်"],
                horizontal=True,
                key="eng_input_mode",
            )
            if eng_input_mode.startswith("✍️"):
                eng_text = st.text_area(
                    "Ground Engineer List (တစ်ကြောင်းတစ်ယောက် သို့မဟုတ် Comma ခြားပြီး ထည့်ပါ)",
                    height=220,
                    placeholder="Aung Moe Lwin\nHein Linn Htet-2\nBo Bo Kyaw\n...",
                    key="eng_text_area",
                )
                today_eng_raw = parse_text_list(eng_text)
            else:
                eng_uploaded_file = st.file_uploader(
                    "Engineer List Excel / CSV ဖိုင်တင်ရန်",
                    type=["xlsx", "xls", "csv"],
                    key="eng_file_uploader",
                )
                if eng_uploaded_file is not None:
                    today_eng_raw = extract_names_from_uploaded_file(
                        eng_uploaded_file,
                        key_prefix="eng_upload",
                        preferred_keywords=["eng", "engineer", "name"],
                    )
                    st.session_state.saved_eng_upload_names = today_eng_raw
                    st.session_state.saved_eng_upload_fname = eng_uploaded_file.name
                elif st.session_state.saved_eng_upload_names:
                    today_eng_raw = st.session_state.saved_eng_upload_names
                    st.info(
                        f"💾 Refresh မတိုင်ခင် တင်ထားသော Excel မှ Engineer **{len(today_eng_raw)} ယောက်** "
                        f"({st.session_state.saved_eng_upload_fname}) ကို ပြန်ယူထားပါသည်။"
                    )

    with in_col2:
        with st.container(border=True):
            st.markdown("#### 🎧 Backend MS List")
            ms_input_mode = st.radio(
                "MS List ထည့်ပုံ",
                ["✍️ စာနဲ့ (Copy/Paste)", "📁 Excel / CSV ဖိုင်", "☑️ Checkbox ရွေးရန်"],
                horizontal=True,
                key="ms_input_mode",
            )
            if ms_input_mode.startswith("✍️"):
                ms_text = st.text_area(
                    "On-Duty MS List (တစ်ကြောင်းတစ်ယောက် သို့မဟုတ် Comma ခြားပြီး ထည့်ပါ)",
                    height=220,
                    placeholder="Kyaw Min Tun-4\nNaing Naine\nNge Aung Bo\n...",
                    key="ms_text_area",
                )
                today_ms_raw = parse_text_list(ms_text)
            elif ms_input_mode.startswith("📁"):
                use_same_file = False
                if eng_uploaded_file is not None:
                    use_same_file = st.checkbox(
                        "Engineer တင်ထားတဲ့ Excel ဖိုင်ထဲကပဲ MS List ယူမည်",
                        value=False,
                        key="ms_use_same_file",
                    )
                if use_same_file and eng_uploaded_file is not None:
                    ms_file_src = eng_uploaded_file
                else:
                    ms_file_src = st.file_uploader(
                        "MS List Excel / CSV ဖိုင်တင်ရန်",
                        type=["xlsx", "xls", "csv"],
                        key="ms_file_uploader",
                    )
                if ms_file_src is not None:
                    today_ms_raw = extract_names_from_uploaded_file(
                        ms_file_src,
                        key_prefix="ms_upload",
                        preferred_keywords=["ms", "support", "backend", "name"],
                    )
                    st.session_state.saved_ms_upload_names = today_ms_raw
                    st.session_state.saved_ms_upload_fname = ms_file_src.name
                elif st.session_state.saved_ms_upload_names:
                    today_ms_raw = st.session_state.saved_ms_upload_names
                    st.info(
                        f"💾 Refresh မတိုင်ခင် တင်ထားသော Excel မှ MS **{len(today_ms_raw)} ယောက်** "
                        f"({st.session_state.saved_ms_upload_fname}) ကို ပြန်ယူထားပါသည်။"
                    )
            else:
                all_ms_list = ms_df["MS Name"].tolist()
                if "ms_multiselect" in st.session_state:
                    st.session_state["ms_multiselect"] = [
                        m for m in st.session_state["ms_multiselect"] if m in all_ms_list
                    ]
                    today_ms_raw = st.multiselect(
                        "ယနေ့ Duty ကျသော MS List ရွေးပါ",
                        options=all_ms_list,
                        key="ms_multiselect",
                    )
                else:
                    today_ms_raw = st.multiselect(
                        "ယနေ့ Duty ကျသော MS List ရွေးပါ",
                        options=all_ms_list,
                        default=all_ms_list,
                        key="ms_multiselect",
                    )

    matched_engs, unmatched_engs = match_names_case_insensitive(
        today_eng_raw, eng_df["Engineer List"].tolist()
    )
    matched_ms, unmatched_ms = match_names_case_insensitive(
        today_ms_raw, ms_df["MS Name"].tolist()
    )

    if unmatched_engs:
        st.warning(
            f"⚠️ Master 'Eng Data' ထဲတွင် မတွေ့သော Engineer နာမည် {len(unmatched_engs)} ခု: "
            + ", ".join(unmatched_engs)
        )
    if unmatched_ms:
        st.warning(
            f"⚠️ Master 'MS Data' ထဲတွင် မတွေ့သော MS နာမည် {len(unmatched_ms)} ခု: "
            + ", ".join(unmatched_ms)
        )

    # ------------------------------------------
    # OPTIONAL: CAR SHARE ENGINEER LIST (TEXT OR EXCEL)
    # ------------------------------------------
    today_car_share_raw = []
    with st.container(border=True):
        st.markdown("#### 🚗 Car Share Engineer List (Optional)")
        st.caption(
            "MS ၆ ယောက်ကိုင်ရမည့်အခါ ဤ List ထဲမှ App တူ Car Share Engineer များကို ၆ ယောက်ကိုင် MS ဆီသို့ ဦးစားပေး ထည့်သွင်းပေးပါမည်။"
        )
        cs_input_mode = st.radio(
            "Car Share Engineer List ထည့်ပုံ",
            ["✍️ စာနဲ့ (Copy/Paste)", "📁 Excel / CSV ဖိုင်"],
            horizontal=True,
            key="cs_input_mode",
        )
        if cs_input_mode.startswith("✍️"):
            cs_text = st.text_area(
                "Car Share Engineer List (တစ်ကြောင်းတစ်ယောက် သို့မဟုတ် Comma ခြားပြီး ထည့်ပါ)",
                height=130,
                placeholder="Aung Moe Lwin\nHein Linn Htet-2\n...",
                key="cs_text_area",
            )
            today_car_share_raw = parse_text_list(cs_text)
        else:
            cs_use_same_file = False
            if eng_uploaded_file is not None:
                cs_use_same_file = st.checkbox(
                    "Engineer တင်ထားတဲ့ Excel ဖိုင်ထဲကပဲ Car Share List ယူမည်",
                    value=False,
                    key="cs_use_same_file",
                )
            if cs_use_same_file and eng_uploaded_file is not None:
                cs_file_src = eng_uploaded_file
            else:
                cs_file_src = st.file_uploader(
                    "Car Share Engineer List Excel / CSV ဖိုင်တင်ရန်",
                    type=["xlsx", "xls", "csv"],
                    key="cs_file_uploader",
                )
            if cs_file_src is not None:
                today_car_share_raw = extract_names_from_uploaded_file(
                    cs_file_src,
                    key_prefix="cs_upload",
                    preferred_keywords=["car", "share", "eng", "engineer", "name"],
                )
                st.session_state.saved_cs_upload_names = today_car_share_raw
                st.session_state.saved_cs_upload_fname = cs_file_src.name
            elif st.session_state.saved_cs_upload_names:
                today_car_share_raw = st.session_state.saved_cs_upload_names
                st.info(
                    f"💾 Refresh မတိုင်ခင် တင်ထားသော Excel မှ Car Share **{len(today_car_share_raw)} ယောက်** "
                    f"({st.session_state.saved_cs_upload_fname}) ကို ပြန်ယူထားပါသည်။"
                )

        matched_car_share, unmatched_car_share = match_names_case_insensitive(
            today_car_share_raw, eng_df["Engineer List"].tolist()
        )
        if unmatched_car_share:
            st.warning(
                f"⚠️ Master 'Eng Data' ထဲတွင် မတွေ့သော Car Share Engineer နာမည် {len(unmatched_car_share)} ခု: "
                + ", ".join(unmatched_car_share)
            )

        matched_eng_set_now = set(matched_engs)
        cs_not_in_duty = [e for e in matched_car_share if e not in matched_eng_set_now]
        if cs_not_in_duty and matched_engs:
            auto_add_cs = st.checkbox(
                f"Ground Engineer List ထဲမပါသေးသော Car Share Engineer ({len(cs_not_in_duty)} ယောက်) ကိုပါ ယနေ့ Duty List ထဲ ပေါင်းထည့်မည်",
                value=False,
                key="auto_add_missing_cs_chk",
            )
            if auto_add_cs:
                matched_engs = matched_engs + cs_not_in_duty
                matched_eng_set_now = set(matched_engs)
                cs_not_in_duty = []

        active_car_share = [e for e in matched_car_share if e in matched_eng_set_now]

        # If Auto Assign has ALREADY been run, match against the live assigned engineers as well
        live_assigned_set = set()
        if st.session_state.assignments is not None:
            for r_live in st.session_state.assignments.values():
                for e_live in r_live["engineers"]:
                    live_assigned_set.add(e_live["Engineer List"])
        live_active_car_share = (
            [e for e in matched_car_share if e in live_assigned_set]
            if live_assigned_set
            else active_car_share
        )

        if matched_car_share:
            eng_lookup_cs = eng_df.set_index("Engineer List").to_dict("index")
            shown_cs = live_active_car_share if live_assigned_set else active_car_share
            cs_cw = sum(1 for e in shown_cs if eng_lookup_cs[e]["App"] == "First Byte/Chatwoot")
            cs_gc = sum(1 for e in shown_cs if eng_lookup_cs[e]["App"] == "G-Chat")
            st.caption(
                f"✅ Car Share List: **{len(matched_car_share)} ယောက်** | "
                f"ယနေ့ Assign/Duty ထဲပါဝင်သူ: **{len(shown_cs)} ယောက်** "
                f"(Chatwoot: **{cs_cw}** | G-Chat: **{cs_gc}**)"
            )

        # Post-Assignment Live Car Share Swap (preserves all existing assignments!)
        if st.session_state.assignments is not None:
            cs_act_col1, cs_act_col2 = st.columns([2, 2])
            with cs_act_col1:
                auto_swap_on_paste = st.checkbox(
                    "⚡ စာနဲ့ထည့်လိုက်တာနဲ့ အရင် Assign မပျက်ဘဲ 6 ယောက် MS ထဲ Auto Swap လုပ်မည်",
                    value=True,
                    key="auto_swap_cs_on_paste_chk",
                )
            with cs_act_col2:
                manual_apply_cs_btn = st.button(
                    "🔄 6 ယောက် MS ထဲ Car Share Swap ထည့်မည် (အရင် Assign မပျက်ပါ)",
                    type="primary",
                    use_container_width=True,
                    disabled=(len(matched_car_share) == 0 and len(st.session_state.car_share_set) == 0),
                    key="btn_apply_cs_swap_top",
                )

            cur_cs_sig = tuple(sorted(live_active_car_share))
            should_auto_apply_cs = (
                cs_input_mode.startswith("✍️")
                and auto_swap_on_paste
                and st.session_state.last_applied_car_share is not None
                and cur_cs_sig != st.session_state.last_applied_car_share
            )

            if manual_apply_cs_btn or should_auto_apply_cs:
                new_asgn, cs_changes, cs_info = apply_car_share_swap_to_existing(
                    st.session_state.assignments, live_active_car_share
                )
                _push_undo_snapshot("Car Share Swap")
                st.session_state.assignments = new_asgn
                st.session_state.undo_notice = None
                st.session_state.car_share_set = set(live_active_car_share)
                st.session_state.last_applied_car_share = cur_cs_sig
                ts = now_mmt().strftime("%I:%M:%S %p")
                for ch in cs_changes:
                    ch["Time"] = ts
                    st.session_state.change_history.insert(0, ch)
                if cs_info["six_ms_count"] == 0:
                    st.session_state.cs_swap_notice = (
                        f"🚗 Car Share Tag ({cs_info['tagged_count']} ယောက်) ကို Update လုပ်ပြီးပါပြီ။ "
                        f"လက်ရှိတွင် 6 ယောက်ကိုင် MS မရှိသေးသောကြောင့် Swap မလိုအပ်ပါ။"
                    )
                elif cs_info["swaps_done"] > 0:
                    st.session_state.cs_swap_notice = (
                        f"✅ အရင် Assign မပျက်ဘဲ 6 ယောက် MS များထဲသို့ Car Share **{cs_info['swaps_done']} တွဲ** "
                        f"Swap ထည့်ပြီးပါပြီ — " + " | ".join(cs_info["six_ms_summary"])
                    )
                else:
                    st.session_state.cs_swap_notice = (
                        f"🚗 Car Share Tag ({cs_info['tagged_count']} ယောက်) Update ပြီးပါပြီ — "
                        f"6 ယောက် MS များထဲတွင် ထပ် Swap ရန် App တူ Car Share Engineer မကျန်တော့ပါ ("
                        + " | ".join(cs_info["six_ms_summary"]) + ")။"
                    )
                st.session_state.manual_editor_ver += 1
                _persist_current_state()
                st.rerun()

    # ------------------------------------------
    # OPTIONAL: MANUAL G-CHAT MS SELECTION
    # ------------------------------------------
    selected_gchat_ms = []
    strict_gchat_ms = True
    if matched_ms:
        ms_lookup_ui = ms_df.set_index("MS Name").to_dict("index")
        eng_lookup_ui = eng_df.set_index("Engineer List").to_dict("index")

        mdy_gc_cnt = sum(
            1 for e in matched_engs
            if eng_lookup_ui[e]["App"] == "G-Chat" and get_city_group(eng_lookup_ui[e]["Area"]) == "Mandalay"
        )
        oc_gc_cnt = sum(
            1 for e in matched_engs
            if eng_lookup_ui[e]["App"] == "G-Chat" and get_city_group(eng_lookup_ui[e]["Area"]) == "Other City"
        )
        total_gc_cnt = mdy_gc_cnt + oc_gc_cnt

        with st.container(border=True):
            st.markdown("#### 💬 G-Chat MS ရွေးချယ်ရန် (Optional)")
            if matched_engs:
                rec_ms_cnt = (mdy_gc_cnt + 4) // 5 if mdy_gc_cnt > 0 else 0
                st.caption(
                    f"ယနေ့ G-Chat Engineer စုစုပေါင်း: **{total_gc_cnt} ယောက်** "
                    f"(MDY: **{mdy_gc_cnt}** | Other City: **{oc_gc_cnt}**) — "
                    f"မရွေးထားပါက System မှ Auto ရွေးပေးပါမည် (အကြံပြု G-Chat MS: ~**{rec_ms_cnt}** ယောက်)"
                )
            else:
                st.caption("မရွေးထားပါက System မှ G-Chat MS များကို Auto ရွေးချယ်ပေးပါမည်။")

            gc_col1, gc_col2 = st.columns([3, 2])
            with gc_col1:
                if "selected_gchat_ms_widget" in st.session_state:
                    st.session_state["selected_gchat_ms_widget"] = [
                        m for m in st.session_state["selected_gchat_ms_widget"] if m in matched_ms
                    ]
                selected_gchat_ms = st.multiselect(
                    "G-Chat ကိုင်မည့် MS ရွေးပါ",
                    options=matched_ms,
                    format_func=lambda m: f"{m} ({ms_lookup_ui[m]['Region']} | {ms_lookup_ui[m]['Role']})",
                    placeholder="Auto (မရွေးထားလျှင် System မှ ခွဲပေးမည်)",
                    key="selected_gchat_ms_widget",
                )
            with gc_col2:
                if selected_gchat_ms:
                    st.write("")
                    strict_gchat_ms = st.checkbox(
                        "ရွေးထားသော MS များကိုသာ G-Chat ချမည် (Strict)",
                        value=True,
                        help="On ထားပါက ရွေးထားသော MS များကိုသာ G-Chat ချပေးပြီး မလောက်မှ Dual Alert ပြပါမည်။ Off ထားပါက မလောက်လျှင် System မှ G-Chat MS ထပ်ဖြည့်ပေးပါမည်။",
                        key="strict_gchat_ms_widget",
                    )
                    sel_norm_cap = sum(
                        3 if ms_lookup_ui[m]["Role"] == "Leader" else 5
                        for m in selected_gchat_ms
                    )
                    sel_max_cap = sum(
                        get_hard_cap(ms_lookup_ui[m]["Role"])
                        for m in selected_gchat_ms
                    )
                    st.caption(
                        f"✅ ရွေးထားသော G-Chat MS: **{len(selected_gchat_ms)} ယောက်** "
                        f"(Normal Cap: **{sel_norm_cap}** / Max Cap: **{sel_max_cap}**)"
                    )

    btn_col1, btn_col2 = st.columns([2, 5])
    with btn_col1:
        run_btn = st.button(
            f"🚀 Auto Assign တွဲမည် ({len(matched_engs)} Eng / {len(matched_ms)} MS)",
            type="primary",
            use_container_width=True,
            disabled=(len(matched_engs) == 0 or len(matched_ms) == 0),
        )

    if run_btn:
        asgn, un, zl, warns = run_auto_assignment(
            matched_engs,
            matched_ms,
            eng_df,
            ms_df,
            bad_map,
            preferred_zero_leader=preferred_zero_leader,
            selected_gchat_ms=selected_gchat_ms,
            strict_gchat_ms=strict_gchat_ms,
            car_share_engs=active_car_share,
        )
        st.session_state.assignments = asgn
        st.session_state.car_share_set = set(active_car_share)
        st.session_state.last_applied_car_share = tuple(sorted(active_car_share))
        st.session_state.cs_swap_notice = None
        st.session_state.unassigned = un
        st.session_state.zero_leader = zl
        st.session_state.warnings = warns
        st.session_state.change_history = []
        st.session_state.latest_changed_ms = []
        st.session_state.all_changed_ms = []
        st.session_state.changed_eng_badges = {}
        st.session_state.pending_dual_origin_ms = []
        st.session_state.undo_stack = []
        st.session_state.undo_notice = None
        st.session_state.pending_replace_dual = None
        st.session_state.manual_editor_ver += 1
        _persist_current_state()
        st.rerun()

    # ------------------------------------------
    # STEP 2: RESULTS, DUAL ALERT & EXPORT
    # ------------------------------------------
    if st.session_state.assignments is not None:
        asgn = st.session_state.assignments
        unassigned = st.session_state.unassigned

        st.divider()

        # KPI Summary
        total_assigned = sum(len(r["engineers"]) for r in asgn.values())
        active_ms_cnt = sum(1 for r in asgn.values() if len(r["engineers"]) > 0)
        avg_load = (total_assigned / active_ms_cnt) if active_ms_cnt else 0.0
        dual_ms_cnt = sum(1 for r in asgn.values() if r["is_dual"])

        k1, k2, k3, k4, k5 = st.columns(5)
        k1.metric("Assigned Engineers", total_assigned)
        k2.metric("Active MS / Total MS", f"{active_ms_cnt} / {len(asgn)}")
        k3.metric("Avg Eng / Active MS", f"{avg_load:.2f}")
        k4.metric("Pending Dual Alert", len(unassigned))
        k5.metric("Dual-App MS", dual_ms_cnt)

        if st.session_state.undo_notice:
            st.info(st.session_state.undo_notice)

        if st.session_state.cs_swap_notice:
            st.success(st.session_state.cs_swap_notice)

        # If user uploaded a new Excel Car Share list that hasn't been applied yet, show a quick apply button here too
        if (
            st.session_state.last_applied_car_share is not None
            and tuple(sorted(live_active_car_share)) != st.session_state.last_applied_car_share
            and len(live_active_car_share) > 0
        ):
            st.warning(
                f"🚗 Car Share List အသစ် ({len(live_active_car_share)} ယောက်) ထည့်ထားပါသည်။ "
                f"Auto Assign အသစ်ပြန်မနှိပ်ဘဲ လက်ရှိ 6 ယောက် MS များထဲသို့ Car Share Swap ထည့်ရန် အောက်ပါခလုတ်ကို နှိပ်ပါ။"
            )
            if st.button(
                "🔄 Car Share List အသစ်ကို လက်ရှိ 6 ယောက် MS ထဲ Swap ထည့်မည်",
                type="primary",
                key="btn_apply_cs_swap_results",
            ):
                new_asgn, cs_changes, cs_info = apply_car_share_swap_to_existing(
                    asgn, live_active_car_share
                )
                _push_undo_snapshot("Car Share Swap")
                st.session_state.assignments = new_asgn
                st.session_state.undo_notice = None
                st.session_state.car_share_set = set(live_active_car_share)
                st.session_state.last_applied_car_share = tuple(sorted(live_active_car_share))
                ts = now_mmt().strftime("%I:%M:%S %p")
                for ch in cs_changes:
                    ch["Time"] = ts
                    st.session_state.change_history.insert(0, ch)
                if cs_info["six_ms_count"] == 0:
                    st.session_state.cs_swap_notice = (
                        f"🚗 Car Share Tag ({cs_info['tagged_count']} ယောက်) ကို Update လုပ်ပြီးပါပြီ။ "
                        f"လက်ရှိတွင် 6 ယောက်ကိုင် MS မရှိသေးသောကြောင့် Swap မလိုအပ်ပါ။"
                    )
                elif cs_info["swaps_done"] > 0:
                    st.session_state.cs_swap_notice = (
                        f"✅ အရင် Assign မပျက်ဘဲ 6 ယောက် MS များထဲသို့ Car Share **{cs_info['swaps_done']} တွဲ** "
                        f"Swap ထည့်ပြီးပါပြီ — " + " | ".join(cs_info["six_ms_summary"])
                    )
                else:
                    st.session_state.cs_swap_notice = (
                        f"🚗 Car Share Tag ({cs_info['tagged_count']} ယောက်) Update ပြီးပါပြီ — "
                        f"6 ယောက် MS များထဲတွင် ထပ် Swap ရန် App တူ Car Share Engineer မကျန်တော့ပါ ("
                        + " | ".join(cs_info["six_ms_summary"]) + ")။"
                    )
                st.session_state.manual_editor_ver += 1
                _persist_current_state()
                st.rerun()

        for w in st.session_state.warnings:
            st.info(f"ℹ️ {w}")

        # ------------------------------------------
        # DUAL EXCEPTION ALERT (IF ANY UNASSIGNED)
        # ------------------------------------------
        if unassigned:
            st.error(
                f"🚨 **Dual App Exception Alert!** — App တူ MS များ ပြည့်နေပြီ (သို့) သီးသန့် MS မပေးနိုင်သော Engineer **{len(unassigned)} ယောက်** ကျန်နေပါသည်။ အောက်တွင် Dual ကိုင်ပေးမည့် MS ကို ရွေးချယ်ပေးပါ။"
            )
            with st.container(border=True):
                auto_reduce_dual_load = st.checkbox(
                    "⚖️ Dual ကိုင်ရမည့် MS ကို ရသလောက် Load လျှော့ပေးမည် (Leader → Max 3, Regular → Max 4 ဖြစ်အောင် 4 ယောက်သမားများဆီ Auto ညှိပေးမည်)",
                    value=True,
                    key="auto_reduce_dual_load_chk",
                )

                # Build common eligible MS list (Leaders first, then Regular MS by load)
                all_leaders_elig = sorted(
                    [
                        m
                        for m, r in asgn.items()
                        if r["ms"]["Role"] == "Leader"
                    ],
                    key=lambda m: (
                        1 if m == st.session_state.zero_leader else 0,
                        len(asgn[m]["engineers"]),
                        m,
                    ),
                )

                def _dual_opt_label(m):
                    r = asgn[m]
                    if r["ms"]["Role"] == "Leader":
                        z_tag = " [0-Standby]" if m == st.session_state.zero_leader else ""
                        return f"👑 {m} (Leader - Any Area / Dual OK{z_tag} | {len(r['engineers'])}/{r['ms']['Hard Cap']})"
                    return f"{m} ({r['ms']['Region']} | {r['ms']['Role']} | {r['city_group']} - {r['app']} | {len(r['engineers'])}/{r['ms']['Hard Cap']})"

                # Quick "Assign All to One MS" option when >= 2 Dual engineers exist
                assign_all_target = None
                if len(unassigned) > 1:
                    first_city = unassigned[0]["City Group"]
                    common_reg = sorted(
                        [
                            m
                            for m, r in asgn.items()
                            if r["ms"]["Role"] != "Leader"
                            and r["city_group"] == first_city
                            and len(r["engineers"]) < r["ms"]["Hard Cap"]
                        ],
                        key=lambda m: (len(asgn[m]["engineers"]), m),
                    )
                    other_reg = sorted(
                        [
                            m
                            for m, r in asgn.items()
                            if r["ms"]["Role"] != "Leader"
                            and m not in common_reg
                            and len(r["engineers"]) < r["ms"]["Hard Cap"]
                        ],
                        key=lambda m: (len(asgn[m]["engineers"]), m),
                    )
                    bulk_dual_opts = ["(တစ်ယောက်ချင်း ခွဲရွေးမည်)"] + all_leaders_elig + common_reg + other_reg
                    bulk_choice = st.selectbox(
                        f"⚡ {len(unassigned)} ယောက်လုံးကို MS တစ်ယောက်တည်းဆီ တစ်ခါတည်း ထည့်မည် (Optional)",
                        options=bulk_dual_opts,
                        format_func=lambda x: x if x.startswith("(") else _dual_opt_label(x),
                        key="dual_bulk_target_sel",
                    )
                    if not bulk_choice.startswith("("):
                        assign_all_target = bulk_choice

                selections = {}
                for i, eng in enumerate(unassigned):
                    same_city_reg = sorted(
                        [
                            m
                            for m, r in asgn.items()
                            if r["ms"]["Role"] != "Leader"
                            and r["city_group"] == eng["City Group"]
                            and (len(r["engineers"]) < r["ms"]["Hard Cap"] or auto_reduce_dual_load)
                        ],
                        key=lambda m: (len(asgn[m]["engineers"]), 0 if asgn[m]["ms"]["Role"] == "Senior" else 1, m),
                    )
                    other_reg = sorted(
                        [
                            m
                            for m, r in asgn.items()
                            if r["ms"]["Role"] != "Leader"
                            and m not in same_city_reg
                            and len(r["engineers"]) < r["ms"]["Hard Cap"]
                        ],
                        key=lambda m: (len(asgn[m]["engineers"]), m),
                    )
                    eligible_ms = all_leaders_elig + same_city_reg + other_reg

                    c_a, c_b = st.columns([2, 3])
                    with c_a:
                        st.markdown(
                            f"**{eng['Engineer List']}** — `{eng['Area']}` (`{eng['City Group']}`) | App: **`{eng['App']}`**"
                        )
                    with c_b:
                        if assign_all_target:
                            selections[eng["Engineer List"]] = assign_all_target
                            st.markdown(f"➡️ **`{_dual_opt_label(assign_all_target)}`**")
                        elif eligible_ms:
                            chosen_ms = st.selectbox(
                                f"Dual ကိုင်မည့် MS ရွေးပါ ({eng['Engineer List']})",
                                options=eligible_ms,
                                format_func=_dual_opt_label,
                                key=f"dual_sel_{i}_{eng['Engineer List']}",
                                label_visibility="collapsed",
                            )
                            selections[eng["Engineer List"]] = chosen_ms
                        else:
                            st.error("MS အားလုံး Max Capacity (5/6) ပြည့်နေပါပြီ!")

                if selections and st.button("✅ Confirm Dual Assignment", type="primary"):
                    new_asgn, new_unassigned, dual_changes = assign_dual_engineers_with_relief(
                        asgn, unassigned, selections, auto_reduce_load=auto_reduce_dual_load
                    )
                    _push_undo_snapshot("Dual Assignment")
                    st.session_state.assignments = new_asgn
                    st.session_state.undo_notice = None
                    st.session_state.unassigned = new_unassigned
                    _record_changes_to_session(dual_changes, new_asgn, merge_with_pending_dual=True)
                    st.session_state.manual_editor_ver += 1
                    _persist_current_state()
                    st.rerun()

        # ------------------------------------------
        # DOWNLOAD EXCEL & ONE-CLICK DUAL LOAD RELIEF
        # ------------------------------------------
        overloaded_dual_ms = [
            m
            for m, r in asgn.items()
            if r["is_dual"]
            and len(r["engineers"]) > (3 if r["ms"]["Role"] == "Leader" else 4)
        ]
        excel_bytes = build_excel_export(asgn, unassigned)
        today_str = now_mmt().strftime("%Y-%m-%d")

        undo_stack_now = st.session_state.get("undo_stack", [])
        can_undo_now = len(undo_stack_now) > 0
        last_undo_hint = (
            f"နောက်ဆုံးလုပ်ဆောင်မှု: {undo_stack_now[-1]['label']} (Ctrl+Z ဖြင့်လည်း Undo လုပ်နိုင်သည်)"
            if can_undo_now
            else "Undo လုပ်စရာ ပြောင်းလဲမှု မရှိသေးပါ (Ctrl+Z)"
        )

        cloud_active_now = cloud_transport_key in ("gspread", "webhook")
        if overloaded_dual_ms and cloud_active_now:
            dl_col1, dl_col_undo, dl_col_sync, dl_col2 = st.columns([1.8, 1.15, 1.15, 1.5])
        elif overloaded_dual_ms:
            dl_col1, dl_col_undo, dl_col2 = st.columns([2, 1.3, 1.7])
            dl_col_sync = None
        elif cloud_active_now:
            dl_col1, dl_col_undo, dl_col_sync, dl_col2 = st.columns([2.1, 1.25, 1.25, 0.4])
        else:
            dl_col1, dl_col_undo, dl_col2 = st.columns([2.2, 1.3, 1.5])
            dl_col_sync = None

        with dl_col1:
            st.download_button(
                label="📥 Color-Coded Excel ဖိုင် Download ဆွဲရန် (.xlsx)",
                data=excel_bytes,
                file_name=f"Daily_Duty_Assign_{today_str}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )
        with dl_col_undo:
            if st.button(
                f"↩️ Undo ({len(undo_stack_now)}) [Ctrl+Z]",
                use_container_width=True,
                disabled=not can_undo_now,
                help=last_undo_hint,
                key="btn_global_undo_main",
            ):
                if _perform_undo():
                    st.rerun()

        if dl_col_sync is not None:
            with dl_col_sync:
                if st.button(
                    "☁️ Sync Team Edits",
                    use_container_width=True,
                    help="တခြား Laptop မှ Edit လုပ်ထားသော နောက်ဆုံး Assign များကို ချက်ချင်းဆွဲယူမည်",
                    key="btn_main_sync_team",
                ):
                    st.session_state._force_cloud_reload = True
                    st.session_state._remote_sync_toast = "☁️ နောက်ဆုံး Team Edit များကို Sync ဆွဲယူပြီးပါပြီ!"
                    st.rerun()

        _inject_global_ctrl_z_shortcut(can_undo_now)

        with dl_col2:
            if overloaded_dual_ms:
                if st.button(
                    f"⚖️ Dual MS Load လျှော့မည် ({', '.join(overloaded_dual_ms)})",
                    use_container_width=True,
                    help="Dual ကိုင်ထားပြီး ဝန်များနေသော MS (Leader > 3 / Regular > 4) ထံမှ 4 ယောက်သမား MS များဆီ Auto ပြောင်းညှိပေးပါမည်။",
                ):
                    cur_a = asgn
                    all_relief = []
                    for d_ms in overloaded_dual_ms:
                        cur_a, r_ch = rebalance_dual_ms_load(cur_a, d_ms)
                        all_relief.extend(r_ch)
                    if all_relief:
                        _push_undo_snapshot("Dual Load Relief")
                        st.session_state.assignments = cur_a
                        st.session_state.undo_notice = None
                        _record_changes_to_session(all_relief, cur_a)
                        st.session_state.manual_editor_ver += 1
                        _persist_current_state()
                        st.rerun()
                    else:
                        st.info("4 ယောက်အောက် လွတ်နေသော Compatible MS မရှိတော့ပါ။")

        # ------------------------------------------
        # DISPLAY TABS (MATCHING SCREENSHOT)
        # ------------------------------------------
        tab1, tab2, tab3, tab4, tab_all, tab5 = st.tabs(
            [
                "🟦 MDY Chatwoot",
                "🟩 MDY Google Chat",
                "🟧 Other City Chatwoot",
                "🟪 Other City G-Chat",
                "🔀 All MS (Drag Across All)",
                "📊 MS Summary",
            ]
        )

        ms_lookup_tabs = ms_df.set_index("MS Name").to_dict("index")

        with tab1:
            items = [
                (m, r)
                for m, r in asgn.items()
                if r["city_group"] == "Mandalay" and r["app"] == "First Byte/Chatwoot"
            ]
            render_tab_with_drag_and_table(asgn, items, "MDY CW", "mdy_cw", ms_lookup_tabs, eng_df=eng_df, bad_map=bad_map)

        with tab2:
            items = [
                (m, r)
                for m, r in asgn.items()
                if r["city_group"] == "Mandalay" and r["app"] == "G-Chat"
            ]
            render_tab_with_drag_and_table(asgn, items, "MDY G-Chat", "mdy_gc", ms_lookup_tabs, eng_df=eng_df, bad_map=bad_map)

        with tab3:
            items = [
                (m, r)
                for m, r in asgn.items()
                if r["city_group"] == "Other City" and r["app"] == "First Byte/Chatwoot"
            ]
            render_tab_with_drag_and_table(asgn, items, "Other City CW", "oc_cw", ms_lookup_tabs, eng_df=eng_df, bad_map=bad_map)

        with tab4:
            items = [
                (m, r)
                for m, r in asgn.items()
                if r["city_group"] == "Other City" and r["app"] == "G-Chat"
            ]
            render_tab_with_drag_and_table(asgn, items, "Other City G-Chat", "oc_gc", ms_lookup_tabs, eng_df=eng_df, bad_map=bad_map)

        with tab_all:
            all_items = list(asgn.items())
            render_tab_with_drag_and_table(
                asgn, all_items, "All On-Duty MS", "all_ms", ms_lookup_tabs, eng_df=eng_df, bad_map=bad_map, show_group_info=True
            )

        with tab5:
            sum_rows = []
            for ms_name, rec in sorted(
                asgn.items(), key=lambda x: (x[1]["city_group"], x[1]["app"], x[0])
            ):
                area_counts = (
                    pd.Series([e["Area"] for e in rec["engineers"]]).value_counts().to_dict()
                    if rec["engineers"]
                    else {}
                )
                sum_rows.append(
                    {
                        "MS Name": ms_name,
                        "Region": rec["ms"]["Region"],
                        "Role": rec["ms"]["Role"],
                        "City Group": _get_display_city_group(rec),
                        "Primary App": rec["app"],
                        "Assigned": len(rec["engineers"]),
                        "Max Cap": rec["ms"]["Hard Cap"],
                        "Car Share": sum(1 for e in rec["engineers"] if e.get("Is Car Share")),
                        "Dual App": "Yes" if rec["is_dual"] else "No",
                        "Areas Breakdown": ", ".join(
                            f"{k}({v})" for k, v in area_counts.items()
                        )
                        if area_counts
                        else "-",
                    }
                )
            st.dataframe(pd.DataFrame(sum_rows), use_container_width=True, hide_index=True)

        # ------------------------------------------
        # STEP 2B: FULL MS-TO-MS GROUP SWAP
        # ------------------------------------------
        st.divider()
        st.subheader("2️⃣ 🔁 MS Group တစ်ခုလုံး လဲရန် (Full MS Swap)")
        st.caption(
            "MS (A) အောက်ရှိ Engineer အားလုံး နှင့် MS (B) အောက်ရှိ Engineer အားလုံးကို တစ်ခါတည်း အကုန်လဲလှယ်ပေးပါမည် (0-Assign MS သို့မဟုတ် Backup MS ဆီသို့ Group တစ်ခုလုံး လွှဲပြောင်းရန်လည်း သုံးနိုင်ပါသည်)။"
        )

        ms_lookup_manual = ms_df.set_index("MS Name").to_dict("index")

        include_all_master_ms = st.checkbox(
            "Master MS List ထဲက အခြား MS များကိုပါ Manual ရွေးခွင့်ထည့်ပြမည် (Optional)",
            value=False,
            key="include_all_master_ms_chk",
        )
        on_duty_ms_sorted = sorted(asgn.keys())
        if include_all_master_ms:
            extra_ms = sorted([m for m in ms_df["MS Name"].tolist() if m not in asgn])
            selectable_ms_list = on_duty_ms_sorted + extra_ms
        else:
            selectable_ms_list = on_duty_ms_sorted

        def _fmt_ms_option(m_name):
            if m_name in asgn:
                r = asgn[m_name]
                return (
                    f"{m_name} ({r['ms']['Region']} | {r['ms']['Role']} | "
                    f"{_get_display_city_group(r)} | {r['app']} | "
                    f"{len(r['engineers'])}/{r['ms']['Hard Cap']})"
                )
            info = ms_lookup_manual.get(m_name, {})
            return f"{m_name} ({info.get('Region', '')} | {info.get('Role', '')} | Off-List / 0)"

        fc1, fc2, fc3 = st.columns([2, 2, 1])
        with fc1:
            full_ms_a = st.selectbox(
                "MS (A) ရွေးပါ",
                options=on_duty_ms_sorted,
                format_func=_fmt_ms_option,
                key="man_full_ms_a",
            )
        with fc2:
            full_ms_b_opts = [m for m in selectable_ms_list if m != full_ms_a]
            full_ms_b = st.selectbox(
                "လဲလှယ်မည့် MS (B) ရွေးပါ",
                options=full_ms_b_opts,
                format_func=_fmt_ms_option,
                key="man_full_ms_b",
            )
        with fc3:
            st.write("")
            st.write("")
            if st.button(
                "🔁 Group အကုန်လဲမည်",
                type="primary",
                use_container_width=True,
                disabled=(not full_ms_a or not full_ms_b),
                key="btn_man_full_swap",
            ):
                new_asgn, changes = process_manual_full_ms_swap(
                    asgn, full_ms_a, full_ms_b, ms_lookup_manual
                )
                _push_undo_snapshot(f"Full MS Swap: {full_ms_a} ↔ {full_ms_b}")
                st.session_state.assignments = new_asgn
                st.session_state.undo_notice = None
                _record_changes_to_session(changes, new_asgn)
                st.session_state.manual_editor_ver += 1
                _persist_current_state()
                st.rerun()

        if full_ms_a and full_ms_b:
            p_col1, p_col2 = st.columns(2)
            with p_col1:
                engs_a_preview = [e["Engineer List"] for e in asgn.get(full_ms_a, {}).get("engineers", [])]
                st.info(
                    f"**{full_ms_a}** ({len(engs_a_preview)} ယောက်): "
                    + (", ".join(engs_a_preview) if engs_a_preview else "(0 Assigned)")
                )
            with p_col2:
                engs_b_preview = [e["Engineer List"] for e in asgn.get(full_ms_b, {}).get("engineers", [])]
                st.info(
                    f"**{full_ms_b}** ({len(engs_b_preview)} ယောက်): "
                    + (", ".join(engs_b_preview) if engs_b_preview else "(0 Assigned)")
                )

        # ------------------------------------------
        # STEP 3: ENGINEER REPLACE (DIFFERENT APP ONLY)
        # ------------------------------------------
        st.divider()
        st.subheader("3️⃣ 🔄 Engineer Replace (Different App)")
        st.caption(
            "App မတူသော Engineer အစားထိုးရန်အတွက် သုံးပါ (Leave ဖယ်ရှားခြင်း နှင့် Same-App Replace ကို အပေါ်က Drag & Drop Table တွင် တိုက်ရိုက်လုပ်နိုင်ပါသည်)။ "
            "Save လုပ်ပြီးပါက ပြောင်းလဲသွားသော List Only ကို အောက်တွင် Photo ရိုက်ရန် Static Color Table ဖြင့် ပြပေးပါမည်။"
        )

        assigned_eng_map = {}
        for ms_name, rec in asgn.items():
            for e in rec["engineers"]:
                assigned_eng_map[e["Engineer List"]] = (ms_name, e)
        assigned_eng_names = sorted(assigned_eng_map.keys())
        eng_lookup_full = eng_df.set_index("Engineer List").to_dict("index")

        if assigned_eng_names:
            rc1, rc2, rc3 = st.columns([2, 2, 1])
            with rc1:
                rep_leave_eng = st.selectbox(
                    "ခွင့်ယူမည့် Engineer (Current List)",
                    options=assigned_eng_names,
                    format_func=lambda x: f"{x} ({assigned_eng_map[x][0]} | {assigned_eng_map[x][1]['Area']} | {assigned_eng_map[x][1]['App']})",
                    key="rep_leave_sel",
                )

            leave_app = assigned_eng_map[rep_leave_eng][1]["App"]
            diff_app_unassigned = sorted(
                [
                    e
                    for e in eng_df["Engineer List"].tolist()
                    if e not in assigned_eng_map and eng_lookup_full[e]["App"] != leave_app
                ]
            )

            with rc2:
                if diff_app_unassigned:
                    rep_new_eng = st.selectbox(
                        f"အစားဝင်မည့် Engineer (Different App — {leave_app} မဟုတ်သူ)",
                        options=diff_app_unassigned,
                        format_func=lambda x: f"{x} ({eng_lookup_full[x]['Area']} | {eng_lookup_full[x]['App']})",
                        key="rep_new_diff_sel",
                    )
                else:
                    rep_new_eng = None
                    st.selectbox(
                        "အစားဝင်မည့် Engineer (Different App)",
                        options=["(App မတူသော လွတ်နေသည့် Engineer မရှိပါ)"],
                        disabled=True,
                        key="rep_new_diff_empty",
                    )

            with rc3:
                st.write("")
                st.write("")
                if st.button(
                    "💾 Save Replacement",
                    type="primary",
                    use_container_width=True,
                    disabled=(not rep_leave_eng or not rep_new_eng),
                    key="btn_apply_diff_app_replace",
                ):
                    info = eng_lookup_full[rep_new_eng]
                    rep_dict = {
                        "Engineer List": rep_new_eng,
                        "Area": info["Area"],
                        "City Group": get_city_group(info["Area"]),
                        "App": info["App"],
                        "Is Bad": rep_new_eng in bad_map,
                        "Is Car Share": rep_new_eng in st.session_state.car_share_set,
                        "Bad Priorities": order_bad_priorities_leader_last(
                            bad_map.get(rep_new_eng, []),
                            ms_df.set_index("MS Name").to_dict("index"),
                        ),
                    }
                    new_asgn, changes, pend_dual = process_replacement_leave(
                        asgn, rep_leave_eng, rep_dict, zero_leader_name=st.session_state.zero_leader
                    )
                    _push_undo_snapshot(f"Different-App Replace: {rep_leave_eng} → {rep_new_eng}")
                    st.session_state.assignments = new_asgn
                    st.session_state.undo_notice = None
                    _record_changes_to_session(changes, new_asgn)
                    if pend_dual is not None:
                        st.session_state.unassigned.append(pend_dual)
                        st.session_state.pending_dual_origin_ms = list(st.session_state.latest_changed_ms)
                    st.session_state.manual_editor_ver += 1
                    _persist_current_state()
                    st.rerun()

        # ------------------------------------------
        # CHANGED LIST ONLY — STATIC COLOR TABLE (FOR PHOTO / SCREENSHOT)
        # ------------------------------------------
        latest_changed_valid = [m for m in st.session_state.get("latest_changed_ms", []) if m in asgn]
        all_changed_valid = [m for m in st.session_state.get("all_changed_ms", []) if m in asgn]

        if latest_changed_valid or all_changed_valid:
            st.divider()
            st.subheader("📸 ပြောင်းလဲသွားသော List Only (Photo ရိုက်ရန် — Static Color Table)")

            ct_col1, ct_col2 = st.columns([3, 1])
            with ct_col1:
                changed_scope = st.radio(
                    "ပြမည့် Changed List",
                    [
                        f"📸 နောက်ဆုံးပြောင်းလဲမှုသာ (Latest Save — {len(latest_changed_valid)} MS)",
                        f"📸 ပြောင်းထားသမျှ MS အားလုံး (All Changed — {len(all_changed_valid)} MS)",
                    ],
                    index=0,
                    horizontal=True,
                    key="changed_static_table_scope",
                    label_visibility="collapsed",
                )
            with ct_col2:
                if st.button("🧹 Clear Changed Table", use_container_width=True, key="btn_clear_changed_static"):
                    st.session_state.latest_changed_ms = []
                    st.session_state.all_changed_ms = []
                    st.session_state.changed_eng_badges = {}
                    st.session_state.pending_dual_origin_ms = []
                    _persist_current_state()
                    st.rerun()

            chosen_ms_names = (
                latest_changed_valid
                if changed_scope.startswith("📸 နောက်ဆုံး")
                else all_changed_valid
            )
            changed_items = [(m, asgn[m]) for m in chosen_ms_names if m in asgn]

            if changed_items:
                ms_cmap = _compute_tab_ms_color_map(asgn)
                st.markdown(
                    render_colored_assignment_html(
                        changed_items,
                        "Changed MS",
                        extra_eng_tags=st.session_state.get("changed_eng_badges", {}),
                        ms_color_map=ms_cmap,
                    ),
                    unsafe_allow_html=True,
                )

        # ------------------------------------------
        # CHANGE LOG (DETAILED HISTORY TABLE)
        # ------------------------------------------
        if st.session_state.change_history:
            st.divider()
            with st.expander(
                f"📌 ပြောင်းလဲမှု မှတ်တမ်းအသေးစိတ် (Change Log — {len(st.session_state.change_history)} Rows)",
                expanded=False,
            ):
                ch_df = pd.DataFrame(st.session_state.change_history)
                cols_order = [
                    c
                    for c in ["Time", "Type", "Engineer", "Area", "App", "From MS", "To MS", "Note"]
                    if c in ch_df.columns
                ]
                st.dataframe(ch_df[cols_order], use_container_width=True, hide_index=True)
                if st.button("🗑️ Change Log ရှင်းမည်"):
                    st.session_state.change_history = []
                    _persist_current_state()
                    st.rerun()


    # Auto-save any input changes (even before clicking Auto Assign)
    _persist_current_state()

    # Lightweight Background Team-Sync Poller (checks ONLY tiny meta cell every 15s!)
    # Automatically refreshes screen ONLY when another laptop pushed a newer edit or manual clear.
    if (
        cloud_transport_key in ("gspread", "webhook")
        and st.session_state.get("live_auto_sync_toggle", True)
        and hasattr(st, "fragment")
    ):
        @st.fragment(run_every=15)
        def _live_team_sync_watcher():
            try:
                cur_url = st.session_state.get("gsheet_url_input", DEFAULT_GSHEET_URL)
                cur_tab = st.session_state.get("gsheet_state_tab_input", DEFAULT_GSHEET_STATE_TAB)
                cur_wh = _get_sync_webhook_url()
                remote_meta = fetch_cloud_state_meta(cur_url, cur_tab, webhook_url=cur_wh)
                if not isinstance(remote_meta, dict):
                    return
                remote_ep = int(remote_meta.get("saved_epoch") or 0)
                local_ep = int(st.session_state.get("_last_saved_epoch") or 0)
                if remote_ep > local_ep:
                    st.session_state._force_cloud_reload = True
                    st.session_state._remote_sync_toast = (
                        f"☁️ တခြား Laptop မှ Edit ({remote_meta.get('saved_at', '')}) ကို Auto-Sync လုပ်ပြီးပါပြီ!"
                    )
                    try:
                        st.rerun(scope="app")
                    except TypeError:
                        st.rerun()
            except Exception:
                pass

        _live_team_sync_watcher()


if __name__ == "__main__":
    main()
