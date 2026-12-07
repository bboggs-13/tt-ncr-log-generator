"""Site Visit Post-Processing Tools — Streamlit web app.

Two TT site-visit tools behind one "What would you like to do?" choice:
  • Post-process report — captions the photos (REPORT.NCR/GO.OBS-n), adds section
    borders, tightens spacing and adds signatures (caption_engine.py, section_boxes.py).
  • Generate an NCR log — converts a PlanRadar CSV export into the formatted TT
    Excel log, plus the Time Sensitive summary PDF (engine.py, summary_pdf.py).

Styling mirrors the Thornton Tomasetti website: warm cream canvas, bold
headings, olive (#8B9064) + terra cotta (#D4451D) accents, cool-gray body
text (#76767B). Theme base lives in .streamlit/config.toml.

Run locally:   streamlit run app.py
"""
from pathlib import Path
_CAPTION_ENGINE_VERSION = "2026-11-09.1"   # must match caption_engine.ENGINE_VERSION
_NCR_ENGINE_VERSION = "2026-11-17.2"       # must match engine.ENGINE_VERSION
_NCR_EMAIL_VERSION = "2026-11-17.1"        # must match ncr_email.EMAIL_VERSION

import streamlit as st
from PIL import Image

import base64
import html

import engine

_ICON = Image.open(Path(engine.ASSETS) / "tt_icon.png")

def _icon_b64(name):
    return base64.b64encode((Path(engine.ASSETS) / name).read_bytes()).decode()

_PAPERCLIP_B64 = _icon_b64("paperclip.png")
_BUILDING_B64 = _icon_b64("building.png")
_MAGNIFIER_B64 = _icon_b64("clipboard.png")
_LINK_B64 = _icon_b64("link.png")
_TOOLS_B64 = _icon_b64("tools.png")

def field_label(icon_b64, text, tip=None, container=None):
    """Icon + text label for an input. With `tip`, an (i) icon is added and the
    explanation shows only while the mouse is over the label (or it has focus)."""
    tip_html = ""
    if tip:
        tip_html = ('<span class="tt-tip-icon" aria-hidden="true">i</span>'
                    f'<span class="tt-tip-text" role="tooltip">{html.escape(tip)}</span>')
    cls, attrs = ("tt-field-label tt-has-tip", ' tabindex="0"') if tip else ("tt-field-label", "")
    (container or st).markdown(
        f'<div class="{cls}"{attrs}>'
        f'<img src="data:image/png;base64,{icon_b64}"/> {text}{tip_html}</div>',
        unsafe_allow_html=True,
    )

st.set_page_config(
    page_title="Site Visit Post-Processing Tools",
    page_icon=_ICON,
    layout="centered",
)

# --- TT-website-inspired styling ---
st.markdown(
    """
    <style>
      :root {
        --tt-olive: #8B9064;
        --tt-terra: #D4451D;
        --tt-gray:  #76767B;
        --tt-ink:   #1A1A17;
        --tt-cream: #FAF9F5;
      }
      .block-container { padding-top: 3.5rem; max-width: 860px; }

      /* Small uppercase category label, like the TT site's NEWS / INSIGHT tags */
      .tt-eyebrow {
        color: var(--tt-terra);
        font-size: 0.75rem;
        font-weight: 700;
        letter-spacing: 0.18em;
        text-transform: uppercase;
        margin: 0.75rem 0 0.25rem;
      }
      /* Big bold near-black headline, TT-style */
      h1 {
        color: var(--tt-ink) !important;
        font-weight: 800 !important;
        letter-spacing: -0.02em;
        line-height: 1.05;
      }
      h2, h3 {
        color: var(--tt-ink) !important;
        font-weight: 700 !important;
        letter-spacing: -0.01em;
      }
      /* Section labels get an olive tint to echo the wordmark */
      h3 { color: var(--tt-olive) !important; text-transform: none; }

      /* Terra-cotta rule under the header, echoing the site's accent bars */
      .tt-rule { height: 4px; width: 64px; background: var(--tt-terra);
                 border: none; margin: 1rem 0 1.5rem; border-radius: 2px; }

      /* Metric values in terra cotta, labels in olive */
      [data-testid="stMetricValue"] { color: var(--tt-terra) !important; font-weight: 800; }
      [data-testid="stMetricLabel"] { color: var(--tt-olive) !important;
                 text-transform: uppercase; letter-spacing: 0.08em; font-size: 0.72rem; }

      /* Buttons: use primaryColor (terra cotta); darken slightly on hover */
      .stDownloadButton button, .stButton button { font-weight: 700; letter-spacing: 0.01em; }
      .stDownloadButton button:hover, .stButton button:hover { filter: brightness(0.93); }

      /* Icon + text labels for the input fields */
      .tt-field-label {
        display: flex; align-items: center; gap: 8px;
        font-size: 0.9rem; font-weight: 600; color: var(--tt-ink);
        margin: 0.5rem 0 0.35rem;
      }
      .tt-field-label img { height: 20px; width: 20px; object-fit: contain; }

      /* Thin divider between the tool choice and the selected tool */
      .tt-divider { border: none; height: 1px; background: #E4DFD3; margin: 1.1rem 0 0.6rem; }

      /* Hover-only explanations on field labels: frosted cream card, olive accent */
      .tt-has-tip { position: relative; cursor: help; width: fit-content; outline: none; }
      .tt-tip-icon {
        display: inline-flex; align-items: center; justify-content: center;
        width: 16px; height: 16px; border-radius: 50%;
        background: rgba(139, 144, 100, 0.14); color: var(--tt-olive);
        font-size: 10px; font-weight: 700; font-style: italic; font-family: Georgia, serif;
        transition: background 0.15s ease, color 0.15s ease;
      }
      .tt-has-tip:hover .tt-tip-icon, .tt-has-tip:focus .tt-tip-icon {
        background: var(--tt-olive); color: #FFFFFF;
      }
      .tt-tip-text {
        visibility: hidden; opacity: 0; transform: translateY(-4px);
        transition: opacity 0.16s ease, transform 0.16s ease, visibility 0.16s;
        position: absolute; left: -6px; top: calc(100% + 10px); z-index: 1000;
        width: max-content; max-width: min(420px, 85vw);
        background: rgba(250, 249, 245, 0.97);           /* TT cream; masks text underneath */
        -webkit-backdrop-filter: blur(10px) saturate(1.2);
        backdrop-filter: blur(10px) saturate(1.2);
        border: 1px solid rgba(139, 144, 100, 0.28);
        border-left: 3px solid var(--tt-olive);
        border-radius: 10px;
        box-shadow: 0 8px 24px rgba(26, 26, 23, 0.10), 0 1px 3px rgba(26, 26, 23, 0.06);
        color: var(--tt-ink);
        font-size: 0.8rem; font-weight: 400; line-height: 1.55; letter-spacing: 0.005em;
        padding: 10px 14px 10px 12px;
        pointer-events: none;
      }
      .tt-tip-text::before {                               /* small pointer toward the label */
        content: ""; position: absolute; top: -6px; left: 18px;
        width: 10px; height: 10px; transform: rotate(45deg);
        background: rgba(250, 249, 245, 0.99);
        border-top: 1px solid rgba(139, 144, 100, 0.28);
        border-left: 1px solid rgba(139, 144, 100, 0.28);
        border-top-left-radius: 2px;
      }
      .tt-has-tip:hover .tt-tip-text, .tt-has-tip:focus .tt-tip-text {
        visibility: visible; opacity: 1; transform: translateY(0);
      }
      /* Let the tooltip float over the widget below instead of being clipped */
      [data-testid="stElementContainer"]:has(.tt-has-tip),
      .element-container:has(.tt-has-tip) { position: relative; z-index: 5; overflow: visible !important; }
      /* The label being hovered rises above everything below it (incl. the next label) */
      [data-testid="stElementContainer"]:has(.tt-has-tip:hover),
      [data-testid="stElementContainer"]:has(.tt-has-tip:focus),
      .element-container:has(.tt-has-tip:hover),
      .element-container:has(.tt-has-tip:focus) { z-index: 1000; }
      [data-testid="stMarkdownContainer"]:has(.tt-has-tip) { overflow: visible !important; }

      /* Keep the logo fully visible: square edges, no crop */
      [data-testid="stImage"] img, .stImage img {
        border-radius: 0 !important;
        object-fit: contain !important;
        clip-path: none !important;
      }
    </style>
    """,
    unsafe_allow_html=True,
)

# --- Header ---
st.image(str(engine.LOGO_PATH), width=280)
st.markdown('<div class="tt-eyebrow">Façade Engineering</div>', unsafe_allow_html=True)
st.title("Site Visit Post-Processing Tools")
st.markdown('<hr class="tt-rule">', unsafe_allow_html=True)
st.caption("Tools for finishing PlanRadar site visit outputs: post-process a report, "
           "or turn a non-conformance export into the formatted TT log.")

TOOL_CAPTIONS = "Post-process report"
TOOL_NCR = "Generate an NCR log"
_TOOL_TIPS = (
    "Post-process report: upload a site visit report PDF to caption its photos, add "
    "section borders, tighten spacing and add signatures.  ·  Generate an NCR log: upload a "
    "PlanRadar CSV export and download the formatted TT Excel log."
)


def render_ncr_log():
    """NCR log tool: PlanRadar CSV → formatted TT Excel log (+ summary PDF)."""
    global engine
    if getattr(engine, "ENGINE_VERSION", None) != _NCR_ENGINE_VERSION:
        import importlib
        engine = importlib.reload(engine)   # Streamlit can keep an old copy in memory after an update
    if getattr(engine, "ENGINE_VERSION", None) != _NCR_ENGINE_VERSION:
        st.error(
            f"engine.py is out of date (found {getattr(engine, 'ENGINE_VERSION', 'an older version')}, "
            f"this app needs {_NCR_ENGINE_VERSION}). Upload the new engine.py and the three "
            "Special templates in assets/ together with app.py, then reboot the app "
            "(Manage app → Reboot). No log is generated until they match, so the columns "
            "can't come out mixed up."
        )
        st.stop()
    # Inspection type selector (drives which template/columns are used)
    field_label(_MAGNIFIER_B64, "Inspection type")
    _type_keys = list(engine.INSPECTION_TYPES.keys())
    _type_labels = dict(engine.INSPECTION_TYPES)
    try:
        insp_type = st.segmented_control(
            "Inspection type", options=_type_keys,
            format_func=lambda k: _type_labels[k],
            default=engine.DEFAULT_PROFILE, label_visibility="collapsed",
        ) or engine.DEFAULT_PROFILE
    except AttributeError:
        insp_type = st.radio(
            "Inspection type", options=_type_keys,
            format_func=lambda k: _type_labels[k],
            horizontal=True, label_visibility="collapsed",
        )

    # PlanRadar access: Yes adds the "Link to ticket" column, No leaves it out
    field_label(_LINK_B64, "Does the contractor have PlanRadar access?",
                tip="Yes includes the PlanRadar Link to ticket column in the log. "
                    "No leaves it out, since the contractor can't open the links.")
    _pr_options = ["Yes", "No"]
    try:
        _pr = st.segmented_control(
            "PlanRadar access", options=_pr_options, default="Yes",
            label_visibility="collapsed", key="planradar_access",
        ) or "Yes"
    except AttributeError:
        _pr = st.radio("PlanRadar access", options=_pr_options, horizontal=True,
                       label_visibility="collapsed", key="planradar_access")
    planradar_access = _pr == "Yes"

    # Log type buttons (same style as Inspection type) for each inspection type
    log_variant = None
    if insp_type in engine.LOG_VARIANTS:
        _log_label = st.empty()   # filled below, once the chosen log type is known
        _variants = list(engine.LOG_VARIANTS[insp_type].keys())
        try:
            log_variant = st.segmented_control(
                "Log type", options=_variants, default=_variants[0],
                label_visibility="collapsed", key=f"log_type_{insp_type}",
            ) or _variants[0]          # clicking the active button again keeps a selection
        except AttributeError:         # older Streamlit without segmented_control
            log_variant = st.radio(
                "Log type", options=_variants, horizontal=True,
                label_visibility="collapsed", key=f"log_type_{insp_type}",
            )
        _note = engine.get_profile(engine.resolve_profile_key(insp_type, log_variant)).ui_note
        field_label(_MAGNIFIER_B64, "Log type", tip=_note or None, container=_log_label)
    profile_key = engine.resolve_profile_key(insp_type, log_variant)

    _profile = engine.with_planradar_link(engine.get_profile(profile_key), planradar_access)
    with st.expander(f"Expected CSV columns — {_profile.label}"):
        st.write(", ".join(engine.expected_columns(_profile)))
        st.write(f"**Required:** {', '.join(_profile.required_columns)}")

    field_label(_BUILDING_B64, "Project name (written to cell A4)")
    project = st.text_input(
        "Project name (written to cell A4)",
        value="134 Jane Street",
        label_visibility="collapsed",
    )

    field_label(_PAPERCLIP_B64, "Upload CSV")
    uploaded = st.file_uploader(
        "Upload CSV", type=["csv"], label_visibility="collapsed"
    )

    if uploaded is not None:
        csv_bytes = uploaded.getvalue()
        try:
            xlsx, df, msgs = engine.process_csv_bytes(
                csv_bytes, inspection_type=profile_key,
                project_name=project.strip() or "134 Jane Street",
                planradar_access=planradar_access,
            )
        except Exception as e:  # noqa: BLE001
            st.error(f"Could not read the CSV: {e}")
            st.stop()

        ok = xlsx is not None
        blocking = [m for m in msgs if not m.startswith("Note:")]
        notes = [m for m in msgs if m.startswith("Note:")]

        if not ok:
            for m in blocking:
                st.error(m)
            st.stop()

        for m in notes:
            st.info(m)

        st.success(f"Validated {len(df)} rows.")

        st.subheader("Preview")
        st.dataframe(df.head(15), use_container_width=True)

        # Status summary
        counts = df["Status"].str.strip().str.lower().value_counts().to_dict() if "Status" in df else {}
        open_n = counts.get("open", 0)
        inprog_n = counts.get("in progress", 0) + counts.get("in-progress", 0) + counts.get("wip", 0)
        closed_n = counts.get("closed", 0) + counts.get("close", 0)
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Total rows", len(df))
        c2.metric("Open", open_n)
        c3.metric("In Progress", inprog_n)
        c4.metric("Closed", closed_n)

        _suffix = {
            "special": "NCR_Log",
            "special_time": "Time_Sensitive_NCR_Log",
            "special_closeout": "Project_Closeout_NCR_Log",
            "regular": "Site_Inspection_Log",
            "regular_time": "Time_Sensitive_Site_Inspection_Log",
        }.get(profile_key, "Log")
        out_name = f"{(project.strip() or 'TT').replace(' ', '_')}_{_suffix}.xlsx"
        st.download_button(
            "⬇ Download completed Excel workbook",
            data=xlsx,
            file_name=out_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )

        # Every log: landscape PDF of the open items, exactly as the workbook opens
        import log_pdf
        try:
            _log_pdf = log_pdf.build_log_pdf(xlsx, _profile)
        except Exception as e:  # noqa: BLE001 - the Excel download above still works
            _log_pdf = None
            st.warning(f"The log PDF couldn't be created: {e}")
        if _log_pdf:
            st.download_button(
                "📄 Download log PDF",
                data=_log_pdf,
                file_name=out_name.replace(".xlsx", ".pdf"),
                mime="application/pdf",
                help="Landscape with 0.5 in margins: 11x17 for the Special Inspections NCR logs "
                     "(too many columns for Letter), US Letter for the Site Inspection logs. "
                     "Shows the open items as the Excel log "
                     "opens, with the same colours and legend. All columns fit the page width; "
                     "longer logs continue onto more pages with the column headers repeated.",
            )

        st.caption(f"NCR log engine {engine.ENGINE_VERSION}")

        # Time Sensitive logs: one-page PDF summary of open items by age band
        if _profile.age_highlight:
            import summary_pdf
            st.subheader("Summary PDF")
            _pdf = summary_pdf.build_summary_pdf(df, _profile, project.strip() or "134 Jane Street")
            st.download_button(
                "📄 Generate summary PDF",
                data=_pdf,
                file_name=out_name.replace(".xlsx", "_Summary.pdf"),
                mime="application/pdf",
                help="One-page summary of open items in each age category, with the project name "
                     "and today's date as the date of distribution.",
            )
    else:
        st.info("Awaiting a CSV upload to begin.")


def _invalidate_captions():
    st.session_state.cap_pdf = None


def _move_photo(group_key, photo, pos_key, k):
    """Move a photo to the position picked for it; the photos in between shift along."""
    ss = st.session_state
    order = ss.cap_order[group_key]
    new = int(ss[pos_key]) - 1
    if photo not in order or not 0 <= new < len(order) or order.index(photo) == new:
        return
    order.remove(photo)
    order.insert(new, photo)
    for position, other in enumerate(order, start=1):
        ss[f"cap_pos_{k}_{other}"] = position
    _invalidate_captions()


def _reset_photo_order(group_key, original, k):
    ss = st.session_state
    ss.cap_order[group_key] = list(original)
    for position, photo in enumerate(original, start=1):
        ss[f"cap_pos_{k}_{photo}"] = position
    ver_key = f"cap_dnd_ver_{k}_{group_key}"
    ss[ver_key] = ss.get(ver_key, 0) + 1     # the drag grid's last move is now out of date
    _invalidate_captions()


# Drag-and-drop photo grid: a small Streamlit component in components/photo_grid (plain
# HTML/JS, no build step). If it's missing or out of date, the app falls back to the
# position dropdowns.
_PHOTO_GRID_DIR = Path(__file__).resolve().parent / "components" / "photo_grid"
_PHOTO_GRID_VERSION = "2026-11-17.2"       # must match PHOTO_GRID_VERSION in its index.html
_photo_grid_func = None
_photo_grid_problem = ""


def _photo_grid_issue() -> str:
    """Why the drag-and-drop grid can't load ("" when it can)."""
    index = _PHOTO_GRID_DIR / "index.html"
    if not _PHOTO_GRID_DIR.is_dir():
        return "the folder components/photo_grid isn't in the app's repo (it goes next to app.py)."
    if not index.exists():
        found = sorted(p.name for p in _PHOTO_GRID_DIR.iterdir() if p.is_file())
        if found:
            return (f"components/photo_grid has {', '.join(found)} but no index.html. "
                    "Rename the file to index.html (the .html extension is needed).")
        return "components/photo_grid/index.html is missing."
    try:
        text = index.read_text(encoding="utf-8")
    except OSError as exc:
        return f"components/photo_grid/index.html couldn't be read ({exc})."
    if f"PHOTO_GRID_VERSION {_PHOTO_GRID_VERSION}" not in text:
        return ("components/photo_grid/index.html doesn't match this app.py. "
                "Upload both from the latest package.")
    return ""


def _photo_grid():
    global _photo_grid_func, _photo_grid_problem
    if _photo_grid_func is None:
        _photo_grid_problem = _photo_grid_issue()
        if _photo_grid_problem:
            _photo_grid_func = False
        else:
            import streamlit.components.v1 as components
            _photo_grid_func = components.declare_component("tt_photo_grid", path=str(_PHOTO_GRID_DIR))
    return _photo_grid_func or None


def _apply_grid_move(value, group_key, k) -> bool:
    """Apply a move sent by the drag grid, if it's new. Returns True when the order changed."""
    ss = st.session_state
    ver_key = f"cap_dnd_ver_{k}_{group_key}"
    order = ss.cap_order[group_key]
    if not isinstance(value, dict) or value.get("version") != ss.get(ver_key, 0):
        return False                        # nothing sent yet, or a move already applied
    try:
        new = [int(x) for x in value.get("order", [])]
    except (TypeError, ValueError):
        return False
    if sorted(new) != sorted(order) or new == order:
        return False
    ss.cap_order[group_key] = new
    for position, photo in enumerate(new, start=1):
        ss[f"cap_pos_{k}_{photo}"] = position
    ss[ver_key] = ss.get(ver_key, 0) + 1
    _invalidate_captions()
    return True


def _data_url(image: bytes | None) -> str:
    import base64
    if not image:
        return ""
    mime = "image/jpeg" if image[:3] == b"\xff\xd8\xff" else "image/png"
    return f"data:{mime};base64," + base64.b64encode(image).decode()


_COPY_WIDGET = """<!DOCTYPE html><html><head><style>
  body { margin:0; font-family: "Source Sans Pro", Arial, sans-serif; }
  .bar { display:flex; gap:8px; flex-wrap:wrap; margin:0 0 8px 0; }
  button { font: 600 14px "Source Sans Pro", Arial, sans-serif; padding:6px 14px; border-radius:8px;
           border:1px solid #c8c8cc; background:#ffffff; color:#262730; cursor:pointer; }
  button.primary { background:#004050; border-color:#004050; color:#ffffff; }
  button:hover { filter:brightness(0.95); }
  #status { font-size:13px; color:#3d7a3d; align-self:center; min-height:1em; }
  .subject { font: 14px Arial, sans-serif; color:#262730; margin:0 0 8px 0; }
  .subject b { color:#262730; }
  #mail { background:#ffffff; color:#000000; border:1px solid #d6d6da; border-radius:6px;
          padding:14px 16px; max-height:__MAXH__px; overflow-y:auto; }
</style></head><body>
<div class="bar">
  <button class="primary" id="copyBody">Copy email</button>
  <button id="copySubject">Copy subject</button>
  <span id="status" role="status"></span>
</div>
<div class="subject"><b>Subject:</b> <span id="subj"></span></div>
<div id="mail"></div>
<script>
const DATA = __DATA__;
document.getElementById("subj").textContent = DATA.subject;
document.getElementById("mail").innerHTML = DATA.html;
const status = document.getElementById("status");
function done(msg) { status.textContent = msg; setTimeout(() => status.textContent = "", 2500); }
function fallbackCopy(html, text) {
  // Select a rendered copy and use the browser's copy command (keeps formatting).
  const box = document.createElement("div");
  box.contentEditable = "true";
  box.style.position = "fixed"; box.style.left = "-9999px";
  if (html) { box.innerHTML = html; } else { box.textContent = text; }
  document.body.appendChild(box);
  const range = document.createRange(); range.selectNodeContents(box);
  const sel = window.getSelection(); sel.removeAllRanges(); sel.addRange(range);
  let ok = false; try { ok = document.execCommand("copy"); } catch (e) {}
  sel.removeAllRanges(); box.remove();
  return ok;
}
async function copy(html, text, label) {
  try {
    if (html && window.ClipboardItem && navigator.clipboard && navigator.clipboard.write) {
      await navigator.clipboard.write([new ClipboardItem({
        "text/html": new Blob([html], {type: "text/html"}),
        "text/plain": new Blob([text], {type: "text/plain"})})]);
      return done(label + " copied \u2713");
    }
    if (!html && navigator.clipboard && navigator.clipboard.writeText) {
      await navigator.clipboard.writeText(text);
      return done(label + " copied \u2713");
    }
  } catch (e) {}
  done(fallbackCopy(html, text) ? label + " copied \u2713"
                                : "Couldn't copy automatically: select the text below and press Ctrl+C");
}
document.getElementById("copyBody").onclick = () => copy(DATA.html, DATA.text, "Email");
document.getElementById("copySubject").onclick = () => copy("", DATA.subject, "Subject");
</script></body></html>"""


def render_ncr_email(report_pdf: bytes, k: str):
    """Non-conformance summary email from the finished report, ready to paste into Outlook."""
    import importlib
    import json
    import streamlit.components.v1 as components
    try:
        import ncr_email as _ne
    except ImportError:
        st.warning("The non-conformance email needs ncr_email.py in the app's repo. "
                   "Upload it together with app.py.")
        return
    if getattr(_ne, "EMAIL_VERSION", None) != _NCR_EMAIL_VERSION:
        _ne = importlib.reload(_ne)
    if getattr(_ne, "EMAIL_VERSION", None) != _NCR_EMAIL_VERSION:
        st.warning("ncr_email.py is out of date. Upload the latest one together with app.py "
                   "and reboot the app.")
        return
    try:
        summary = _ne.extract_summary(report_pdf)
    except Exception as e:  # noqa: BLE001
        st.warning(f"The non-conformance summary couldn't be read from this report: {e}")
        return
    if not summary.items and not summary.observed_flag:
        st.caption("No non-conformance summary was found in this report, so no email was prepared.")
        return

    st.divider()
    field_label(_MAGNIFIER_B64, "Non-conformance summary email",
                tip="Built from the finished report: each non-conformance's subject, status, "
                    "responsible contractor, location, description, recommended action and "
                    "required documentation, plus the corrected items from the Executive Summary. "
                    "Copy email keeps the formatting when pasted into Outlook. Attach the report "
                    "and add recipients in Outlook.")
    n = len(summary.items)
    st.caption(f"{n} non-conformance{'s' if n != 1 else ''} found: "
               f"{', '.join(it.id for it in summary.items) or 'none'}.")

    notes = _ne.check_notes(summary)
    if notes:
        with st.expander(f"Check before sending ({len(notes)})", expanded=True):
            for note in notes:
                st.warning(note)

    defaults = _ne.EmailWording()
    with st.expander("Edit wording"):
        greeting = st.text_input("Greeting", value=defaults.greeting, key=f"em_greet_{k}")
        intro = st.text_area("Opening sentence", value=_ne.default_intro(summary), key=f"em_intro_{k}",
                             height=80)
        closing = st.text_area("Closing", value=defaults.closing, key=f"em_close_{k}", height=80)
        sign_off = st.text_input("Sign-off", value=defaults.sign_off, key=f"em_sign_{k}",
                                 help="Outlook adds your signature below this when you paste.")
        corrected = st.checkbox("List the corrected non-conformances from the Executive Summary",
                                value=bool(summary.corrected_ids), key=f"em_corr_{k}",
                                disabled=not summary.corrected_ids)
    email = _ne.build_email(summary, _ne.EmailWording(greeting=greeting, intro=intro, closing=closing,
                                                      sign_off=sign_off, include_corrected=corrected))

    max_h = 460
    payload = json.dumps({"subject": email.subject, "html": email.html, "text": email.text})
    widget = (_COPY_WIDGET.replace("__MAXH__", str(max_h))
              .replace("__DATA__", payload.replace("</", "<\\/")))
    components.html(widget, height=max_h + 110, scrolling=False)

    st.download_button(
        "✉ Download as Outlook draft (.eml)",
        data=_ne.build_eml(email),
        file_name=f"{(summary.project or 'Report').replace(' ', '_')}_Report_{summary.report_no or ''}"
                  "_NCR_Summary.eml",
        mime="message/rfc822",
        help="Opens as a new, unsent message in Outlook for Windows/Mac with the subject and "
             "body filled in. Add recipients and attach the report. (Outlook on the web can't "
             "open .eml drafts: use Copy email instead.)",
    )


def render_captions():
    """Caption tool: post-processed report PDF → captioned PDF copy."""
    import hashlib
    import importlib
    import caption_engine as _ce
    if getattr(_ce, "ENGINE_VERSION", None) != _CAPTION_ENGINE_VERSION:
        _ce = importlib.reload(_ce)   # Streamlit can keep an old copy in memory after a code update
    from caption_engine import (
        MAX_SIGNATURES, CaptionJob, analyze_pdf, apply_captions, apply_signatures,
        caption_font_for, find_signature_box, format_caption, group_photos, photo_previews,
        reorder_photos,
    )

    ss = st.session_state
    field_label(
        _PAPERCLIP_B64, "Upload site visit report (PDF)",
        tip="Upload the post-processed TT report PDF. Only pages headed \u201cPhotographs:\u201d are "
            "edited; every other page is left as is. You review each photo before export, and "
            "the download is a separate copy, so the original file isn't changed.",
    )
    uploaded = st.file_uploader("Upload site visit report (PDF)", type=["pdf"],
                                label_visibility="collapsed", key="cap_upload")
    if uploaded is None:
        st.info("Awaiting a PDF upload to begin.")
        return

    pdf_bytes = uploaded.getvalue()
    fingerprint = hashlib.sha256(pdf_bytes).hexdigest()
    if ss.get("cap_fingerprint") != fingerprint:
        try:
            report_no, detected, notes = analyze_pdf(pdf_bytes)
        except Exception as e:  # noqa: BLE001
            st.error(f"Could not read the PDF: {e}")
            st.stop()
        ss.cap_fingerprint = fingerprint
        ss.cap_jobs, ss.cap_report_no, ss.cap_notes = detected, report_no, notes
        ss.cap_pdf, ss.cap_warnings = None, []
        ss.cap_groups = group_photos(detected)
        ss.cap_order = {g.key: list(g.jobs) for g in ss.cap_groups}
        ss.cap_order_note = ""
        try:
            ss.cap_previews = photo_previews(pdf_bytes, detected, width=360)
        except Exception:  # noqa: BLE001 - previews are a convenience only
            ss.cap_previews = [None] * len(detected)
    k = fingerprint[:10]          # widget keys are per file, so a new upload starts fresh

    st.subheader("1. Confirm report and observations")
    field_label(_MAGNIFIER_B64, "Report number",
                tip="Detected from \u201cSpecial Inspection Report #\u2026\u201d in the PDF. Change it if needed.")
    report_no = st.text_input("Report number", value=ss.cap_report_no, key=f"cap_report_{k}",
                              label_visibility="collapsed", on_change=_invalidate_captions).strip()

    for note in ss.cap_notes:
        st.warning(note)
    jobs: list[CaptionJob] = ss.cap_jobs
    if not jobs:
        st.error("No photos were found. The report needs embedded photos on pages headed \u201cPhotographs:\u201d.")
        st.stop()

    groups = ss.cap_groups
    st.success(f"Detected {len(jobs)} photo(s) in {len(groups)} observation(s) across "
               f"{len({j.page_index for j in jobs})} photo page(s).")
    if any(j.warning for j in jobs):
        st.warning("Some photos couldn\u2019t be linked to an observation. Check them below before exporting.")
    _grid = _photo_grid()
    if _grid is not None:
        use_drag = st.toggle("Drag-and-drop photo order", value=True, key="cap_use_drag",
                             help="Turn off to reorder with a position dropdown under each photo instead.")
        if not use_drag:
            _grid = None
    if _grid:
        st.caption("Photos are shown in the same grid as the report, numbered from the top left across "
                   "each row. Drag a photo onto another position to reorder it within its observation; "
                   "the other photos shift along. Each photo keeps its own description.")
    else:
        st.caption("Photos are shown in the same grid as the report, numbered from the top left across "
                   "each row. Pick a new position for any photo to reorder it within its observation; "
                   "the other photos shift along. Each photo keeps its own description.")
        if _photo_grid_problem:
            st.info(f"Drag-and-drop reordering is off, so position dropdowns are shown instead: "
                    f"{_photo_grid_problem}")

    options = ["NCR", "GO", "Skip"]
    for g_index, group in enumerate(groups):
        grid_key = f"cap_grid_{k}_{group.key}"
        moved = bool(_grid) and _apply_grid_move(ss.get(grid_key), group.key, k)   # last drag, if any
        order = ss.cap_order[group.key]
        first = jobs[group.jobs[0]]
        default = first.observation_type if first.observation_type in {"NCR", "GO"} else "Skip"
        with st.container(border=True):
            pages = ", ".join(str(p) for p in group.pages)
            st.markdown(f"**{group.title(report_no)}**")
            st.caption(f"{len(group.jobs)} photo{'s' if len(group.jobs) != 1 else ''} \u00b7 "
                       f"page{'s' if len(group.pages) != 1 else ''} {pages}")
            c1, c2, c3 = st.columns([1.35, 0.9, 1.2])
            with c1:
                try:
                    kind = st.segmented_control(
                        "Observation type", options, default=default, key=f"cap_gkind_{k}_{g_index}",
                        on_change=_invalidate_captions,
                    ) or default            # clicking the active button again keeps a selection
                except AttributeError:      # older Streamlit without segmented_control
                    kind = st.radio("Observation type", options, index=options.index(default),
                                    horizontal=True, key=f"cap_gkind_{k}_{g_index}",
                                    on_change=_invalidate_captions)
            with c2:
                obs = st.text_input("Observation #", value=first.observation_number,
                                    key=f"cap_gobs_{k}_{g_index}", help="Numbers only, e.g. 1.",
                                    on_change=_invalidate_captions).strip()
            with c3:
                if order != group.jobs:
                    st.button("Reset photo order", key=f"cap_reset_{k}_{g_index}",
                              on_click=_reset_photo_order, args=(group.key, list(group.jobs), k))
            if first.warning:
                st.warning(first.warning)
            # Drag-and-drop grid (or the position dropdowns if the component isn't available)
            if _grid:
                photos_arg = [{"id": int(photo), "orig": group.jobs.index(photo) + 1,
                               "src": _data_url(ss.cap_previews[photo] if photo < len(ss.cap_previews) else None)}
                              for photo in order]
                value = _grid(photos=photos_arg, columns=group.columns,
                              version=ss.get(f"cap_dnd_ver_{k}_{group.key}", 0), key=grid_key, default=None)
                if not moved and _apply_grid_move(value, group.key, k):
                    st.rerun()              # this Streamlit didn't expose the value early: redraw once
            # One cell per grid slot, in the report's layout: left to right, then down.
            positions = list(range(1, len(order) + 1))
            for row_start in range(0, len(order), group.columns):
                cells = st.columns(group.columns)
                for offset, photo in enumerate(order[row_start:row_start + group.columns]):
                    position = row_start + offset + 1
                    slot_job = jobs[group.jobs[position - 1]]
                    job = jobs[photo]
                    with cells[offset]:
                        pos_key = f"cap_pos_{k}_{photo}"
                        if ss.get(pos_key) != position:
                            ss[pos_key] = position
                        if _grid:
                            moved_note = (f" \u00b7 originally photo {group.jobs.index(photo) + 1}"
                                          if photo != group.jobs[position - 1] else "")
                            st.markdown(f"**Photo {position}**{moved_note}")
                        else:
                            preview = ss.cap_previews[photo] if photo < len(ss.cap_previews) else None
                            if preview:
                                st.image(preview)
                            st.selectbox(
                                "Photo position", positions, key=pos_key,
                                on_change=_move_photo, args=(group.key, photo, pos_key, k),
                                help="Where this photo sits in the observation's grid. Photo 1 is top "
                                     "left, photo 2 top right, photo 3 the left side of row 2, and so on, "
                                     "continuing onto the next page if the photos run over.",
                            )
                        caption = st.text_input("Photo description", value=job.caption,
                                                key=f"cap_text_{k}_{photo}",
                                                help="Keep or edit the description already under the photo.",
                                                on_change=_invalidate_captions).strip()
                        if kind != "Skip" and report_no and obs:
                            try:
                                st.caption(format_caption(report_no, kind, obs, slot_job.photo_number, caption))
                            except ValueError as exc:
                                st.caption(str(exc))
                        else:
                            st.caption("Skipped until the observation type and number are set.")
                        if not _grid and photo != group.jobs[position - 1]:
                            st.caption(f"Originally photo {group.jobs.index(photo) + 1}")
                        job.caption = caption
            for photo in group.jobs:
                jobs[photo].observation_type = None if kind == "Skip" else kind
                jobs[photo].observation_number = obs

    st.subheader("2. Add signatures (optional)")
    if ss.get("cap_sig_fp") != fingerprint:
        ss.cap_sig_fp, ss.cap_sig_box = fingerprint, find_signature_box(pdf_bytes)
    sig_box = ss.cap_sig_box
    field_label(
        _PAPERCLIP_B64, "Signature images (up to 2)",
        tip="Upload PNG or JPG signature images. Each is trimmed, its white or paper background is "
            "removed, and it is scaled to fit inside the \u201cSigned:\u201d box without touching the "
            "Date box. Two signatures are placed side by side.",
    )
    sig_files = st.file_uploader("Signature images (up to 2)", type=["png", "jpg", "jpeg"],
                                 accept_multiple_files=True, label_visibility="collapsed",
                                 key=f"cap_sigs_{k}", on_change=_invalidate_captions) or []
    if sig_box is None:
        st.caption("No \u201cSigned:\u201d box was found in this report, so signatures can\u2019t be added.")
    elif not sig_files:
        st.caption(f"Signature box found on page {sig_box.page_number}. Leave this empty to export unsigned.")
    if len(sig_files) > MAX_SIGNATURES:
        st.error(f"Upload no more than {MAX_SIGNATURES} signature images \u2014 remove "
                 f"{len(sig_files) - MAX_SIGNATURES} to continue.")

    st.subheader("3. Section boxes")
    import section_boxes as _sb
    if ss.get("cap_box_fp") != fingerprint:
        try:
            _doc = __import__("fitz").open(stream=pdf_bytes, filetype="pdf")
            ss.cap_box_plan = _sb.plan_boxes(_doc)
            _doc.close()
        except Exception:  # noqa: BLE001 - boxing is optional; never block captions
            ss.cap_box_plan = ([], [])
        ss.cap_box_fp = fingerprint
    _box_plans, _box_titles = ss.cap_box_plan
    if _box_titles:
        add_boxes = st.checkbox(
            "Add grey boxes to the summary subsections (General Observations, Follow-Up Items, "
            "Action Items and Summary of Observations)",
            value=True, key=f"cap_boxes_{k}", on_change=_invalidate_captions,
            help="Boxes each subheading and its content in the report's table style (#DDDDDD, 0.7 pt). "
                 "Main headings stay unboxed, boxes close and reopen at page breaks, and text inside "
                 "them is inset 1.5 pt so it clears the borders.",
        )
        st.caption("Unboxed subsections found: " + " · ".join(t.rstrip(":") for t in _box_titles))
    else:
        add_boxes = False
        st.caption("Every subsection in this report is already boxed, so nothing will be added.")
    tighten = st.checkbox(
        "Tighten spacing",
        value=True, key=f"cap_tighten_{k}", on_change=_invalidate_captions,
        help="Closes up extra space so the report reads evenly: oversized gaps between items in the "
             "summary sections, and empty space at the bottom (or top) of table cells such as Attendees, "
             "Reference Submittals and the Executive Summary. Location plan cells are trimmed to the "
             "bottom of the plans. When a summary section continues on the next page and the page "
             "before has room above the bottom margin, the next lines move up to fill it, keeping "
             "the normal spacing between list items. Photo pages are never moved, and every changed "
             "page is checked against the original before it is used.",
    )

    st.subheader("4. Generate Post-Processed Report")
    if st.button("Apply captions", type="primary",
                 help="Captions are left-aligned under each photo. If any caption needs a smaller "
                      "font to clear the next photo row, every caption uses that same size."):
        if not report_no:
            st.error("Enter the report number before exporting.")
        elif len(sig_files) > MAX_SIGNATURES:
            pass   # the error above the button already explains this
        else:
            with st.spinner("Applying captions to the photo pages\u2026"):
                orders = {g.key: list(ss.cap_order[g.key]) for g in groups}
                ordered_pdf, export_jobs, ss.cap_order_note = pdf_bytes, jobs, ""
                if any(orders[g.key] != g.jobs for g in groups):
                    ordered_pdf, export_jobs, _order_notes = reorder_photos(pdf_bytes, jobs, orders, groups)
                    ss.cap_order_note = " ".join(_order_notes)
                ss.cap_align_note = ""
                try:                    # headings pushed off the margin by a hidden PlanRadar tag
                    import heading_align as _ha
                    _aligned = _ha.align_headings(ordered_pdf)
                    ordered_pdf, ss.cap_align_note = _aligned.pdf, _aligned.note()
                except Exception:  # noqa: BLE001 - alignment is a clean-up; never block the export
                    pass
                ss.cap_font = caption_font_for(ordered_pdf, export_jobs, report_no)
                ss.cap_stats = {}
                source = ordered_pdf
                ss.cap_box_count = 0
                ss.cap_spacing_notes = []
                _sb_current = hasattr(_sb, "flow_across_pages")
                if not _sb_current and tighten:
                    st.warning("Spacing wasn\u2019t tightened: section_boxes.py in the app\u2019s repo is an "
                               "older version. Replace it with the one from the latest package.")
                if _sb_current and (add_boxes or tighten):
                    _boxed = _sb.apply_section_boxes(ordered_pdf, tighten=tighten, boxes=add_boxes,
                                                     protect_pages={j.page_index for j in jobs})
                    source, ss.cap_box_count = _boxed.pdf, len(_boxed.sections)
                    ss.cap_spacing_notes = _boxed.warnings if tighten else []
                elif add_boxes:
                    try:
                        _boxed = _sb.apply_section_boxes(ordered_pdf)
                    except Exception:
                        _boxed = None
                    if _boxed is None:
                        st.warning("Section borders weren\u2019t added: section_boxes.py in the app\u2019s repo "
                                   "doesn\u2019t match app.py. Replace both with the files from the latest package.")
                        _boxed = type("R", (), {"pdf": ordered_pdf, "sections": []})()
                    source, ss.cap_box_count = _boxed.pdf, len(_boxed.sections)
                ss.cap_pdf, ss.cap_warnings = apply_captions(source, export_jobs, report_no, font=ss.cap_font,
                                                             stats=ss.cap_stats)
                ss.cap_sig_info = None
                if sig_files and sig_box is not None:
                    ss.cap_pdf, sig_warnings, ss.cap_sig_info = apply_signatures(
                        ss.cap_pdf, [f.getvalue() for f in sig_files])
                    ss.cap_warnings = list(ss.cap_warnings) + sig_warnings

    if ss.get("cap_pdf"):
        if ss.cap_warnings:
            with st.expander(f"Review {len(ss.cap_warnings)} export note(s)", expanded=True):
                for w in ss.cap_warnings:
                    st.warning(w)
        else:
            st.success("Captioned PDF is ready. No layout warnings were reported.")
        _stats = ss.get("cap_stats") or {}
        if _stats.get("page_numbers_found"):
            st.caption(f"Page numbers resized to 8 pt: {_stats['page_numbers_resized']} of "
                       f"{_stats['page_numbers_found']} (\u201cPage X of Y\u201d, all {_stats['pages']} pages checked). "
                       f"Caption prefixes are bold. Engine {_ce.ENGINE_VERSION}")
        else:
            st.caption("No \u201cPage X of Y\u201d page numbers were found in this report, so they were left "
                       f"unchanged. Caption prefixes are bold. Engine {_ce.ENGINE_VERSION}")
        if ss.get("cap_order_note"):
            st.caption(ss.cap_order_note)
        if ss.get("cap_align_note"):
            st.caption(ss.cap_align_note)
        if ss.get("cap_box_count"):
            st.caption(f"Grey boxes added to {ss.cap_box_count} subsection(s).")
        _spacing = ss.get("cap_spacing_notes") or []
        if _spacing:
            with st.expander(f"Spacing changes ({len(_spacing)})"):
                for _note in _spacing:
                    st.caption(_note)
        _sig = ss.get("cap_sig_info")
        if _sig and _sig.get("placed"):
            import fitz
            _page = fitz.open(stream=ss.cap_pdf, filetype="pdf")[_sig["page"] - 1]
            _row = fitz.Rect(_sig["area"]); _row.x0 = 20; _row.x1 = (_sig.get("date_cell") or _row)[2] + 8
            _row.y0 -= 6; _row.y1 += 6
            st.image(_page.get_pixmap(clip=_row, matrix=fitz.Matrix(3, 3)).tobytes("png"),
                     caption=f"{_sig['placed']} signature(s) added on page {_sig['page']}")
        _font = ss.get("cap_font")
        if _font is not None and _font.is_arial:
            st.caption(f"Caption font: {_font.label}")
        elif _font is not None:
            st.info(f"Arial wasn't available, so captions use {_font.label}, which has the same letter "
                    "widths and a near-identical look. To use Arial itself, add Arial.ttf to "
                    "assets/fonts in the repo (check TT's font licence first).")
        st.download_button(
            "\u2b07 Download captioned PDF",
            data=ss.cap_pdf,
            file_name=f"{Path(uploaded.name).stem}_captioned.pdf",
            mime="application/pdf",
            type="primary",
        )
        render_ncr_email(ss.cap_pdf, k)


# --- What would you like to do? ---
field_label(_TOOLS_B64, "What would you like to do?", tip=_TOOL_TIPS)
try:
    tool = st.segmented_control("What would you like to do?", options=[TOOL_CAPTIONS, TOOL_NCR],
                                default=None, label_visibility="collapsed", key="tool")
except AttributeError:  # older Streamlit without segmented_control
    tool = st.radio("What would you like to do?", options=[TOOL_CAPTIONS, TOOL_NCR], index=None,
                    horizontal=True, label_visibility="collapsed", key="tool")

if tool == TOOL_CAPTIONS:
    st.markdown('<hr class="tt-divider">', unsafe_allow_html=True)
    render_captions()
elif tool == TOOL_NCR:
    st.markdown('<hr class="tt-divider">', unsafe_allow_html=True)
    render_ncr_log()
else:
    st.info("Choose a tool above to begin.")
