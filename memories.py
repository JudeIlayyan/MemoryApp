# memories.py
from __future__ import annotations
import io
import uuid
import re
from difflib import SequenceMatcher
from datetime import date, datetime
from pathlib import Path
from typing import List, Optional, Tuple

import pandas as pd
from PIL import Image, UnidentifiedImageError
import streamlit as st

# Optional HEIC/HEIF decoding
try:
    import pillow_heif  # type: ignore
    pillow_heif.register_heif_opener()
except Exception:
    pass

APP_TITLE = "Memories – Gentle Photo Helper (with Guessing Game)"
DB_FILE   = Path("memories.xlsx")
IMG_DIR   = Path("photos")
IMG_DIR.mkdir(exist_ok=True)

DB_COLUMNS = ["photo_ID", "file_name", "people_lr", "location", "date", "notes"]
SUPPORTED_UPLOAD_TYPES = {"jpg", "jpeg", "png", "webp", "tif", "tiff", "heic", "heif"}

# ---------------- Utilities ----------------
def _create_empty_db() -> pd.DataFrame:
    df = pd.DataFrame(columns=DB_COLUMNS)
    with pd.ExcelWriter(DB_FILE, engine="openpyxl") as w:
        df.to_excel(w, index=False)
    return df

@st.cache_data(show_spinner=False)
def load_db() -> pd.DataFrame:
    if not DB_FILE.exists():
        return _create_empty_db().copy()
    try:
        df = pd.read_excel(DB_FILE, engine="openpyxl", dtype=str)
    except Exception:
        st.warning("memories.xlsx looked invalid; created a fresh one.")
        return _create_empty_db().copy()

    for col in DB_COLUMNS:
        if col not in df.columns:
            df[col] = ""

    try:
        df["date"] = pd.to_datetime(df["date"], errors="coerce").dt.date
    except Exception:
        pass

    df = df.fillna("")
    return df[DB_COLUMNS].copy()

def save_db(df: pd.DataFrame) -> None:
    df = df[DB_COLUMNS].copy()
    if "date" in df.columns:
        def _d(v):
            if isinstance(v, (datetime, date)):
                return v.isoformat()
            s = str(v).strip()
            return s if s else ""
        df["date"] = df["date"].apply(_d)
    with pd.ExcelWriter(DB_FILE, engine="openpyxl") as w:
        df.to_excel(w, index=False)

def ensure_png_without_exif(image_bytes: bytes, dst_path: Path) -> None:
    with Image.open(io.BytesIO(image_bytes)) as im:
        if im.mode not in ("RGB", "L"):
            im = im.convert("RGB")
        dst_path.parent.mkdir(parents=True, exist_ok=True)
        im.save(dst_path, format="PNG")

def normalize_people_display(raw: str) -> List[str]:
    s = str(raw).strip()
    if not s:
        return []
    s = s.replace(" and ", ";")
    parts = [p.strip() for p in s.replace(",", ";").split(";") if p.strip()]
    return parts

def resolve_image_path_from_cell(cell_value: str) -> Optional[Path]:
    raw = str(cell_value or "").strip()
    if not raw:
        return None
    p = Path(raw)
    if p.is_absolute():
        return p if p.exists() and p.is_file() else None
    if raw.replace("\\", "/").lower().startswith("photos/"):
        p = Path.cwd() / Path(raw)
    else:
        p = Path.cwd() / IMG_DIR / Path(raw)
    return p if p.exists() and p.is_file() else None

def can_open_image(p: Path) -> Tuple[bool, str]:
    try:
        with Image.open(p) as im:
            im.verify()
        return True, ""
    except UnidentifiedImageError:
        return False, "File exists but is not a decodable image."
    except Exception as e:
        return False, f"Error opening image: {e}"

def filter_valid_images_only(df_in: pd.DataFrame) -> pd.DataFrame:
    """Hide rows whose image is missing or unreadable (no warnings shown)."""
    keep = []
    for _, row in df_in.iterrows():
        p = resolve_image_path_from_cell(row["file_name"])
        ok = False
        if p is not None:
            ok, _ = can_open_image(p)
        keep.append(ok)
    return df_in[pd.Series(keep, index=df_in.index)].reset_index(drop=True)

def all_known_people(df: pd.DataFrame) -> List[str]:
    names = set()
    for raw in df["people_lr"]:
        for n in normalize_people_display(raw):
            names.add(n)
    return sorted(names)

def fmt_date(d) -> str:
    if isinstance(d, (date, datetime)):
        return d.strftime("%Y-%m-%d")
    if not d:
        return "—"
    try:
        return pd.to_datetime(d, errors="coerce").date().strftime("%Y-%m-%d")
    except Exception:
        return str(d)

def big_css():
    st.markdown("""
    <style>
      .mem-card {
        border:1px solid #e6e6e6; border-radius:16px; padding:14px; background:#fff;
        box-shadow:0 2px 10px rgba(0,0,0,.04); margin-bottom:18px;
      }
      .mem-chip {
        display:inline-block; padding:6px 10px; border-radius:999px;
        border:1px solid #e5e7eb; background:#f8fafc; margin:3px 6px 0 0;
      }
      .muted { color:#6b7280; }
      .scorebar { height: 12px; border-radius: 8px; background:#eee; overflow:hidden; }
      .scorebar > div { height: 100%; background:#22c55e; }
    </style>
    """, unsafe_allow_html=True)

def memory_card(img_path: Optional[Path], people_lr: str, location: str, notes: str, dte) -> None:
    """Render one memory card; assumes row already validated via filter."""
    st.markdown('<div class="mem-card">', unsafe_allow_html=True)

    if img_path is not None:
        with Image.open(img_path) as im:
            st.image(im, use_container_width=True)
    # (img_path None should not occur after filtering)

    people = normalize_people_display(people_lr)
    if people:
        chips = " ".join([f'<span class="mem-chip">{p}</span>' for p in people])
        st.markdown(f"**People (left → right):** {chips}", unsafe_allow_html=True)
    if str(location).strip():
        st.markdown(f"**Place:** <span class='mem-chip'>{location.strip()}</span>", unsafe_allow_html=True)
    if str(dte).strip():
        st.markdown(f"**Date:** <span class='mem-chip'>{fmt_date(dte)}</span>", unsafe_allow_html=True)
    if str(notes).strip():
        st.markdown(f"<div class='muted'>Note: {notes.strip()}</div>", unsafe_allow_html=True)

    st.markdown('</div>', unsafe_allow_html=True)

# ---------- Guessing Game Helpers ----------
def _norm_text(s: str) -> str:
    s = (s or "").strip().lower()
    s = re.sub(r"[\s_]+", " ", s)
    s = re.sub(r"[^a-z0-9\u0600-\u06FF ]", "", s)
    return s

def _sequence_ratio(a: str, b: str) -> float:
    return SequenceMatcher(None, _norm_text(a), _norm_text(b)).ratio()

def _people_sets(s: str) -> List[str]:
    return [_norm_text(x) for x in normalize_people_display(s)]

def score_date(truth: Optional[date], guess: Optional[date]) -> Tuple[float, str]:
    if truth is None or guess is None:
        return 0.0, "Missing date."
    if truth == guess:
        return 1.0, "Exact date match."
    delta = abs((truth - guess).days)
    if delta <= 3:   return 0.8, f"{delta} day(s) off."
    if delta <= 7:   return 0.6, f"{delta} days off."
    if delta <= 30:  return 0.4, f"{delta} days off (~same month)."
    if delta <= 365: return 0.2, f"{delta} days off (~same year)."
    return 0.0, f"{delta} days off."

def score_location(truth: str, guess: str) -> Tuple[float, str]:
    if not truth and not guess: return 1.0, "No location given; counted as match."
    if not truth or not guess:  return 0.0, "Missing location."
    r = _sequence_ratio(truth, guess)
    if   r >= 0.95: msg = "Exact/near-exact location."
    elif r >= 0.8:  msg = "Very close location."
    elif r >= 0.6:  msg = "Somewhat close."
    else:           msg = "Location far off."
    return float(r), msg

def score_people(truth: str, guess: str) -> Tuple[float, str]:
    tset = set(_people_sets(truth))
    gset = set(_people_sets(guess))
    if not tset and not gset: return 1.0, "No people listed; counted as match."
    if not tset or not gset:  return 0.0, "Missing people."
    inter = len(tset & gset); union = len(tset | gset)
    if union == 0: return 0.0, "No comparable names."
    jacc = inter / union
    tlist = _people_sets(truth); glist = _people_sets(guess)
    same_pos = sum(1 for i, n in enumerate(glist) if i < len(tlist) and n == tlist[i])
    bonus = 0.1 * (same_pos / max(len(tlist), len(glist)))  # up to +0.1
    score = min(1.0, jacc + bonus)
    if   score >= 0.95: msg = "Perfect people match."
    elif score >= 0.8:  msg = "Very close people match."
    elif score >= 0.6:  msg = "Some overlap."
    else:               msg = "People mostly different."
    return score, msg

def overall_score(sd: float, sp: float, sl: float) -> float:
    return sd*0.34 + sp*0.33 + sl*0.33

def add_photo_row(df: pd.DataFrame, uploaded_bytes: bytes, orig_name: str,
                  people_lr: str, location: str, taken_date, notes: str) -> pd.DataFrame:
    stem = Path(orig_name).stem
    safe_stem = "".join(c for c in stem if c.isalnum() or c in ("-", "_")) or f"img_{uuid.uuid4().hex[:8]}"
    out_name = f"{safe_stem}_{uuid.uuid4().hex[:8]}.png"
    out_path = IMG_DIR / out_name
    ensure_png_without_exif(uploaded_bytes, out_path)
    new_row = {
        "photo_ID": uuid.uuid4().hex,
        "file_name": str(Path("photos") / out_name),
        "people_lr": people_lr.strip(),
        "location": location.strip(),
        "date": taken_date if isinstance(taken_date, (date, datetime)) else "",
        "notes": notes.strip()
    }
    df2 = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
    save_db(df2); load_db.clear()
    return df2

def filtered_df(df: pd.DataFrame, q: str, selected_people: List[str], selected_locations: List[str]) -> pd.DataFrame:
    res = df.copy()
    if q:
        ql = q.lower()
        mask = (
            res["people_lr"].str.lower().str.contains(ql, na=False) |
            res["location"].str.lower().str.contains(ql, na=False) |
            res["notes"].str.lower().str.contains(ql, na=False)
        )
        res = res[mask]
    if selected_people:
        def has_any(raw: str) -> bool:
            tokens = [t.lower() for t in normalize_people_display(raw)]
            return any(sp.lower() in tokens for sp in selected_people)
        res = res[res["people_lr"].apply(has_any)]
    if selected_locations:
        res = res[res["location"].isin(selected_locations)]
    return res

# ---------------- App ----------------
st.set_page_config(page_title=APP_TITLE, page_icon="🧠", layout="wide")
big_css()
st.title("🧠 Memories – Gentle Photo Helper")
st.caption("Reads Excel exactly as: `photo_ID, file_name, people_lr, location, date, notes`. Dates are displayed.")

df = load_db()

# Sidebar
with st.sidebar:
    st.header("Find a Memory")
    q = st.text_input("Search text", placeholder="Type a name, place, or note…")
    people = all_known_people(df)
    pick_people = st.multiselect("Filter by person", options=people, default=[])
    locations = sorted([str(x) for x in df["location"].dropna().unique() if str(x).strip()])
    pick_locations = st.multiselect("Filter by place", options=locations, default=[])

    st.divider()
    if st.button("🔎 Validate Excel image paths"):
        missing, invalid = [], []
        for idx, row in df.iterrows():
            p = resolve_image_path_from_cell(row["file_name"])
            if p is None:
                missing.append((idx + 2, row["file_name"]))
            else:
                ok, reason = can_open_image(p)
                if not ok:
                    invalid.append((idx + 2, f"{row['file_name']} → {reason}"))
        if not missing and not invalid:
            st.success("All rows look good ✅")
        else:
            if missing:
                st.error("Missing files (row, file_name):")
                st.code("\n".join(f"{r}: {fn}" for r, fn in missing))
            if invalid:
                st.warning("Files found but unreadable (row, reason):")
                st.code("\n".join(f"{r}: {why}" for r, why in invalid))

    # Optional cleanup (permanently delete broken rows from Excel)
    if st.button("🧹 Remove rows with missing/broken images"):
        keep_idx = []
        for idx, row in df.iterrows():
            p = resolve_image_path_from_cell(row["file_name"])
            ok = False
            if p is not None:
                ok, _ = can_open_image(p)
            if ok:
                keep_idx.append(idx)
        new_df = df.iloc[keep_idx].reset_index(drop=True)
        removed = len(df) - len(new_df)
        save_db(new_df); load_db.clear()
        df = new_df
        st.success(f"Removed {removed} row(s) with missing/broken images.")

tab_browse, tab_upload, tab_slideshow, tab_guess = st.tabs(["🖼️ Browse", "⬆️ Upload", "🎞️ Slideshow", "🧩 Guessing Game"])

# -------- Browse --------
with tab_browse:
    res = filtered_df(df, q, pick_people, pick_locations)
    res = filter_valid_images_only(res)   # HIDE broken/missing rows
    st.markdown(f"**Showing {len(res)} photo(s).**")

    cols = st.columns(3, gap="large")
    for i, row in res.reset_index(drop=True).iterrows():
        img_path = resolve_image_path_from_cell(row["file_name"])
        with cols[i % 3]:
            memory_card(img_path, row["people_lr"], row["location"], row["notes"], row["date"])

    if len(res) == 0:
        st.info("No results. Clear filters or add photos on the **Upload** tab.")

# -------- Upload --------
with tab_upload:
    st.subheader("Add a new photo")
    files = st.file_uploader("Choose image(s)", type=list(SUPPORTED_UPLOAD_TYPES), accept_multiple_files=True)
    with st.form("upload_form", clear_on_submit=False):
        people_lr = st.text_input("People (left → right)", placeholder="e.g., Mariam; Marc")
        location = st.text_input("Place", placeholder="e.g., Amman")
        taken_date = st.date_input("Photo date", value=None, format="YYYY-MM-DD",
                                   min_value=date(1,1,1), max_value=date(9999,12,31))
        notes = st.text_area("Optional note")
        submit = st.form_submit_button("Save")
    if submit:
        if not files:
            st.error("Please select at least one image.")
        else:
            saved = 0
            for f in files:
                ext = Path(f.name).suffix.lower().lstrip(".")
                if ext not in SUPPORTED_UPLOAD_TYPES and ext != "jpg":
                    st.warning(f"Unsupported file: {f.name}")
                    continue
                df = add_photo_row(df, f.read(), f.name, people_lr, location, taken_date, notes)
                saved += 1
            st.success(f"Saved {saved} photo(s).")

# -------- Slideshow --------
with tab_slideshow:
    st.subheader("Slideshow")
    slide_df = filtered_df(df, q, pick_people, pick_locations)
    slide_df = filter_valid_images_only(slide_df)  # HIDE broken/missing rows
    slide_df = slide_df.reset_index(drop=True)
    total = len(slide_df)
    if total == 0:
        st.info("No photos match your filters.")
    else:
        if "slide_idx" not in st.session_state:
            st.session_state.slide_idx = 0
        c1, c2, c3 = st.columns(3)
        with c1:
            if st.button("⏮️ Previous", use_container_width=True):
                st.session_state.slide_idx = (st.session_state.slide_idx - 1) % total
        with c2:
            if st.button("🔄 Shuffle", use_container_width=True):
                import random
                st.session_state.slide_idx = random.randrange(total)
        with c3:
            if st.button("⏭️ Next", use_container_width=True):
                st.session_state.slide_idx = (st.session_state.slide_idx + 1) % total

        row = slide_df.iloc[st.session_state.slide_idx]
        img_path = resolve_image_path_from_cell(row["file_name"])
        st.markdown(f"_Photo {st.session_state.slide_idx + 1} of {total}_")
        with Image.open(img_path) as im:
            st.image(im, use_container_width=True)

        reveal = st.toggle("Reveal details", value=False)
        if reveal:
            ppl = ", ".join(normalize_people_display(row["people_lr"])) or "—"
            plc = row["location"] or "—"
            dtx = fmt_date(row["date"])
            st.markdown(f"**People (L→R):** {ppl}  \n**Place:** {plc}  \n**Date:** {dtx}")

# -------- Guessing Game --------
with tab_guess:
    st.subheader("Guessing Game")
    game_df = filtered_df(df, q, pick_people, pick_locations)
    game_df = filter_valid_images_only(game_df)  # HIDE broken/missing rows
    game_df = game_df.reset_index(drop=True)

    if len(game_df) == 0:
        st.info("No photos to play with. Add or clear filters.")
    else:
        if "game_idx" not in st.session_state:
            st.session_state.game_idx = 0
        gc1, gc2, gc3, gc4 = st.columns(4)
        with gc1:
            if st.button("⏮️ Previous ", use_container_width=True):
                st.session_state.game_idx = (st.session_state.game_idx - 1) % len(game_df)
        with gc2:
            if st.button("🔄 Shuffle ", use_container_width=True):
                import random
                st.session_state.game_idx = random.randrange(len(game_df))
        with gc3:
            if st.button("⏭️ Next ", use_container_width=True):
                st.session_state.game_idx = (st.session_state.game_idx + 1) % len(game_df)
        with gc4:
            st.write(f"Photo {st.session_state.game_idx + 1}/{len(game_df)}")

        row = game_df.iloc[st.session_state.game_idx]
        img_path = resolve_image_path_from_cell(row["file_name"])
        with Image.open(img_path) as im:
            st.image(im, use_container_width=True)

        # Guess form
        with st.form("guess_form", clear_on_submit=False):
            g_people   = st.text_input("Your guess – People (left → right)", placeholder="e.g., Mariam; Marc")
            g_location = st.text_input("Your guess – Place", placeholder="e.g., Amman")
            g_date     = st.date_input("Your guess – Date", value=None, format="YYYY-MM-DD",
                                       min_value=date(1,1,1), max_value=date(9999,12,31))
            submitted = st.form_submit_button("Check my answer ✅")

        if submitted:
            truth_date: Optional[date] = row["date"] if isinstance(row["date"], (date, datetime)) else (
                pd.to_datetime(row["date"], errors="coerce").date()
                if str(row["date"]).strip() else None
            )
            sd, msgd = score_date(truth_date, g_date if isinstance(g_date, (date, datetime)) else None)
            sp, msgp = score_people(row["people_lr"], g_people)
            sl, msgl = score_location(row["location"], g_location)
            total = overall_score(sd, sp, sl)
            pct = int(round(total * 100))

            st.markdown(f"### Your Score: **{pct}%**")
            st.markdown('<div class="scorebar"><div style="width:{}%"></div></div>'.format(pct), unsafe_allow_html=True)
            cA, cB, cC = st.columns(3)
            with cA: st.metric("Date",   f"{int(sd*100)}%", msgd)
            with cB: st.metric("People", f"{int(sp*100)}%", msgp)
            with cC: st.metric("Place",  f"{int(sl*100)}%", msgl)

            with st.expander("Show correct details"):
                ppl = ", ".join(normalize_people_display(row["people_lr"])) or "—"
                plc = row["location"] or "—"
                dtx = fmt_date(truth_date)
                st.markdown(f"**People (L→R):** {ppl}  \n**Place:** {plc}  \n**Date:** {dtx}")
