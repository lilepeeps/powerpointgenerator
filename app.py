import io
from typing import Dict, List, Tuple

import streamlit as st
from pptx import Presentation
from pptx.shapes.base import BaseShape
from pptx.shapes.group import GroupShape
from pptx.shapes.autoshape import Shape

# ----------------------------
# Helpers
# ----------------------------

def _iter_shapes(shape: BaseShape):
    """Yield shapes recursively, including within groups and tables."""
    # Grouped shapes
    if isinstance(shape, GroupShape):
        for shp in shape.shapes:
            yield from _iter_shapes(shp)
        return

    # Tables — iterate cells as pseudo-shapes with text
    if isinstance(shape, Shape) and shape.has_table:
        table = shape.table
        for row in table.rows:
            for cell in row.cells:
                # Cell has text_frame
                if cell.text_frame is not None:
                    yield cell
        return

    # Regular shapes with text frames
    if isinstance(shape, Shape) and shape.has_text_frame:
        yield shape


def iter_all_text_shapes(prs: Presentation):
    """Iterate over all shapes (including nested) that can contain text."""
    for slide_idx, slide in enumerate(prs.slides, start=1):
        for shape in slide.shapes:
            for txt_shape in _iter_shapes(shape):
                yield slide_idx, txt_shape


def collect_unique_texts(prs: Presentation) -> List[Tuple[int, str]]:
    """Return a list of (count, text) pairs for all unique non-empty texts."""
    from collections import Counter

    texts: List[str] = []
    for _, shp in iter_all_text_shapes(prs):
        # Use the combined text of the text_frame
        try:
            txt = shp.text_frame.text if hasattr(shp, "text_frame") else shp.text
        except Exception:
            txt = ""
        if txt is None:
            continue
        txt = txt.strip()
        if txt:
            texts.append(txt)

    counter = Counter(texts)
    # Sort by frequency desc then alphabetically
    return sorted([(cnt, txt) for txt, cnt in counter.items()], key=lambda x: (-x[0], x[1].lower()))


def apply_replacements(prs: Presentation, mapping: Dict[str, str]) -> int:
    """
    Apply EXACT-TEXT replacements (case-sensitive) on text frames.
    Only replaces when the entire text frame's text matches the key.
    Returns the number of replacements performed.
    """
    replaced = 0
    for _, shp in iter_all_text_shapes(prs):
        try:
            # Unified access for shape or table cell
            tf = shp.text_frame if hasattr(shp, "text_frame") else shp.text_frame
            current = tf.text
        except Exception:
            continue

        if current in mapping and mapping[current] != current:
            tf.text = mapping[current]
            replaced += 1
    return replaced


# ----------------------------
# Streamlit UI
# ----------------------------

st.set_page_config(page_title="PowerPoint Title Replacer", page_icon="📊")

st.title("📊 PowerPoint Title Replacer")
st.write(
    "Upload a **PowerPoint template (.pptx)**, review the text found in the file, "
    "and provide replacements for titles or full-text placeholders. This tool performs "
    "**exact matches** on a shape's *entire* text (great for titles and placeholders)."
)

with st.expander("Usage tips", expanded=False):
    st.markdown(
        """
        - This app replaces shapes (or table cells) whose **entire text** matches an *Original Text* entry.
        - For titles/placeholders, keep the template's title text unique (e.g., `Title 1`, `Subtitle`, `Section Name`).
        - If you need partial/substring replacements across mixed runs (e.g., inside paragraphs), consider preparing your
          template so the text to replace lives in its own shape.
        - Grouped shapes and tables are supported.
        """
    )

uploaded = st.file_uploader("Upload a .pptx template", type=["pptx"], accept_multiple_files=False)

if uploaded:
    data = uploaded.read()
    prs = Presentation(io.BytesIO(data))

    st.subheader("1) Text detected in your deck")
    uniq = collect_unique_texts(prs)

    if not uniq:
        st.info("No text detected. Check your template.")
    else:
        st.caption("Top items appear first. The *Count* column shows how many times each text appears.")
        import pandas as pd

        df = pd.DataFrame(uniq, columns=["Count", "Original Text"])
        df["Replace With"] = df["Original Text"]

        edited_df = st.data_editor(
            df,
            use_container_width=True,
            num_rows="fixed",
            hide_index=True,
            column_config={
                "Count": st.column_config.NumberColumn(disabled=True),
                "Original Text": st.column_config.TextColumn(disabled=True),
                "Replace With": st.column_config.TextColumn(help="Enter the new text for each title/placeholder."),
            },
        )

        st.subheader("2) Apply replacements")
        col_a, col_b = st.columns([1, 1])
        with col_a:
            only_changed = st.checkbox(
                "Replace only rows where the text changed",
                value=True,
                help="When checked, rows where 'Replace With' equals 'Original Text' are ignored.",
            )
        with col_b:
            deck_name = st.text_input("Output file name", value="customized_template.pptx")

        if st.button("🔁 Replace text and download"):
            # Build mapping
            mapping: Dict[str, str] = {}
            for _, row in edited_df.iterrows():
                orig = str(row["Original Text"]) if row["Original Text"] is not None else ""
                repl = str(row["Replace With"]) if row["Replace With"] is not None else ""
                if not orig:
                    continue
                if only_changed and repl == orig:
                    continue
                mapping[orig] = repl

            if not mapping:
                st.warning("No changes to apply. Update 'Replace With' or uncheck the filter.")
            else:
                # Work on a fresh Presentation object
                prs2 = Presentation(io.BytesIO(data))
                changes = apply_replacements(prs2, mapping)

                out = io.BytesIO()
                prs2.save(out)
                out.seek(0)

                st.success(f"Done! Replaced {changes} text item(s).")
                st.download_button(
                    label="⬇️ Download customized PowerPoint",
                    data=out,
                    file_name=deck_name if deck_name.endswith(".pptx") else f"{deck_name}.pptx",
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                )

else:
    st.info("Upload a PowerPoint file to get started.")

st.divider()
st.caption(
    "Built with Streamlit and python-pptx. Exact-match replacements on full text frames—ideal for titles and placeholders."
)
