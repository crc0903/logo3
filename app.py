
import streamlit as st
from PIL import Image
import io
from pptx import Presentation
from pptx.util import Inches
import tempfile
import math

st.set_page_config(page_title="Logo Grid Exporter", layout="centered")
st.title("🧱 Logo Grid to PowerPoint Exporter")

st.markdown("Upload logos, set your grid size in inches, and export a .pptx file with logos left-aligned and evenly spaced between their visible edges.")

# Inputs
grid_width_in = st.number_input("Grid width (inches)", min_value=1.0, max_value=20.0, value=6.0)
grid_height_in = st.number_input("Grid height (inches)", min_value=1.0, max_value=20.0, value=3.0)
logos_per_row = st.number_input("Logos per row", min_value=1, max_value=10, value=3)
spacing_in = st.number_input("Space between logos (inches)", min_value=0.0, max_value=2.0, value=0.2)

uploaded_files = st.file_uploader("Upload logo files", type=["png", "jpg", "jpeg"], accept_multiple_files=True)

if uploaded_files:
    files_sorted = sorted(uploaded_files, key=lambda x: x.name.lower())
    images = [(f.name, Image.open(f).convert("RGBA")) for f in files_sorted]

    rows = (len(images) + logos_per_row - 1) // logos_per_row
    cell_height_in = grid_height_in / rows

    # Calculate max logo height in pixels
    max_logo_height_px = int((cell_height_in * 96))

    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    margin_left = Inches(1)
    margin_top = Inches(1)

    for row in range(rows):
        row_images = images[row * logos_per_row:(row + 1) * logos_per_row]

        # Resize all logos in the row to the same max height, preserving aspect ratio
        resized = []
        for name, img in row_images:
            img_copy = img.copy()
            img_copy.thumbnail((9999, max_logo_height_px), Image.LANCZOS)
            resized.append((name, img_copy))

        # Set starting point so logos are left-aligned within margin box
        x = margin_left

        for name, img in resized:
            temp_file = tempfile.NamedTemporaryFile(delete=False, suffix=".png")
            img.save(temp_file.name, format="PNG")

            img_width_in = img.width / 96
            img_height_in = img.height / 96

            top = margin_top + Inches(row * cell_height_in) + (Inches(cell_height_in) - Inches(img_height_in)) / 2

            slide.shapes.add_picture(temp_file.name, x, top, height=Inches(img_height_in))
            x += Inches(img_width_in) + Inches(spacing_in)

    pptx_bytes = io.BytesIO()
    prs.save(pptx_bytes)

    st.download_button(
        label="📥 Download PowerPoint Grid",
        data=pptx_bytes.getvalue(),
        file_name="logo_grid_left_aligned.pptx",
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
    )
