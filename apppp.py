import streamlit as st
from openpyxl import Workbook
import tempfile

st.set_page_config(page_title="Grocery Container Analyzer", layout="centered")

st.title("🛒 Grocery Container Analyzer")
st.write("Upload a kitchen container image and get an approximate grocery refill list.")

# --- Image Upload ---
image = st.file_uploader("Upload container image", type=["jpg", "jpeg", "png"])

# --- Container Inputs ---
st.subheader("Container Details")
num_containers = st.number_input("Number of containers in image", min_value=1, max_value=10, value=4)

container_data = []

for i in range(num_containers):
    with st.expander(f"Container {i+1}"):
        item = st.text_input(f"Item name", key=f"item_{i}")
        capacity = st.number_input("Container capacity (litres)", value=2.0, step=0.1, key=f"cap_{i}")
        filled_pct = st.slider("Approx filled (%)", min_value=0, max_value=100, value=40, key=f"fill_{i}")

        empty_space = round(capacity * (1 - filled_pct / 100), 2)

        container_data.append([
            i + 1,
            item,
            capacity,
            f"{filled_pct}%",
            empty_space
        ])

# --- Generate List ---
if st.button("Generate Grocery List"):
    if not container_data or all(row[1] == "" for row in container_data):
        st.warning("Please enter item names.")
    else:
        st.subheader("📊 Grocery Refill Table")
        st.table(container_data)

        # --- Excel Creation ---
        wb = Workbook()
        ws = wb.active
        ws.title = "Grocery List"

        ws.append(["Container No", "Item", "Capacity (L)", "Filled %", "Empty Space (L)"])
        for row in container_data:
            ws.append(row)

        with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
            wb.save(tmp.name)
            st.download_button(
                label="⬇️ Download Excel",
                data=open(tmp.name, "rb").read(),
                file_name="grocery_list.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

# --- Image Preview ---
if image:
    st.subheader("📷 Uploaded Image")
    st.image(image, use_container_width=True)

st.caption("MVP version – all values are approximate")
