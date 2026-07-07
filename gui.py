"""
Streamlit GUI — Professional engineering dashboard for mast configurator.

Layout:
  Left  : Customer Input
  Right : Historical Match
  Bottom: Generated BOM
  Bottom Right: Cost Summary
"""

from __future__ import annotations

from pathlib import Path

import pandas as pd
import streamlit as st

from configurator import MastConfigurator
from database import ensure_database
from models import CustomerInput

# Page configuration
st.set_page_config(
    page_title="Telescopic Pneumatic Mast Configurator",
    page_icon="📡",
    layout="wide",
    initial_sidebar_state="expanded",
)

CUSTOM_CSS = """
<style>
    .main-header {
        font-size: 1.6rem;
        font-weight: 700;
        color: #1F4E79;
        margin-bottom: 0.25rem;
    }
    .sub-header {
        color: #555;
        font-size: 0.95rem;
        margin-bottom: 1.5rem;
    }
    .metric-card {
        background: #f0f4f8;
        border-radius: 8px;
        padding: 12px 16px;
        border-left: 4px solid #1F4E79;
    }
    .match-score {
        font-size: 1.4rem;
        font-weight: bold;
        color: #2e7d32;
    }
    div[data-testid="stSidebar"] {
        background-color: #f8f9fa;
    }
</style>
"""


@st.cache_resource
def get_configurator() -> MastConfigurator:
    """Initialize configurator once (cached across reruns)."""
    db = ensure_database()
    return MastConfigurator(db)


def init_session_state() -> None:
    defaults = {
        "result": None,
        "excel_path": None,
        "tech_pdf_path": None,
        "quote_pdf_path": None,
    }
    for key, val in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = val


def render_sidebar() -> None:
    with st.sidebar:
        st.markdown("### ⚙️ System")
        configurator = get_configurator()
        count = configurator.db.count_historical_designs()
        st.metric("Historical Designs", count)
        st.metric("Tube Sizes", len(configurator.db.get_tube_progression()))

        if st.button("🔄 Reload Master Data", use_container_width=True):
            configurator.reload_master_data()
            st.cache_resource.clear()
            st.success("Master data reloaded from Excel files.")
            st.rerun()

        st.markdown("---")
        st.markdown("**Engineering Rules** (from master)")
        try:
            st.text(f"Top Space Default: {configurator.db.get_rule('top_space_default')} mm")
            st.text(f"GC+LC ≤120 OD: ×{configurator.db.get_rule('gc_lc_multiplier_small_od')}")
            st.text(f"GC+LC >120 OD: ×{configurator.db.get_rule('gc_lc_multiplier_large_od')}")
            st.text(f"Export GC+LC: ×{configurator.db.get_rule('gc_lc_export_multiplier')}")
        except KeyError:
            st.warning("Run seed_data.py to populate master tables.")


def render_customer_input() -> tuple[CustomerInput, str]:
    st.markdown("#### 📋 Customer Requirements")
    customer_name = st.text_input("Customer Name", value="Valued Customer")

    c1, c2 = st.columns(2)
    with c1:
        eh = st.number_input("Erected Height (mm)", min_value=500, max_value=50000, value=6000, step=50,
                             help="Enter erected height in mm (e.g. 20000 = 20 m)")
        rh = st.number_input("Retracted Height (mm)", min_value=300, max_value=15000, value=1800, step=50)
        head_load = st.number_input("Head Load (kg)", min_value=1.0, max_value=2000.0, value=50.0, step=1.0)
    with c2:
        wind_area = st.number_input("Wind Area (sq.m)", min_value=0.1, max_value=20.0, value=2.5, step=0.1)
        wind_speed = st.number_input("Wind Speed (km/h)", min_value=50, max_value=250, value=150, step=10)
        guyed_u = st.selectbox("Guyed / Unguyed", ["Guyed", "Unguyed"])
        mount_type = st.selectbox("Mount Type", ["Ground", "Vehicle", "Trailer"])

    mast_type = st.selectbox(
        "Mast Type",
        [
            "Standard Pneumatic",
            "Heavy Duty",
            "Export Mast",
            "Vehicle Mount",
            "Ground Mount",
            "Communication",
        ],
    )

    with st.expander("Additional Accessories (optional — charge only when selected)"):
        add_acc_selection: dict[str, float] = {}
        configurator = get_configurator()
        for acc in configurator.db.get_additional_accessories():
            name = str(acc["accessory_name"])
            rate = float(acc["unit_rate"])
            include = st.checkbox(f"{name} (₹{rate:,.0f})", value=False, key=f"add_acc_{name}")
            if include:
                add_acc_selection[name] = 1.0

    customer = CustomerInput(
        erected_height=float(eh),
        retracted_height=float(rh),
        head_load=float(head_load),
        wind_area=float(wind_area),
        wind_speed=float(wind_speed),
        guyed_unguyed=guyed_u,
        ground_vehicle=mount_type,
        mast_type=mast_type,
        additional_accessories=add_acc_selection,
    )
    return customer, customer_name


def render_historical_match(result) -> None:
    st.markdown("#### 🔍 Historical Design Match")
    if result is None:
        st.info("Click **Generate Design** to find the best historical match.")
        return

    h = result.historical_match
    st.markdown(f'<p class="match-score">Match Score: {h.match_score:.1f}</p>', unsafe_allow_html=True)

    m1, m2, m3 = st.columns(3)
    m1.metric("Design ID", h.id)
    m2.metric("Sections", h.sections)
    m3.metric("Historical Price", f"₹{h.historical_price:,.0f}")

    st.markdown("**Matched Design Details**")
    match_data = {
        "Parameter": [
            "Type", "Pipe Range", "Top Space", "Base Plate",
            "Erected Height", "Retracted Height", "Head Load", "Mast Details",
        ],
        "Historical Value": [
            h.type, h.pipe_range, f"{h.top_space} mm", f"{h.base_plate} mm",
            f"{h.erected_height} mm", f"{h.retracted_height} mm",
            f"{h.head_load} kg", h.mast_details,
        ],
        "Calculated Value": [
            result.design.pipe_range,
            result.design.pipe_range,
            f"{result.design.top_space} mm",
            f"{result.design.base_plate} mm",
            f"{result.design.erected_height} mm",
            f"{result.design.retracted_height} mm",
            f"{result.customer_input.head_load} kg",
            f"{result.design.sections}-section sequence",
        ],
    }
    st.dataframe(pd.DataFrame(match_data), use_container_width=True, hide_index=True)

    st.markdown("**Tube Sequence**")
    d = result.design
    if d.top_section_od:
        st.markdown(f"**Top Section (Head Load):** {d.top_section_od} mm")
    st.code(" -> ".join(str(od) for od in d.pipe_sequence), language=None)

    with st.expander("Design Calculation Formulas", expanded=True):
        render_formula_table(result.design_formulas)


def render_formula_table(steps) -> None:
    """Render calculation steps as a formula table."""
    if not steps:
        st.info("No formula trace available.")
        return
    rows = [
        {
            "Parameter": s.parameter,
            "Formula": s.formula,
            "Substitution": s.substitution,
            "Result": s.result,
            "Source": s.source,
        }
        for s in steps
    ]
    st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)


def render_bom(result) -> None:
    st.markdown("#### 📦 Generated Bill of Materials")
    if result is None:
        st.info("Generate design first to view BOM.")
        return

    rows = [
        {
            "Category": item.category,
            "Component": item.component,
            "Specification": item.specification,
            "Qty": item.quantity,
            "Unit": item.unit,
            "Rate": item.unit_rate,
            "Amount": item.amount,
        }
        for item in result.bom
    ]
    df = pd.DataFrame(rows)
    st.dataframe(df, use_container_width=True, hide_index=True)
    st.caption(f"Total line items: {len(result.bom)}")


def render_cost_summary(result) -> None:
    st.markdown("#### 💰 Cost Summary")
    if result is None:
        st.info("Generate design first to view costing.")
        return

    c = result.cost
    items = [
        ("Material Cost", c.material_cost),
        ("Basic Accessory Cost", c.accessory_cost),
        ("Additional Accessory Cost", c.additional_accessory_cost),
        ("Packing", c.packing_cost),
        ("Production", c.production_cost),
        ("Finishing", c.finishing_cost),
        ("Freight", c.freight_cost),
        ("Subtotal", c.subtotal),
        (f"Margin ({c.margin_pct}%)", c.margin_amount),
        (f"GST ({c.gst_pct}%)", c.gst_amount),
    ]
    for label, amount in items:
        st.markdown(f"**{label}:** ₹{amount:,.2f}")

    st.markdown("---")
    st.markdown(f"### Final Price: ₹{c.final_selling_price:,.2f}")

    with st.expander("Cost Calculation Formulas", expanded=True):
        render_formula_table(result.cost_formulas)


def render_technical_spec(result) -> None:
    """Render client-format technical specification preview."""
    st.markdown("#### 📋 Technical Specification")
    if result is None:
        st.info("Generate design first to view technical specification.")
        return

    spec = result.technical_spec
    st.markdown(
        f'<p style="text-align:center;font-weight:bold;font-size:1.2rem;">'
        f'{spec.get("title", "Technical Specification")}</p>',
        unsafe_allow_html=True,
    )
    st.markdown(
        f'<p style="text-align:center;font-weight:bold;">{spec.get("mast_title", "")}</p>',
        unsafe_allow_html=True,
    )
    st.markdown(
        f'<p style="text-align:center;font-weight:bold;">Model No.: {spec.get("model_no", "")}</p>',
        unsafe_allow_html=True,
    )

    params = spec.get("parameters", [])
    if params:
        rows = [
            {
                "S.No": p.get("sno"),
                "Parameter": p.get("parameter"),
                "Specification": p.get("specification"),
            }
            for p in params
        ]
        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

    col1, col2 = st.columns(2)
    with col1:
        st.markdown("**Deliverables**")
        for item in spec.get("deliverables", []):
            st.markdown(f"• {item}")
    with col2:
        st.markdown("**Packing**")
        for item in spec.get("packing", []):
            st.markdown(f"• {item}")


def main() -> None:
    st.markdown(CUSTOM_CSS, unsafe_allow_html=True)
    st.markdown('<p class="main-header">Telescopic Pneumatic Mast Design & BOM Automation</p>', unsafe_allow_html=True)
    st.markdown('<p class="sub-header">Engineering Configurator — Design · BOM · Costing · Quotation</p>', unsafe_allow_html=True)

    init_session_state()
    render_sidebar()
    configurator = get_configurator()

    # Action buttons
    btn_col1, btn_col2, btn_col3, btn_col4, btn_col5 = st.columns(5)
    with btn_col1:
        gen_design = st.button("🔧 Generate Design", type="primary", use_container_width=True)
    with btn_col2:
        gen_bom = st.button("📦 Generate BOM", use_container_width=True)
    with btn_col3:
        gen_excel = st.button("📊 Generate Excel", use_container_width=True)
    with btn_col4:
        gen_tech_pdf = st.button("📄 Tech Spec PDF", use_container_width=True)
    with btn_col5:
        gen_quote_pdf = st.button("💼 Quotation PDF", use_container_width=True)

    st.markdown("---")

    # Main layout: left input, right match
    left_col, right_col = st.columns([1, 1])
    with left_col:
        customer, customer_name = render_customer_input()
    with right_col:
        render_historical_match(st.session_state.result)

    st.markdown("---")

    # Bottom: BOM and cost
    bom_col, cost_col = st.columns([2, 1])
    with bom_col:
        render_bom(st.session_state.result)
    with cost_col:
        render_cost_summary(st.session_state.result)

    st.markdown("---")

    # Full calculator section
    if st.session_state.result is not None:
        calc_tab1, calc_tab2, calc_tab3 = st.tabs(
            ["Design Calculator", "Cost Calculator", "Technical Specification"]
        )
        with calc_tab1:
            st.markdown("#### Design Calculator — Formula Breakdown")
            render_formula_table(st.session_state.result.design_formulas)
        with calc_tab2:
            st.markdown("#### Cost Calculator — Formula Breakdown")
            st.caption(
                "Packing, Production, Finishing, Freight rates from **packing_master**. "
                "Margin and GST from **engineering_rules**."
            )
            render_formula_table(st.session_state.result.cost_formulas)
        with calc_tab3:
            render_technical_spec(st.session_state.result)

    # Button handlers
    if gen_design or gen_bom:
        try:
            with st.spinner("Running engineering calculations..."):
                result = configurator.run_full_engineering(customer, customer_name)
                st.session_state.result = result
            st.success("Design generated successfully!")
            st.rerun()
        except Exception as exc:
            st.error(f"Design error: {exc}")

    if gen_excel:
        if st.session_state.result is None:
            st.warning("Generate design first.")
        else:
            try:
                path = configurator.generate_excel(st.session_state.result)
                st.session_state.excel_path = path
                st.success(f"Excel saved: {path}")
                with open(path, "rb") as f:
                    st.download_button(
                        "⬇️ Download Excel",
                        f.read(),
                        file_name=path.name,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
            except Exception as exc:
                st.error(f"Excel error: {exc}")

    if gen_tech_pdf:
        if st.session_state.result is None:
            st.warning("Generate design first.")
        else:
            try:
                path = configurator.generate_technical_spec_pdf(st.session_state.result)
                st.session_state.tech_pdf_path = path
                st.success(f"Tech Spec PDF: {path}")
                with open(path, "rb") as f:
                    st.download_button("⬇️ Download Tech Spec", f.read(), file_name=path.name)
            except Exception as exc:
                st.error(f"PDF error: {exc}")

    if gen_quote_pdf:
        if st.session_state.result is None:
            st.warning("Generate design first.")
        else:
            try:
                path = configurator.generate_quotation_pdf(st.session_state.result)
                st.session_state.quote_pdf_path = path
                st.success(f"Quotation PDF: {path}")
                with open(path, "rb") as f:
                    st.download_button("⬇️ Download Quotation", f.read(), file_name=path.name)
            except Exception as exc:
                st.error(f"PDF error: {exc}")


if __name__ == "__main__":
    main()
