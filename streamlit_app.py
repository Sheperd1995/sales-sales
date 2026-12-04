import streamlit as st
import pandas as pd
import plotly.express as px

# --- Use your df from the Excel upload ---
# df must have: Store | Actual Sales
# For products, add a second sheet / second upload with: Product | Sales

st.header("Stores by Sales  |  Top 5 Products By Sales")

col_left, col_right = st.columns(2)

# ================= LEFT: STORES BY SALES =================
with col_left:
    st.subheader("Stores by Sales")
    # Top 5 stores by Actual Sales - like in your photo
    df_top5_stores = df.sort_values("Actual Sales", ascending=False).head(5)

    fig_stores = px.bar(
        df_top5_stores,
        x="Store",
        y="Actual Sales",
        text="Actual Sales",
        color_discrete_sequence=["#2196F3"]  # Same blue as photo
    )
    fig_stores.update_traces(
        texttemplate="R %{text:,.1f}K",  # Shows R77.5K style
        textposition="outside"
    )
    # Convert to K for display like photo: R77.5K
    fig_stores.update_layout(
        yaxis_title="",
        xaxis_title="",
        yaxis_tickprefix="R",
        showlegend=False,
        plot_bgcolor="white",
        height=450,
        margin=dict(l=10, r=10, t=10, b=10),
        yaxis=dict(gridcolor="#E0E0E0", tickformat=".0f")
    )
    fig_stores.update_yaxes(ticksuffix="K")
    st.plotly_chart(fig_stores, use_container_width=True)

# ================= RIGHT: TOP 5 PRODUCTS BY SALES =================
with col_right:
    st.subheader("Top 5 Products By Sales")

    # If you have a Products Excel, upload it. If not, use this example:
    # Replace this with your real product data
    df_products = pd.DataFrame({
        "Product": ["Meat Pie", "Outback Lager", "Cloudberry Liqueur", "Creamed Cheese", "Sugar Pie"],
        "Sales": [1800, 3100, 4200, 4700, 13400]
    })
    # Sort so biggest is at bottom like photo
    df_products = df_products.sort_values("Sales", ascending=True)

    fig_products = px.bar(
        df_products,
        x="Sales",
        y="Product",
        orientation="h",
        text="Sales",
        color_discrete_sequence=["#2AA5C4"]  # Same teal-blue as photo
    )
    fig_products.update_traces(
        texttemplate="%{text:.1f}K",
        textposition="outside"
    )
    fig_products.update_layout(
        xaxis_title="",
        yaxis_title="",
        showlegend=False,
        plot_bgcolor="white",
        height=450,
        margin=dict(l=10, r=10, t=10, b=10),
        xaxis=dict(gridcolor="white", tickformat=".0f")
    )
    st.plotly_chart(fig_products, use_container_width=True)
