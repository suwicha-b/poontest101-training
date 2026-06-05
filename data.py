import io
import os
import time
import openpyxl
import pandas as pd
from google.oauth2 import service_account
from googleapiclient.discovery import build

SA_KEY = os.environ.get(
    "GOOGLE_SA_KEY",
    "/Users/suwicha.b/Documents/claudetraining-498503-24a5af4f4310.json",
)

FILE_IDS = {
    "master_data": "104SHP2KTX8eOzrnIHy-GaCW22BeYDMtz",
    "order_items": "1kUnpL_bkb0kue1RXvWuIUtoEoE4PV9kn",
    "orders":      "1oeX3j4XgM95PNqBAKDNQygyPMBnNB2nt",
}

CACHE_TTL = 300  # seconds
_cache = {"data": None, "ts": 0}


def _drive_service():
    creds = service_account.Credentials.from_service_account_file(
        SA_KEY, scopes=["https://www.googleapis.com/auth/drive.readonly"]
    )
    return build("drive", "v3", credentials=creds)


def _download_xlsx(svc, file_id):
    content = svc.files().get_media(fileId=file_id).execute()
    return openpyxl.load_workbook(io.BytesIO(content), read_only=True, data_only=True)


def _wb_to_df(wb, sheet_name):
    ws = wb[sheet_name]
    rows = [r for r in ws.iter_rows(values_only=True) if any(c is not None for c in r)]
    if not rows:
        return pd.DataFrame()
    return pd.DataFrame(rows[1:], columns=rows[0])


def _fmt_thb(val):
    return f"฿{val:,.0f}"


def get_dashboard_data():
    now = time.time()
    if _cache["data"] and now - _cache["ts"] < CACHE_TTL:
        return _cache["data"]

    svc = _drive_service()

    wb_master = _download_xlsx(svc, FILE_IDS["master_data"])
    wb_items  = _download_xlsx(svc, FILE_IDS["order_items"])
    wb_orders = _download_xlsx(svc, FILE_IDS["orders"])

    customers = _wb_to_df(wb_master, "Customer")
    staff     = _wb_to_df(wb_master, "Sales staff")
    products  = _wb_to_df(wb_master, "Product")
    items     = _wb_to_df(wb_items,  "Sheet1")
    orders    = _wb_to_df(wb_orders, "Order")

    # normalise types
    orders["Total_Amount"] = pd.to_numeric(orders["Total_Amount"], errors="coerce").fillna(0)
    orders["Order_Date"]   = pd.to_datetime(orders["Order_Date"], errors="coerce")
    items["Item_Total"]    = pd.to_numeric(items["Item_Total"],   errors="coerce").fillna(0)
    items["Quantity"]      = pd.to_numeric(items["Quantity"],     errors="coerce").fillna(0)

    # ── KPI cards ──────────────────────────────────────────────────────────────
    total_revenue  = int(orders["Total_Amount"].sum())
    total_orders   = len(orders)
    avg_order      = int(total_revenue / total_orders) if total_orders else 0
    active_customers = int(orders["Customer_ID"].nunique())

    # ── Monthly revenue trend ──────────────────────────────────────────────────
    orders["month"] = orders["Order_Date"].dt.to_period("M")
    monthly = (
        orders.groupby("month")["Total_Amount"]
        .sum()
        .reset_index()
        .sort_values("month")
    )
    monthly_labels  = [str(m) for m in monthly["month"]]
    monthly_revenue = [int(v) for v in monthly["Total_Amount"]]

    # ── Top customers ──────────────────────────────────────────────────────────
    cust_rev = (
        orders.groupby("Customer_ID")["Total_Amount"]
        .sum()
        .reset_index()
        .merge(customers[["Customer_ID", "Restaurant_Name", "Channel"]], on="Customer_ID", how="left")
        .sort_values("Total_Amount", ascending=False)
        .head(8)
    )
    top_customers = {
        "labels":  cust_rev["Restaurant_Name"].fillna(cust_rev["Customer_ID"]).tolist(),
        "values":  [int(v) for v in cust_rev["Total_Amount"]],
    }

    # ── Best selling products ──────────────────────────────────────────────────
    prod_sales = (
        items.groupby("Product_ID")
        .agg(total_revenue=("Item_Total", "sum"), total_qty=("Quantity", "sum"))
        .reset_index()
        .merge(products[["Product_ID", "Product_Name", "Product_Type"]], on="Product_ID", how="left")
        .sort_values("total_revenue", ascending=False)
        .head(8)
    )
    top_products = {
        "labels":   prod_sales["Product_Name"].fillna(prod_sales["Product_ID"]).tolist(),
        "revenue":  [int(v) for v in prod_sales["total_revenue"]],
        "quantity": [int(v) for v in prod_sales["total_qty"]],
    }

    # ── Top sales staff ────────────────────────────────────────────────────────
    staff_rev = (
        orders.groupby("Staff_ID")["Total_Amount"]
        .sum()
        .reset_index()
        .merge(staff[["Staff_ID", "Staff_Name"]], on="Staff_ID", how="left")
        .sort_values("Total_Amount", ascending=False)
    )
    top_staff = {
        "labels": staff_rev["Staff_Name"].fillna(staff_rev["Staff_ID"]).tolist(),
        "values": [int(v) for v in staff_rev["Total_Amount"]],
    }

    # ── Sales by channel ───────────────────────────────────────────────────────
    channel_rev = (
        orders.merge(customers[["Customer_ID", "Channel"]], on="Customer_ID", how="left")
        .groupby("Channel")["Total_Amount"]
        .sum()
        .reset_index()
        .sort_values("Total_Amount", ascending=False)
    )
    sales_by_channel = {
        "labels": channel_rev["Channel"].fillna("Unknown").tolist(),
        "values": [int(v) for v in channel_rev["Total_Amount"]],
    }

    # ── Sales by restaurant type ───────────────────────────────────────────────
    rtype_orders = (
        orders.merge(customers[["Customer_ID", "RestaurantType"]], on="Customer_ID", how="left")
        .groupby("RestaurantType")
        .size()
        .reset_index(name="count")
        .sort_values("count", ascending=False)
    )
    sales_by_rtype = {
        "labels": rtype_orders["RestaurantType"].fillna("Unknown").tolist(),
        "values": rtype_orders["count"].tolist(),
    }

    # ── Product type revenue split ─────────────────────────────────────────────
    ptype_rev = (
        items.merge(products[["Product_ID", "Product_Type"]], on="Product_ID", how="left")
        .groupby("Product_Type")["Item_Total"]
        .sum()
        .reset_index()
        .sort_values("Item_Total", ascending=False)
    )
    sales_by_ptype = {
        "labels": ptype_rev["Product_Type"].fillna("Other").tolist(),
        "values": [int(v) for v in ptype_rev["Item_Total"]],
    }

    result = {
        "kpi": {
            "total_revenue":    total_revenue,
            "total_orders":     total_orders,
            "avg_order":        avg_order,
            "active_customers": active_customers,
        },
        "monthly_trend":     {"labels": monthly_labels, "values": monthly_revenue},
        "top_customers":     top_customers,
        "top_products":      top_products,
        "top_staff":         top_staff,
        "sales_by_channel":  sales_by_channel,
        "sales_by_rtype":    sales_by_rtype,
        "sales_by_ptype":    sales_by_ptype,
    }

    _cache["data"] = result
    _cache["ts"]   = now
    return result
