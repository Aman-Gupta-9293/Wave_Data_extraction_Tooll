from flask import Flask, request, send_file, jsonify, render_template_string
import requests
import pandas as pd
import io
import time
from datetime import datetime

app = Flask(__name__)

# ================= CONFIG =================

API_TOKEN = "0L1pKgUD8dkmMEp9gbui2wD4vErFAy"
BUSINESS_ID = "QnVzaW5lc3M6MTIzMzgyZDgtYmNmMi00YzMyLThjMWYtMzRhM2E2ZmRmMGUx"
API_URL = "https://gql.waveapps.com/graphql/public"

headers = {
    "Authorization": f"Bearer {API_TOKEN}",
    "Content-Type": "application/json"
}

query = """

query($businessId: ID!, $page: Int!, $pageSize: Int!) {
  business(id: $businessId) {
    id
    invoices(page: $page, pageSize: $pageSize) {
      pageInfo {
        currentPage
        totalPages
        totalCount
      }
      edges {
        node {
          id
          createdAt
          modifiedAt
          pdfUrl
          viewUrl
          status
          title
          subhead
          invoiceNumber
          invoiceDate
          poNumber
          customer {
            id
            name
            # Can add additional customer fields here
          }
          currency {
            code
          }
          dueDate
          amountDue {
            value
            currency {
              symbol
            }
          }
          amountPaid {
            value
            currency {
              symbol
            }
          }
          taxTotal {
            value
            currency {
              symbol
            }
          }
          total {
            value
            currency {
              symbol
            }
          }
          exchangeRate
          footer
          memo
          disableCreditCardPayments
          disableBankPayments
          itemTitle
          unitTitle
          priceTitle
          amountTitle
          hideName
          hideDescription
          hideUnit
          hidePrice
          hideAmount
          items {
            product {
              id
              name
              # Can add additional product fields here
            }
            description
            quantity
            price
            subtotal {
              value
              currency {
                symbol
              }
            }
            total {
              value
              currency {
                symbol
              }
            }
            account {
              id
              name
              subtype {
                name
                value
              }
              # Can add additional account fields here
            }
            taxes {
              amount {
                value
              }
              salesTax {
                id
                name
                # Can add additional sales tax fields here
              }
            }
          }
          lastSentAt
          lastSentVia
          lastViewedAt
        }
      }
    }
  }
}

"""
# ================= FETCH =================

def fetch_invoices(start_date, end_date):

    page = 1
    all_edges = []

    while True:

        variables = {
            "businessId": BUSINESS_ID,
            "page": page,
            "pageSize": 100
        }

        res = requests.post(API_URL,
                            json={"query": query, "variables": variables},
                            headers=headers)

        data = res.json()

        if "errors" in data:
            raise Exception(data["errors"])

        invoices_data = data["data"]["business"]["invoices"]
        edges = invoices_data["edges"]

        if not edges:
            break

        all_edges.extend(edges)

        if page >= invoices_data["pageInfo"]["totalPages"]:
            break

        page += 1
        time.sleep(0.3)

    # Date Filter
    filtered = []
    for edge in all_edges:
        inv = edge["node"]
        date = inv.get("invoiceDate")

        if date and start_date <= date <= end_date:
            filtered.append(edge)

    return filtered


# ================= EXCEL EXPORT =================

def generate_excel(edges):

    flat_data = []

    for edge in edges:
        inv = edge.get("node", {})

        customer = inv.get("customer") or {}
        currency = inv.get("currency") or {}
        amount_due = inv.get("amountDue") or {}
        amount_paid = inv.get("amountPaid") or {}
        tax_total = inv.get("taxTotal") or {}
        total = inv.get("total") or {}

        for item in inv.get("items", []):
            product = item.get("product") or {}
            subtotal = item.get("subtotal") or {}
            item_total = item.get("total") or {}
            account = item.get("account") or {}
            subtype = account.get("subtype") or {}

            taxes = item.get("taxes") or []

            tax_value = ""
            tax_id = ""
            tax_name = ""

            if isinstance(taxes, list) and taxes:
                tax = taxes[0] or {}
                amount = tax.get("amount") or {}
                sales_tax = tax.get("salesTax") or {}

                tax_value = amount.get("value", "")
                tax_id = sales_tax.get("id", "")
                tax_name = sales_tax.get("name", "")

            flat_data.append({
                "Invoice_ID": inv.get("id"),
                "Status": inv.get("status"),
                "Title": inv.get("title"),
                "Subhead": inv.get("subhead"),
                "Invoice_Number": inv.get("invoiceNumber"),
                "Invoice_Date": inv.get("invoiceDate"),
                "PO_Number": inv.get("poNumber"),
                "Due_Date": inv.get("dueDate"),
                "Customer_ID": customer.get("id"),
                "Customer_Name": customer.get("name"),
                "Currency_Code": currency.get("code"),
                "Amount_Due": amount_due.get("value"),
                "Amount_Paid": amount_paid.get("value"),
                "Tax_Total": tax_total.get("value"),
                "Total": total.get("value"),
                "Product_ID": product.get("id"),
                "Product_Name": product.get("name"),
                "Item_Description": item.get("description"),
                "Quantity": item.get("quantity"),
                "Unit_Price": item.get("price"),
                "Item_Subtotal": subtotal.get("value"),
                "Item_Total": item_total.get("value"),
                "Item_Currency": (item_total.get("currency") or {}).get("symbol"),
                "Account_ID": account.get("id"),
                "Account_Name": account.get("name"),
                "Account_Subtype_Name": subtype.get("name"),
                "Account_Subtype_Value": subtype.get("value"),
                "Exchange_Rate": inv.get("exchangeRate"),
                "Footer": inv.get("footer"),
                "Memo": inv.get("memo"),
                "Disable_Credit_Card": inv.get("disableCreditCardPayments"),
                "Taxes": "",
                "Amount": "",
                "Value": tax_value,
                "SalesTax": "",
                "Id": tax_id,
                "Name": tax_name,
            })

    df = pd.DataFrame(flat_data)

    output = io.BytesIO()
    df.to_excel(output, index=False, engine="openpyxl")
    output.seek(0)

    return output

# ================= ROUTES =================

@app.route("/")
def home():
    return render_template_string("""
    <html>
    <head>
        <title>Wave Invoice Exporter</title>
        <style>
            body { font-family: Arial; margin: 50px; }
            input, button { padding: 8px; margin: 5px; }
            button { background: #007bff; color: white; border: none; }
        </style>
    </head>
    <body>
        <h2>Wave Invoice Exporter</h2>

        <form action="/download" method="post">
            <label>Start Date:</label>
            <input type="date" name="start_date" required>

            <label>End Date:</label>
            <input type="date" name="end_date" required>

            <button type="submit">Download Excel</button>
        </form>
    </body>
    </html>
    """)

@app.route("/download", methods=["POST"])
def download():

    start_date = request.form["start_date"]
    end_date = request.form["end_date"]

    edges = fetch_invoices(start_date, end_date)

    if not edges:
        return "No invoices found in selected range."

    file_data = generate_excel(edges)

    filename = f"wave_invoices_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

    return send_file(file_data,
                     as_attachment=True,
                     download_name=filename,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ================= RUN =================

if __name__ == "__main__":
    app.run(debug=True)

