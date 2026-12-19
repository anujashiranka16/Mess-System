import io
import sqlite3
from datetime import datetime
from flask import Flask, render_template, request, jsonify, redirect, send_file
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

app = Flask(__name__)

def get_db():
    con = sqlite3.connect("mess.db")
    con.row_factory = sqlite3.Row
    return con

# 1. POS Terminal
@app.route("/")
def home():
    db = get_db()
    items = db.execute("SELECT * FROM items ORDER BY item_name ASC").fetchall()
    row = db.execute("SELECT COALESCE(SUM(total_amount), 0) AS tot FROM transactions WHERE is_settled = 0").fetchone()
    current_total = row["tot"] if row else 0.0
    return render_template("index.html", items=items, current_total=current_total)

# 2. Member Verification Scan
@app.route("/scan", methods=["POST"])
def scan():
    data = request.json or {}
    barcode = data.get("barcode", "").strip()

    db = get_db()
    member = db.execute("SELECT * FROM members WHERE barcode_id = ? OR service_no = ?", (barcode, barcode)).fetchone()

    if not member:
        return jsonify({"success": False, "message": "ID Card Not Found in System!"}), 404

    tally = db.execute("""
        SELECT COALESCE(SUM(total_amount), 0) AS total 
        FROM transactions 
        WHERE member_id = ? AND is_settled = 0
    """, (member["id"],)).fetchone()["total"]

    return jsonify({
        "success": True,
        "member": {
            "id": member["id"],
            "service_no": member["service_no"],
            "name": member["full_name"],
            "month_total": tally
        }
    })

# 3. Checkout Transaction
@app.route("/checkout", methods=["POST"])
def checkout():
    data = request.json or {}
    member_id = data.get("member_id")
    cart = data.get("cart", [])
    pin = data.get("pin", "")

    db = get_db()
    member = db.execute("SELECT * FROM members WHERE id = ?", (member_id,)).fetchone()

    if not member or str(member["pin_code"]) != str(pin):
        return jsonify({"success": False, "message": "PIN is Incorrect!"}), 403

    total = sum(x["price"] * x["qty"] for x in cart)

    cur = db.cursor()
    cur.execute("""
        INSERT INTO transactions (member_id, total_amount, is_settled, billing_cycle) 
        VALUES (?, ?, 0, 'CURRENT')
    """, (member_id, total))
    db.commit()

    return jsonify({"success": True, "message": f"Successfully charged Rs. {total:.2f}"})

# 4. Salary Cutoff Excel Export
@app.route("/admin/close_cycle", methods=["POST"])
def close_cycle():
    db = get_db()
    cycle_name = request.form.get("cycle_name", datetime.now().strftime("Cycle_%Y-%m-15"))
    generated_time = datetime.now().strftime("%d-%b-%Y %I:%M %p")

    query = """
        SELECT 
            m.service_no AS "Service No",
            m.full_name AS "Rank & Name",
            COUNT(t.id) AS "Transactions",
            COALESCE(SUM(t.total_amount), 0) AS "Mess Deduction"
        FROM members m
        LEFT JOIN transactions t ON m.id = t.member_id AND t.is_settled = 0
        GROUP BY m.id
        HAVING "Mess Deduction" > 0
        ORDER BY m.service_no ASC
    """
    df = pd.read_sql_query(query, db)

    db.execute("""
        UPDATE transactions 
        SET is_settled = 1, billing_cycle = ? 
        WHERE is_settled = 0
    """, (cycle_name,))
    db.commit()

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name="Salary_Deductions", startrow=5)
        ws = writer.sheets["Salary_Deductions"]
        ws.views.sheetView[0].showGridLines = True

        navy_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        title_font = Font(name="Calibri", size=14, bold=True, color="1F4E79")
        sub_title_font = Font(name="Calibri", size=11, bold=True)
        bold_font = Font(name="Calibri", size=11, bold=True)
        normal_font = Font(name="Calibri", size=11)

        thin_border = Border(
            left=Side(style='thin', color='D3D3D3'), right=Side(style='thin', color='D3D3D3'),
            top=Side(style='thin', color='D3D3D3'), bottom=Side(style='thin', color='D3D3D3')
        )
        total_border = Border(
            top=Side(style='thin', color='000000'),
            bottom=Side(style='double', color='000000')
        )

        ws.merge_cells("A1:D1")
        ws["A1"] = "GENERAL SIR JOHN KOTELAWALA DEFENCE UNIVERSITY"
        ws["A1"].font = title_font
        ws["A1"].alignment = Alignment(horizontal="center")

        ws.merge_cells("A2:D2")
        ws["A2"] = "OFFICERS' / CADETS' MESS - BAR BILL SALARY DEDUCTION STATEMENT"
        ws["A2"].font = sub_title_font
        ws["A2"].alignment = Alignment(horizontal="center")

        ws["A4"] = f"Billing Cycle: {cycle_name}"
        ws["A4"].font = bold_font
        ws["D4"] = f"Generated: {generated_time}"
        ws["D4"].font = normal_font
        ws["D4"].alignment = Alignment(horizontal="right")

        for col_idx in range(1, 5):
            cell = ws.cell(row=6, column=col_idx)
            cell.fill = navy_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

        row_count = len(df)
        for r in range(7, 7 + row_count):
            ws.cell(row=r, column=1).alignment = Alignment(horizontal="center")
            ws.cell(row=r, column=2).alignment = Alignment(horizontal="left")
            ws.cell(row=r, column=3).alignment = Alignment(horizontal="center")
            amt_cell = ws.cell(row=r, column=4)
            amt_cell.number_format = '"Rs. "#,##0.00'
            amt_cell.alignment = Alignment(horizontal="right")
            
            for c in range(1, 5):
                ws.cell(row=r, column=c).border = thin_border
                ws.cell(row=r, column=c).font = normal_font

        total_row = 7 + row_count
        ws.cell(row=total_row, column=2, value="GRAND TOTAL:").font = bold_font
        ws.cell(row=total_row, column=2).alignment = Alignment(horizontal="right")
        
        ws.cell(row=total_row, column=3, value=f"=SUM(C7:C{total_row-1})").font = bold_font
        ws.cell(row=total_row, column=3).alignment = Alignment(horizontal="center")

        tot_amt_cell = ws.cell(row=total_row, column=4, value=f"=SUM(D7:D{total_row-1})")
        tot_amt_cell.number_format = '"Rs. "#,##0.00'
        tot_amt_cell.font = bold_font
        tot_amt_cell.alignment = Alignment(horizontal="right")

        for c in range(1, 5):
            ws.cell(row=total_row, column=c).border = total_border

        sig_row = total_row + 4
        ws.cell(row=sig_row, column=1, value="...................................")
        ws.cell(row=sig_row + 1, column=1, value="Barman In-Charge").font = bold_font

        ws.cell(row=sig_row, column=2, value="...................................")
        ws.cell(row=sig_row + 1, column=2, value="Mess Secretary / Treasurer").font = bold_font

        ws.cell(row=sig_row, column=4, value="...................................")
        ws.cell(row=sig_row + 1, column=4, value="Accounts / Salary Branch").font = bold_font

        column_widths = {1: 18, 2: 32, 3: 16, 4: 25}
        for col_idx, width in column_widths.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = width

    output.seek(0)
    return send_file(
        output,
        download_name=f"Salary_Deductions_{cycle_name}.xlsx",
        as_attachment=True
    )

# 5. Members Excel Import
@app.route("/admin/upload_members", methods=["POST"])
def upload_members():
    file = request.files.get("members_file")
    if not file or file.filename == "":
        return redirect("/admin")
    
    try:
        df = pd.read_excel(file)
        df.columns = [str(c).strip().lower() for c in df.columns]

        db = get_db()
        for _, row in df.iterrows():
            s_no = str(row.get("service_no", "")).strip()
            b_id = str(row.get("barcode_id", "")).strip()
            name = str(row.get("full_name", "")).strip()
            pin = str(row.get("pin_code", "1234")).strip()
            
            if s_no and b_id and s_no != "nan" and b_id != "nan":
                db.execute("""
                    INSERT INTO members (service_no, barcode_id, full_name, pin_code, photo_file)
                    VALUES (?, ?, ?, ?, 'default.png')
                    ON CONFLICT(service_no) DO UPDATE SET
                        barcode_id=excluded.barcode_id,
                        full_name=excluded.full_name,
                        pin_code=excluded.pin_code
                """, (s_no, b_id, name, pin))
                
        db.commit()
    except Exception as e:
        print(f"Error importing members: {e}")

    return redirect("/admin")

# 6. Admin Panel Display
@app.route("/admin")
def admin_panel():
    db = get_db()
    items = db.execute("SELECT * FROM items ORDER BY item_name ASC").fetchall()
    row = db.execute("SELECT COALESCE(SUM(total_amount), 0) AS tot FROM transactions WHERE is_settled = 0").fetchone()
    current_total = row["tot"] if row else 0.0
    return render_template("admin.html", items=items, current_total=current_total)

# 7. Add Item
@app.route("/admin/add_item", methods=["POST"])
def add_item():
    name = request.form.get("name", "").strip()
    price = float(request.form.get("price", 0))
    db = get_db()
    db.execute("INSERT INTO items (item_name, price) VALUES (?, ?)", (name, price))
    db.commit()
    return redirect("/admin")

# 8. Update Item
@app.route("/admin/update_item/<int:item_id>", methods=["POST"])
def update_item(item_id):
    new_price = float(request.form.get("price", 0))
    db = get_db()
    db.execute("UPDATE items SET price = ? WHERE id = ?", (new_price, item_id))
    db.commit()
    return redirect("/admin")

# 9. Delete Item
@app.route("/admin/delete_item/<int:item_id>")
def delete_item(item_id):
    db = get_db()
    db.execute("DELETE FROM items WHERE id = ?", (item_id,))
    db.commit()
    return redirect("/admin")

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)