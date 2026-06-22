from flask import Flask, render_template, request, send_file, redirect, url_for, flash
import os
import re
import sqlite3
from openpyxl import Workbook
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.lib.pagesizes import A4

app = Flask(__name__)
app.secret_key = "tally-lite-secret-key"

if not os.path.exists("database.db"):
    import init_db

def get_db():
    conn = sqlite3.connect("database.db")
    conn.row_factory = sqlite3.Row
    return conn

def fmt(val):
    """Format number to 2 decimal places, avoiding float issues"""
    try:
        return round(float(val or 0), 2)
    except:
        return 0.0

def fmt_inr(val):
    """Format number in Indian currency style: ₹X,XX,XXX.XX"""
    try:
        val = round(float(val or 0), 2)
        is_neg = val < 0
        val = abs(val)
        s = f"{val:.2f}"
        integer_part, decimal_part = s.split('.')
        # Indian number system grouping
        if len(integer_part) > 3:
            last3 = integer_part[-3:]
            rest = integer_part[:-3]
            groups = []
            while len(rest) > 2:
                groups.append(rest[-2:])
                rest = rest[:-2]
            if rest:
                groups.append(rest)
            groups.reverse()
            integer_part = ','.join(groups) + ',' + last3
        result = f"₹{integer_part}.{decimal_part}"
        return f"-{result}" if is_neg else result
    except:
        return "₹0.00"

def validate_gstin(gstin):
    """Validate GSTIN format: 15 chars, specific pattern"""
    if not gstin or gstin.strip() == '' or gstin.upper() == 'GSTIN HERE':
        return True  # Optional field - empty is okay
    pattern = r'^[0-9]{2}[A-Z]{5}[0-9]{4}[A-Z]{1}[1-9A-Z]{1}Z[0-9A-Z]{1}$'
    return bool(re.match(pattern, gstin.upper().strip()))

def validate_hsn(hsn):
    """Validate HSN code: 4-8 digits only"""
    if not hsn or hsn.strip() == '':
        return True  # Optional
    return bool(re.match(r'^\d{4,8}$', hsn.strip()))

# Register template filter
@app.template_filter('inr')
def inr_filter(val):
    return fmt_inr(val)

@app.template_filter('f2')
def f2_filter(val):
    return f"{fmt(val):.2f}"


# HOME
@app.route('/')
def index():
    db = get_db()

    products = db.execute("SELECT * FROM products").fetchall()
    total_products = db.execute("SELECT COUNT(*) FROM products").fetchone()[0]
    low_stock = db.execute("SELECT COUNT(*) FROM products WHERE quantity <= 5").fetchone()[0]

    today_sales = db.execute("""
        SELECT SUM(total) FROM sales WHERE invoice_date = date('now')
    """).fetchone()[0] or 0

    today_purchase = db.execute("""
        SELECT SUM(total) FROM purchases WHERE purchase_date = date('now')
    """).fetchone()[0] or 0

    gst = db.execute("SELECT SUM(cgst), SUM(sgst) FROM sales_items").fetchone()
    gst_payable = fmt((gst[0] or 0) + (gst[1] or 0))

    low_stock_items = db.execute(
        "SELECT name, quantity FROM products WHERE quantity <= 5"
    ).fetchall()

    db.close()

    return render_template("index.html",
        products=products,
        total_products=total_products,
        low_stock=low_stock,
        low_stock_items=low_stock_items,
        today_sales=fmt(today_sales),
        today_purchase=fmt(today_purchase),
        gst_payable=gst_payable,
        fmt_inr=fmt_inr
    )


# SETTINGS
@app.route('/settings', methods=['GET', 'POST'])
def settings():
    db = get_db()
    cursor = db.cursor()

    if request.method == 'POST':
        try:
            cgst = float(request.form['cgst'])
            sgst = float(request.form['sgst'])
            if cgst < 0 or sgst < 0 or cgst > 50 or sgst > 50:
                flash("❌ GST rates must be between 0% and 50%", "error")
            else:
                total = cgst + sgst
                cursor.execute("""
                    UPDATE settings SET cgst_rate=?, sgst_rate=?, default_gst=? WHERE id=1
                """, (cgst, sgst, total))
                db.commit()
                flash("✅ GST Settings Updated Successfully!", "success")
        except ValueError:
            flash("❌ Invalid GST values entered", "error")

    settings_row = cursor.execute("SELECT * FROM settings WHERE id=1").fetchone()
    db.close()
    return render_template("settings.html", settings=settings_row)


# PURCHASE
@app.route('/purchase', methods=['GET', 'POST'])
def purchase():
    db = get_db()
    cursor = db.cursor()

    if request.method == 'POST':
        invoice_no = request.form['invoice_no'].strip()
        purchase_date = request.form['purchase_date']
        party_id = request.form['party_id']
        name = request.form['name'].strip()
        qty = int(request.form['qty'])
        price = float(request.form['price'])
        gst_rate = float(request.form['gst_rate'])
        hsn = request.form.get('hsn_code', '').strip()

        # Validations
        errors = []
        if not invoice_no:
            errors.append("Invoice number required")
        if qty <= 0:
            errors.append("Quantity must be positive")
        if price <= 0:
            errors.append("Price must be positive")
        if not validate_hsn(hsn):
            errors.append(f"Invalid HSN Code '{hsn}' — must be 4-8 digits only")

        if errors:
            parties = cursor.execute("SELECT * FROM parties").fetchall()
            db.close()
            return render_template("purchase.html", parties=parties, errors=errors,
                                   form=request.form)

        party = cursor.execute("SELECT * FROM parties WHERE id=?", (party_id,)).fetchone()
        if not party:
            db.close()
            flash("❌ Invalid supplier selected", "error")
            return redirect('/purchase')

        supplier = party['name']
        gstin = party['gstin']

        # Check if product exists
        product = cursor.execute("SELECT * FROM products WHERE name=?", (name,)).fetchone()

        if product:
            product_id = product['id']
            new_stock = product['quantity'] + qty
            cursor.execute("""
                UPDATE products SET quantity=?, price=?, gst_rate=?, hsn_code=? WHERE id=?
            """, (new_stock, price, gst_rate, hsn, product_id))
        else:
            cursor.execute("""
                INSERT INTO products (name, price, quantity, gst_rate, hsn_code)
                VALUES (?, ?, ?, ?, ?)
            """, (name, price, qty, gst_rate, hsn))
            product_id = cursor.lastrowid

        # GST Calculation
        taxable = round(price * qty, 2)
        gst_amt = round(taxable * (gst_rate / 100), 2)
        cgst = round(gst_amt / 2, 2)
        sgst = round(gst_amt / 2, 2)
        total = round(taxable + gst_amt, 2)

        cursor.execute("""
            INSERT INTO purchases (invoice_no, purchase_date, supplier_name, gstin, total)
            VALUES (?, ?, ?, ?, ?)
        """, (invoice_no, purchase_date, supplier, gstin, total))
        purchase_id = cursor.lastrowid

        cursor.execute("""
            INSERT INTO purchase_items
            (purchase_id, product_id, quantity, price, gst_rate, cgst, sgst, total)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """, (purchase_id, product_id, qty, price, gst_rate, cgst, sgst, total))

        db.commit()
        db.close()
        flash(f"✅ Purchase Saved! Invoice: {invoice_no} | Supplier: {supplier} | Total: {fmt_inr(total)}", "success")
        return redirect('/purchase')

    parties = cursor.execute("SELECT * FROM parties").fetchall()
    db.close()
    return render_template("purchase.html", parties=parties, errors=[], form={})


# SALES
@app.route('/sale', methods=['GET', 'POST'])
def sale():
    db = get_db()
    cursor = db.cursor()

    if request.method == 'POST':
        invoice_date = request.form['invoice_date']
        party_id = request.form['party_id']

        party = cursor.execute("SELECT * FROM parties WHERE id=?", (party_id,)).fetchone()
        if not party:
            db.close()
            flash("❌ Invalid customer selected", "error")
            return redirect('/sale')

        customer = party['name']
        gstin = party['gstin']

        # Auto Invoice Number
        last_sale = cursor.execute("SELECT id FROM sales ORDER BY id DESC LIMIT 1").fetchone()
        invoice_no = f"INV-{(last_sale['id'] + 1 if last_sale else 1):04d}"

        product_ids = request.form.getlist('product_id[]')
        quantities = request.form.getlist('qty[]')

        if not product_ids:
            flash("❌ Please add at least one product", "error")
            return redirect('/sale')

        settings_row = cursor.execute("SELECT * FROM settings WHERE id=1").fetchone()

        total_invoice = 0

        cursor.execute("""
            INSERT INTO sales (invoice_no, invoice_date, total, customer_name, gstin)
            VALUES (?, ?, ?, ?, ?)
        """, (invoice_no, invoice_date, 0, customer, gstin))
        sale_id = cursor.lastrowid

        for i in range(len(product_ids)):
            product_id = product_ids[i]
            qty = int(quantities[i])

            product = cursor.execute("SELECT * FROM products WHERE id=?", (product_id,)).fetchone()
            if not product:
                continue

            price = product['price']
            stock = product['quantity']

            if qty > stock:
                db.rollback()
                db.close()
                flash(f"❌ Not enough stock for {product['name']} (available: {stock})", "error")
                return redirect('/sale')

            taxable = round(price * qty, 2)
            cgst = round(taxable * (settings_row['cgst_rate'] / 100), 2)
            sgst = round(taxable * (settings_row['sgst_rate'] / 100), 2)
            total = round(taxable + cgst + sgst, 2)
            total_invoice = round(total_invoice + total, 2)

            cursor.execute("""
                INSERT INTO sales_items
                (sale_id, product_id, quantity, price, gst_rate, cgst, sgst, total)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """, (sale_id, product_id, qty, price, settings_row['default_gst'], cgst, sgst, total))

            cursor.execute("UPDATE products SET quantity=? WHERE id=?", (stock - qty, product_id))

        cursor.execute("UPDATE sales SET total=? WHERE id=?", (total_invoice, sale_id))
        db.commit()
        db.close()

        flash(f"✅ Invoice {invoice_no} created! Total: {fmt_inr(total_invoice)}", "success")
        return redirect(f'/invoice-view/{sale_id}')

    products = cursor.execute("SELECT * FROM products").fetchall()
    parties = cursor.execute("SELECT * FROM parties").fetchall()
    db.close()
    return render_template("sales.html", products=products, parties=parties)


# VIEW INVOICE (HTML preview before PDF download)
@app.route('/invoice-view/<int:sale_id>')
def invoice_view(sale_id):
    db = get_db()
    company = db.execute("SELECT * FROM company WHERE id=1").fetchone()
    sale = db.execute("SELECT * FROM sales WHERE id=?", (sale_id,)).fetchone()
    items = db.execute("""
        SELECT p.name, p.hsn_code, si.quantity, si.price, si.gst_rate, si.cgst, si.sgst, si.total
        FROM sales_items si
        JOIN products p ON si.product_id = p.id
        WHERE si.sale_id=?
    """, (sale_id,)).fetchall()
    db.close()

    total_taxable = round(sum(i['quantity'] * i['price'] for i in items), 2)
    total_cgst = round(sum(i['cgst'] for i in items), 2)
    total_sgst = round(sum(i['sgst'] for i in items), 2)
    grand_total = round(sum(i['total'] for i in items), 2)

    return render_template("invoice_view.html",
        company=company, sale=sale, items=items,
        total_taxable=total_taxable, total_cgst=total_cgst,
        total_sgst=total_sgst, grand_total=grand_total,
        fmt_inr=fmt_inr
    )


# PDF INVOICE DOWNLOAD
@app.route('/invoice/<int:sale_id>')
def invoice(sale_id):
    db = get_db()
    company = db.execute("SELECT * FROM company WHERE id=1").fetchone()
    sale = db.execute("SELECT * FROM sales WHERE id=?", (sale_id,)).fetchone()
    items = db.execute("""
        SELECT p.name, p.hsn_code, si.quantity, si.price, si.gst_rate, si.cgst, si.sgst, si.total
        FROM sales_items si
        JOIN products p ON si.product_id = p.id
        WHERE si.sale_id=?
    """, (sale_id,)).fetchall()
    db.close()

    filename = f"/tmp/invoice_{sale_id}.pdf"
    doc = SimpleDocTemplate(filename, pagesize=A4,
                            rightMargin=15*mm, leftMargin=15*mm,
                            topMargin=15*mm, bottomMargin=15*mm)
    styles = getSampleStyleSheet()
    elements = []

    # Company Header
    elements.append(Paragraph(f"<b>{company['name'] or 'Company Name'}</b>", styles['Title']))
    elements.append(Paragraph(company['address'] or '', styles['Normal']))
    elements.append(Paragraph(f"GSTIN: {company['gstin'] or 'N/A'}", styles['Normal']))
    elements.append(Paragraph(f"Phone: {company['phone'] or 'N/A'}", styles['Normal']))
    elements.append(Spacer(1, 10*mm))
    elements.append(Paragraph("<b>GST TAX INVOICE</b>", styles['Heading1']))

    elements.append(Paragraph(f"Invoice No: {sale['invoice_no']}", styles['Normal']))
    elements.append(Paragraph(f"Date: {sale['invoice_date']}", styles['Normal']))
    elements.append(Paragraph(f"Customer: {sale['customer_name']}", styles['Normal']))
    elements.append(Paragraph(f"Customer GSTIN: {sale['gstin'] or 'B2C (Unregistered)'}", styles['Normal']))
    elements.append(Spacer(1, 8*mm))

    table_data = [["Product", "HSN", "Qty", "Rate (₹)", "GST%", "CGST (₹)", "SGST (₹)", "Total (₹)"]]
    total_cgst = 0
    total_sgst = 0
    grand_total = 0

    for item in items:
        table_data.append([
            item['name'],
            item['hsn_code'] or '',
            str(item['quantity']),
            f"{fmt(item['price']):.2f}",
            f"{fmt(item['gst_rate'])}%",
            f"{fmt(item['cgst']):.2f}",
            f"{fmt(item['sgst']):.2f}",
            f"{fmt(item['total']):.2f}"
        ])
        total_cgst += item['cgst']
        total_sgst += item['sgst']
        grand_total += item['total']

    table = Table(table_data, colWidths=[50*mm, 18*mm, 15*mm, 22*mm, 15*mm, 22*mm, 22*mm, 22*mm])
    table.setStyle(TableStyle([
        ('GRID', (0,0), (-1,-1), 0.5, colors.grey),
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#2563eb')),
        ('TEXTCOLOR', (0,0), (-1,0), colors.white),
        ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
        ('FONTSIZE', (0,0), (-1,-1), 9),
        ('ALIGN', (2,0), (-1,-1), 'RIGHT'),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor('#f8fafc')]),
    ]))
    elements.append(table)
    elements.append(Spacer(1, 8*mm))

    summary = [
        ["Taxable Amount:", f"₹{fmt(grand_total - total_cgst - total_sgst):.2f}"],
        ["Total CGST:", f"₹{fmt(total_cgst):.2f}"],
        ["Total SGST:", f"₹{fmt(total_sgst):.2f}"],
        ["Grand Total:", f"₹{fmt(grand_total):.2f}"],
    ]
    stbl = Table(summary, colWidths=[100*mm, 60*mm])
    stbl.setStyle(TableStyle([
        ('ALIGN', (1,0), (1,-1), 'RIGHT'),
        ('FONTNAME', (0,-1), (-1,-1), 'Helvetica-Bold'),
        ('FONTSIZE', (0,0), (-1,-1), 10),
        ('LINEABOVE', (0,-1), (-1,-1), 1, colors.black),
    ]))
    elements.append(stbl)
    elements.append(Spacer(1, 15*mm))
    elements.append(Paragraph("Authorized Signatory: _____________________", styles['Normal']))
    elements.append(Paragraph("<br/><i>This is a computer generated invoice.</i>", styles['Normal']))

    doc.build(elements)
    return send_file(filename, as_attachment=True, download_name=f"Invoice_{sale['invoice_no']}.pdf")


# PARTY
@app.route('/party', methods=['GET', 'POST'])
def party():
    db = get_db()
    cursor = db.cursor()

    if request.method == 'POST':
        name = request.form['name'].strip()
        gstin = request.form['gstin'].strip()
        ptype = request.form['type']
        address = request.form.get('address', '').strip()
        phone = request.form.get('phone', '').strip()

        errors = []
        if not name:
            errors.append("Party name is required")
        if gstin and not validate_gstin(gstin):
            errors.append(f"Invalid GSTIN format. Must be 15 characters (e.g. 29ABCDE1234F1Z5)")

        if errors:
            parties = cursor.execute("SELECT * FROM parties").fetchall()
            db.close()
            return render_template("party.html", parties=parties, errors=errors, form=request.form)

        cursor.execute(
            "INSERT INTO parties (name, gstin, type, address, phone) VALUES (?, ?, ?, ?, ?)",
            (name, gstin.upper() if gstin else '', ptype, address, phone)
        )
        db.commit()
        flash(f"✅ Party '{name}' added successfully!", "success")
        db.close()
        return redirect('/party')

    parties = cursor.execute("SELECT * FROM parties").fetchall()
    db.close()
    return render_template("party.html", parties=parties, errors=[], form={})


# PARTY EDIT
@app.route('/party/edit/<int:party_id>', methods=['GET', 'POST'])
def edit_party(party_id):
    db = get_db()
    cursor = db.cursor()

    if request.method == 'POST':
        name = request.form['name'].strip()
        gstin = request.form['gstin'].strip()
        ptype = request.form['type']
        address = request.form.get('address', '').strip()
        phone = request.form.get('phone', '').strip()

        if gstin and not validate_gstin(gstin):
            flash("❌ Invalid GSTIN format", "error")
            party_row = cursor.execute("SELECT * FROM parties WHERE id=?", (party_id,)).fetchone()
            db.close()
            return render_template("party_edit.html", party=party_row)

        cursor.execute("""
            UPDATE parties SET name=?, gstin=?, type=?, address=?, phone=? WHERE id=?
        """, (name, gstin.upper() if gstin else '', ptype, address, phone, party_id))
        db.commit()
        db.close()
        flash("✅ Party updated successfully!", "success")
        return redirect('/party')

    party_row = cursor.execute("SELECT * FROM parties WHERE id=?", (party_id,)).fetchone()
    db.close()
    return render_template("party_edit.html", party=party_row)


# PARTY DELETE
@app.route('/party/delete/<int:party_id>')
def delete_party(party_id):
    db = get_db()
    db.execute("DELETE FROM parties WHERE id=?", (party_id,))
    db.commit()
    db.close()
    flash("🗑 Party deleted.", "success")
    return redirect('/party')


# MONTHLY REPORT
@app.route('/monthly')
def monthly():
    db = get_db()
    month = request.args.get('month', '')

    query = """
        SELECT si.gst_rate,
               SUM(si.quantity * si.price),
               SUM(si.cgst),
               SUM(si.sgst),
               SUM(si.total)
        FROM sales_items si
        JOIN sales s ON si.sale_id = s.id
    """
    params = []
    if month:
        query += " WHERE strftime('%Y-%m', s.invoice_date)=?"
        params.append(month)
    query += " GROUP BY si.gst_rate"

    rows = db.execute(query, params).fetchall()
    db.close()
    return render_template("monthly.html", rows=rows, month=month, fmt=fmt, fmt_inr=fmt_inr)


# GSTR-1
@app.route('/gstr1')
def gstr1():
    db = get_db()
    b2b = db.execute("""
        SELECT si.gst_rate, SUM(si.quantity * si.price), SUM(si.cgst), SUM(si.sgst), SUM(si.total)
        FROM sales_items si JOIN sales s ON si.sale_id = s.id
        WHERE s.gstin IS NOT NULL AND s.gstin != '' AND s.gstin != 'GSTIN HERE'
        GROUP BY si.gst_rate
    """).fetchall()
    b2c = db.execute("""
        SELECT si.gst_rate, SUM(si.quantity * si.price), SUM(si.cgst), SUM(si.sgst), SUM(si.total)
        FROM sales_items si JOIN sales s ON si.sale_id = s.id
        WHERE s.gstin IS NULL OR s.gstin = '' OR s.gstin = 'GSTIN HERE'
        GROUP BY si.gst_rate
    """).fetchall()
    db.close()
    return render_template("gstr1.html", b2b=b2b, b2c=b2c, fmt=fmt, fmt_inr=fmt_inr)


# GSTR-3B
@app.route('/gstr3b')
def gstr3b():
    db = get_db()
    month = request.args.get('month', '')

    sales_q = "SELECT SUM(cgst), SUM(sgst), SUM(quantity*price) FROM sales_items"
    purch_q = "SELECT SUM(cgst), SUM(sgst) FROM purchase_items"
    params = []

    if month:
        sales_q += " WHERE sale_id IN (SELECT id FROM sales WHERE strftime('%Y-%m', invoice_date)=?)"
        purch_q += " WHERE purchase_id IN (SELECT id FROM purchases WHERE strftime('%Y-%m', purchase_date)=?)"
        params = [month]

    sales = db.execute(sales_q, params).fetchone()
    purchase = db.execute(purch_q, params).fetchone()
    db.close()

    output_cgst = fmt(sales[0])
    output_sgst = fmt(sales[1])
    taxable_sales = fmt(sales[2])

    input_cgst = fmt(purchase[0])
    input_sgst = fmt(purchase[1])

    net_cgst = round(output_cgst - input_cgst, 2)
    net_sgst = round(output_sgst - input_sgst, 2)
    total = round(net_cgst + net_sgst, 2)

    return render_template("gstr3b.html",
        output_cgst=output_cgst, output_sgst=output_sgst, taxable_sales=taxable_sales,
        input_cgst=input_cgst, input_sgst=input_sgst,
        net_cgst=net_cgst, net_sgst=net_sgst, total_payable=total,
        month=month, fmt_inr=fmt_inr
    )


# EXPORT GSTR-1 Excel
@app.route('/export/gstr1')
def export_gstr1():
    db = get_db()
    wb = Workbook()
    ws = wb.active
    ws.title = "GSTR-1"
    ws.append(["Type", "GST%", "Taxable Value", "CGST", "SGST", "Total"])

    rows = db.execute("""
        SELECT
            CASE WHEN s.gstin IS NOT NULL AND s.gstin != '' AND s.gstin != 'GSTIN HERE' THEN 'B2B' ELSE 'B2C' END,
            si.gst_rate,
            ROUND(SUM(si.quantity * si.price), 2),
            ROUND(SUM(si.cgst), 2),
            ROUND(SUM(si.sgst), 2),
            ROUND(SUM(si.total), 2)
        FROM sales_items si JOIN sales s ON si.sale_id = s.id
        GROUP BY 1, si.gst_rate
    """).fetchall()

    for r in rows:
        ws.append(list(r))
    db.close()

    file = "/tmp/gstr1.xlsx"
    wb.save(file)
    return send_file(file, as_attachment=True, download_name="GSTR1.xlsx")


# COMPANY
@app.route('/company', methods=['GET', 'POST'])
def company():
    db = get_db()
    cursor = db.cursor()

    if request.method == 'POST':
        gstin = request.form.get('gstin', '').strip()
        errors = []

        if gstin and not validate_gstin(gstin):
            errors.append("Invalid GSTIN format. Must be 15 characters (e.g. 29ABCDE1234F1Z5)")

        if errors:
            company_row = cursor.execute("SELECT * FROM company WHERE id=1").fetchone()
            db.close()
            return render_template("company.html", company=company_row, errors=errors)

        cursor.execute("""
            UPDATE company SET name=?, address=?, gstin=?, phone=? WHERE id=1
        """, (
            request.form['name'],
            request.form['address'],
            gstin.upper() if gstin else '',
            request.form['phone']
        ))
        db.commit()
        flash("✅ Company details saved!", "success")

    company_row = cursor.execute("SELECT * FROM company WHERE id=1").fetchone()
    db.close()
    return render_template("company.html", company=company_row, errors=[])


# ADD PRODUCT
@app.route('/add', methods=['POST'])
def add_product():
    db = get_db()
    cursor = db.cursor()

    name = request.form['name'].strip()
    price = float(request.form['price'])
    qty = int(request.form['qty'])
    gst_rate = float(request.form.get('gst_rate', 18))
    hsn = request.form.get('hsn_code', '').strip()

    errors = []
    if not name:
        errors.append("Product name required")
    if not validate_hsn(hsn):
        errors.append(f"Invalid HSN Code — must be 4-8 digits only")
    if price <= 0:
        errors.append("Price must be positive")

    if errors:
        products = db.execute("SELECT * FROM products").fetchall()
        db.close()
        # Return to home with errors in flash
        for e in errors:
            flash(f"❌ {e}", "error")
        return redirect('/')

    cursor.execute("""
        INSERT INTO products (name, price, quantity, gst_rate, hsn_code)
        VALUES (?, ?, ?, ?, ?)
    """, (name, price, qty, gst_rate, hsn))
    db.commit()
    db.close()
    flash(f"✅ Product '{name}' added!", "success")
    return redirect('/')


# EDIT PRODUCT
@app.route('/product/edit/<int:id>', methods=['GET', 'POST'])
def edit_product(id):
    db = get_db()
    cursor = db.cursor()

    if request.method == 'POST':
        name = request.form['name'].strip()
        price = float(request.form['price'])
        qty = int(request.form['qty'])
        gst_rate = float(request.form['gst_rate'])
        hsn = request.form.get('hsn_code', '').strip()

        if not validate_hsn(hsn):
            flash(f"❌ Invalid HSN Code — must be 4-8 digits only", "error")
            product = cursor.execute("SELECT * FROM products WHERE id=?", (id,)).fetchone()
            db.close()
            return render_template("product_edit.html", product=product)

        cursor.execute("""
            UPDATE products SET name=?, price=?, quantity=?, gst_rate=?, hsn_code=? WHERE id=?
        """, (name, price, qty, gst_rate, hsn, id))
        db.commit()
        db.close()
        flash(f"✅ Product updated!", "success")
        return redirect('/')

    product = cursor.execute("SELECT * FROM products WHERE id=?", (id,)).fetchone()
    db.close()
    return render_template("product_edit.html", product=product)


# DELETE PRODUCT
@app.route('/delete/<int:id>')
def delete_product(id):
    db = get_db()
    db.execute("DELETE FROM products WHERE id=?", (id,))
    db.commit()
    db.close()
    flash("🗑 Product deleted.", "success")
    return redirect('/')


# LEDGER
@app.route('/ledger/<int:party_id>')
def ledger(party_id):
    db = get_db()
    party = db.execute("SELECT * FROM parties WHERE id=?", (party_id,)).fetchone()
    sales = db.execute("""
        SELECT invoice_no, invoice_date, total FROM sales
        WHERE customer_name=? ORDER BY id DESC
    """, (party['name'],)).fetchall()
    total_sales = round(sum(row['total'] for row in sales), 2)
    db.close()
    return render_template("ledger.html", party=party, sales=sales,
                           total_sales=total_sales, fmt_inr=fmt_inr)


# SUPPLIER LEDGER
@app.route('/supplier-ledger/<int:party_id>')
def supplier_ledger(party_id):
    db = get_db()
    party = db.execute("SELECT * FROM parties WHERE id=?", (party_id,)).fetchone()
    if not party:
        db.close()
        return "❌ Supplier not found"
    purchases = db.execute("""
        SELECT invoice_no, purchase_date, total FROM purchases
        WHERE supplier_name=? ORDER BY id DESC
    """, (party['name'],)).fetchall()
    total_purchase = round(sum(row['total'] for row in purchases), 2)
    db.close()
    return render_template("supplier_ledger.html", party=party, purchases=purchases,
                           total_purchase=total_purchase, fmt_inr=fmt_inr)


# PURCHASE SUMMARY
@app.route('/purchase-summary')
def purchase_summary():
    db = get_db()
    rows = db.execute("""
        SELECT gst_rate, ROUND(SUM(quantity * price),2), ROUND(SUM(cgst),2), ROUND(SUM(sgst),2), ROUND(SUM(total),2)
        FROM purchase_items GROUP BY gst_rate ORDER BY gst_rate
    """).fetchall()
    db.close()
    return render_template("purchase_summary.html", rows=rows, fmt_inr=fmt_inr)


# FINANCIAL YEAR REPORT
@app.route('/financial-year')
def financial_year():
    db = get_db()
    fy = request.args.get('fy', '')
    sales = []
    total_sales = 0

    if fy:
        start_year = int(fy[:4])
        end_year = start_year + 1
        sales = db.execute("""
            SELECT invoice_no, invoice_date, customer_name, total FROM sales
            WHERE invoice_date BETWEEN ? AND ? ORDER BY invoice_date
        """, (f"{start_year}-04-01", f"{end_year}-03-31")).fetchall()
        total_sales = round(sum(row['total'] for row in sales), 2)

    db.close()
    return render_template("financial_year.html", sales=sales, total_sales=total_sales,
                           fy=fy, fmt_inr=fmt_inr)


if __name__ == "__main__":
    app.run(debug=True)
