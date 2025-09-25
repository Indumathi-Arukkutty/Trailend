from flask import Flask, render_template, request, redirect, session, send_file, Response
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from openpyxl import Workbook
import psycopg2
import psycopg2.extras
import os
from datetime import datetime
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Image, Paragraph, Spacer
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet
import requests



# 🔧 Flask App Configuration
app = Flask(__name__)
app.secret_key = os.getenv('FLASK_SECRET_KEY', 'your_secret_key')  # Use env var if available


# 🔗 Database Connection Setup
try:
    conn = psycopg2.connect(
        dbname=os.getenv('DB_NAME', 'fabric_db'),
        user=os.getenv('DB_USER', 'postgres'),
        password=os.getenv('DB_PASSWORD', 'Magilam24'),
        host=os.getenv('DB_HOST', 'localhost')
    )
    cursor = conn.cursor(cursor_factory=psycopg2.extras.DictCursor)  # Enables dict-style access
except Exception as e:
    print("❌ Database connection failed:", e)
    conn = None
    cursor = None

# ✅ Optional: Helper function to reconnect if needed
def get_db_cursor():
    global conn, cursor
    if conn is None or conn.closed:
        conn = psycopg2.connect(
            dbname=os.getenv('DB_NAME', 'fabric_db'),
            user=os.getenv('DB_USER', 'postgres'),
            password=os.getenv('DB_PASSWORD', 'Magilam24'),
            host=os.getenv('DB_HOST', 'localhost')
        )
        cursor = conn.cursor(cursor_factory=psycopg2.extras.DictCursor)
    return cursor

# 🛠️ Initialize tables
def init_db():
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS users (
            id SERIAL PRIMARY KEY,
            username VARCHAR(50) UNIQUE NOT NULL,
            password VARCHAR(100) NOT NULL,
            email VARCHAR(100),
            is_approved BOOLEAN DEFAULT FALSE
        );
    """)
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS fabric_transfers (
            id SERIAL PRIMARY KEY,
            transfer_type VARCHAR(10),
            dc_number VARCHAR(50),
            order_number VARCHAR(50),
            transfer_date DATE,
            supplier_name VARCHAR(100),
            supplier_gst VARCHAR(50),
            supplier_address TEXT,
            kilogram DECIMAL(10,2),
            fabric_colour VARCHAR(50),
            process_type VARCHAR(20),
            username VARCHAR(50),
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
    """)
    conn.commit()

# 🌐 Routes

@app.route('/')
def home():
    return redirect('/login')


# 🔐 Authentication
@app.route('/login', methods=['GET', 'POST'])
def login():
    error = None

    if request.method == 'POST':
        username = request.form.get('username')
        password = request.form.get('password')

        # Fetch user credentials, approval status, and role
        cursor.execute("""
            SELECT id, password, is_approved, role
            FROM users
            WHERE username = %s
        """, (username,))
        user = cursor.fetchone()

        if user:
            user_id, stored_password, is_approved, user_role = user

            if stored_password == password:
                if not is_approved:
                    error = "Your account is pending admin approval."
                else:
                    session['logged_in'] = True
                    session['username'] = username
                    session['user_id'] = user_id
                    session['role'] = user_role  # 'admin' or 'user'
                    return redirect('/dashboard')
            else:
                error = "Invalid credentials."
        else:
            error = "Invalid credentials."

    return render_template('login.html', error=error)

@app.route('/register', methods=['GET', 'POST'])
def register():
    if request.method == 'POST':
        username = request.form.get('username')
        password = request.form.get('password') #no hashing
        email = request.form.get('email')

        cursor.execute("SELECT * FROM users WHERE username = %s", (username,))
        if cursor.fetchone():
            return render_template('register.html', error="Username already exists.")

        cursor.execute("""
            INSERT INTO users (username, password, email, is_approved)
            VALUES (%s, %s, %s, %s)
        """, (username, password, email, False))
        conn.commit()
        return render_template('register.html', success="Registration successful!")
    return render_template('register.html')

@app.route('/logout')
def logout():
    session.clear()
    return redirect('/login')

# 📊 Dashboard

@app.route('/dashboard')
def dashboard():
    if not session.get('logged_in'):
        return redirect('/login')
    return render_template('dashboard.html')

# 📥 Form Submission

@app.route('/submit_form', methods=['GET', 'POST'])
def submit_form():
    if not session.get('logged_in'):
        return redirect('/login')
    if request.method == 'POST':
        data = request.form
        gst_number = data['supplier_gst']
        gst_info = fetch_gst_details(gst_number)

        if gst_info:
            supplier_name = gst_info['legal_name']
            supplier_address = gst_info['address']
        else:
            supplier_name = data['supplier_name']
            supplier_address = data['supplier_address']

        cursor.execute("""
            INSERT INTO fabric_transfers (
                transfer_type, dc_number, order_number, transfer_date,
                supplier_name, supplier_gst, supplier_address,
                kilogram, fabric_colour, process_type, username
            ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
            RETURNING id
        """, (
            data['transfer_type'], data['dc_number'], data['order_number'], data['transfer_date'],
            data['supplier_name'], data['supplier_gst'], data['supplier_address'],
            data['kilogram'], data['fabric_colour'], data['process_type'], session['username']
        ))
        record_id = cursor.fetchone()[0]
        if result:
            record_id = result[0]
            conn.commit()
            generate_pdf(data, record_id)
            return redirect('/dashboard')
        else:
            return "Error: Could not save record.", 500

        #conn.commit()
        #generate_pdf(data, record_id)
        #return redirect('/dashboard')
    return render_template('submit_form.html')

#def generate_pdf(data, record_id):
    #os.makedirs("documents", exist_ok=True)
    #filename = f"static/documents/transfer_{record_id}.pdf"
    #print("PDF saved to:", filename)
    #c = canvas.Canvas(filename, pagesize=A4)
    #text = c.beginText(50, 800)
    #text.setFont("Helvetica", 12)
    #for key in data:
        #text.textLine(f"{key}: {data[key]}")
    #c.drawText(text)
    #c.showPage()
    #c.save()


# 🧾 PDF Generator with Table Layout
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Image, Paragraph, Spacer
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet


def generate_pdf(data, record_id):
    os.makedirs("static/documents", exist_ok=True)
    filename = f"static/documents/transfer_{record_id}.pdf"


# Create the document
    doc = SimpleDocTemplate(filename, pagesize=A4)
    elements = []
    styles = getSampleStyleSheet()

    # 🖼️ Company Logo
    logo_path = "static/logo.png"
    if os.path.exists(logo_path):
        logo = Image(logo_path, width=100, height=50)
        elements.append(logo)

    # 🏢 Company Info
    elements.append(Paragraph("<b>Magilam knits</b>", styles['Title']))
    elements.append(Paragraph("S.F.No. 651,643/1B, KULATHUPALAYAM, VEERAPANDI POST, TIRUPUR, Tamil Nadu - 641605", styles['Normal']))
    elements.append(Paragraph("GSTIN: 33ABTFM7910K1ZS | Phone: +91-9876543210", styles['Normal']))
    elements.append(Spacer(1, 12))

    # 📄 Transfer Details Table
    table_data = [["Field", "Value"]]
    for key in data:
        label = key.replace("_", " ").title()
        value = data[key]
        table_data.append([label, value])

    table = Table(table_data, colWidths=[150, 350])
    table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor("#34495e")),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTNAME', (0, 1), (-1, -1), 'Helvetica'),
        ('FONTSIZE', (0, 0), (-1, -1), 10),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
    ]))

    elements.append(table)
    elements.append(Spacer(1, 36))

 # ✍️ Signature Block
    elements.append(Paragraph("<b>Signatures</b>", styles['Heading2']))
    signature_table = Table([
        ["Sender Signature", "", "Supplier Signature"],
        ["____________________", "", "____________________"]
    ], colWidths=[200, 50, 200])
    signature_table.setStyle(TableStyle([
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('FONTNAME', (0, 0), (-1, -1), 'Helvetica'),
        ('FONTSIZE', (0, 0), (-1, -1), 10),
        ('TOPPADDING', (0, 0), (-1, -1), 20),
    ]))
    elements.append(signature_table)

    doc.build(elements)
    #print(f"PDF saved to: {filename}", flush=True)
    app.logger.info(f"✅ PDF saved to: {filename}")




# 📁 User Records

@app.route('/my_records')
def my_records():
    if not session.get('logged_in'):
        return redirect('/login')
    role = session.get('role')
    username = session.get('username')
    if role == 'admin':
    	cursor.execute("SELECT * FROM fabric_transfers ORDER BY created_at DESC")

    else:
    	cursor.execute("SELECT * FROM fabric_transfers WHERE username = %s ORDER BY created_at DESC", (username,))

    records = cursor.fetchall()
    # print("Fetched records:", records)
    return render_template('user_records.html', records=records)

# 🛠️ Admin Panel (username-based access)

@app.route('/admin')
def admin():
    if not session.get('logged_in') or session.get('role') != 'admin':
        return "Access denied", 403

    page = int(request.args.get('page', 1))
    per_page = 10
    offset = (page - 1) * per_page
    filter_username = request.args.get('username')

    if filter_username:
        cursor.execute("SELECT COUNT(*) FROM fabric_transfers WHERE username = %s", (filter_username,))
        total_records = cursor.fetchone()[0]
        cursor.execute("""
            SELECT * FROM fabric_transfers
            WHERE username = %s
            ORDER BY created_at DESC
            LIMIT %s OFFSET %s
        """, (filter_username, per_page, offset))
    else:
        cursor.execute("SELECT COUNT(*) FROM fabric_transfers")
        total_records = cursor.fetchone()[0]
        cursor.execute("""
            SELECT * FROM fabric_transfers
            ORDER BY created_at DESC
            LIMIT %s OFFSET %s
        """, (per_page, offset))

    total_pages = (total_records + per_page - 1) // per_page
    records = cursor.fetchall()

    return render_template('admin.html', records=records, page=page, total_pages=total_pages, filter_username=filter_username)

@app.route('/admin/users')
def admin_users():
    if not session.get('logged_in') or session.get('role') != 'admin':
        return "Access denied", 403
    cursor.execute("SELECT id, username, email, is_approved FROM users ORDER BY id DESC")
    users = cursor.fetchall()
    return render_template('admin_users.html', users=users)

@app.route('/admin/approve/<int:user_id>', methods=['POST'])
def approve_user(user_id):
    if not session.get('logged_in') or session.get('role') != 'admin':
        return "Access denied", 403
    cursor.execute("UPDATE users SET is_approved = TRUE WHERE id = %s", (user_id,))
    conn.commit()
    return redirect('/admin/users')

# 📤 Export Features

@app.route('/admin/export')
def export_csv():
    if not session.get('logged_in') or session.get('role') != 'admin':
        return "Access denied", 403
    cursor.execute("SELECT * FROM fabric_transfers")
    records = cursor.fetchall()
    output = "id,transfer_type,dc_number,order_number,transfer_date,supplier_name,supplier_gst,supplier_address,kilogram,fabric_colour,process_type,username,created_at\n"
    for row in records:
        output += ",".join([str(x) for x in row]) + "\n"
    return Response(output, mimetype="text/csv", headers={"Content-Disposition": "attachment;filename=transfers.csv"})

@app.route('/admin/export_excel')
def export_excel():
    if not session.get('logged_in') or session.get('role') != 'admin':
        return "Access denied", 403
    cursor.execute("SELECT * FROM fabric_transfers")
    records = cursor.fetchall()
    headers = [desc[0] for desc in cursor.description]
    wb = Workbook()
    ws = wb.active
    ws.append(headers)
    for row in records:
        ws.append(row)
    filepath = "documents/transfers.xlsx"
    wb.save(filepath)
    return send_file(filepath, as_attachment=True)

# 🚀 Run the app
if __name__ == '__main__':
    init_db()
    app.run(debug=True)