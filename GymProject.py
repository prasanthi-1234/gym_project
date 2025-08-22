import streamlit as st
import pandas as pd
import os
import base64
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas

# ---------------- CONFIG ----------------
ADMISSION_FEE = 500
FEE_STRUCTURE = {
    "Strength": {"Monthly": 800, "Quarterly": 2200, "Yearly": 8500},
    "Strength + Cardio": {"Monthly": 1000, "Quarterly": 2500, "Yearly": 9000}
}
MEMBERS_FILE = "C:/Users/prashanthi/Downloads/gym_members.xlsx"
LOGO_FILE = "C:/Users/prashanthi/Downloads/my_logo.jpg"

COLUMNS = [
    "Admission No", "Joining Date", "Name", "Age", "Mobile No", "Aadhaar No",
    "Village", "Occupation", "Package Type", "Plan Type", "Admission Fee Paid",
    "Admission Fee Due", "Membership Fee Paid", "Membership Fee Due",
    "Payment Type", "Payment Due Date"
]

# ---------------- FUNCTIONS ----------------
def get_base64_of_image(file_path):
    with open(file_path, "rb") as f:
        return base64.b64encode(f.read()).decode()

def validate_inputs(data):
    errors = []
    for field, value in data.items():
        if field in ["Admission No", "Name", "Village", "Occupation", "Aadhaar No", "Mobile No"] \
                and (value is None or str(value).strip() == ""):
            errors.append(f"❌ {field} cannot be empty")

    raw_aadhaar = data["Aadhaar No"].replace("-", "") if data["Aadhaar No"] else ""
    if raw_aadhaar and (not raw_aadhaar.isdigit() or len(raw_aadhaar) != 12):
        errors.append("❌ Aadhaar number must be exactly 12 digits")

    raw_mobile = data["Mobile No"]
    if raw_mobile:
        raw_mobile = raw_mobile.replace("+91", "").replace("-", "")
        if not raw_mobile.isdigit() or len(raw_mobile) != 10:
            errors.append("❌ Mobile number must be exactly 10 digits")

    return errors

def format_aadhaar(aadhaar):
    aadhaar = str(aadhaar).replace("-", "")
    if len(aadhaar) == 12 and aadhaar.isdigit():
        return f"{aadhaar[0:4]}-{aadhaar[4:8]}-{aadhaar[8:12]}"
    return aadhaar

def format_mobile(mobile):
    mobile = str(mobile).replace("+91", "")
    if len(mobile) == 10 and mobile.isdigit():
        return f"+91-{mobile}"
    return mobile

def highlight_overdue(row):
    try:
        due_date = row["Payment Due Date"]
        if due_date != "No Dues":
            due_date = datetime.strptime(due_date, "%Y-%m-%d").date()
            if due_date < datetime.today().date():
                return ["background-color: red; color: white"] * len(row)
    except:
        pass
    return [""] * len(row)

def apply_red_highlight(file_name="gym_members.xlsx"):
    wb = load_workbook(file_name)
    ws = wb.active

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        try:
            ad_due = int(row[11].value) if row[11].value else 0
            mem_due = int(row[13].value) if row[13].value else 0
            if ad_due > 0 or mem_due > 0:
                for cell in row:
                    cell.fill = PatternFill(start_color="FF9999", end_color="FF9999", fill_type="solid")
            else:
                for cell in row:
                    cell.fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        except:
            pass

    wb.save(file_name)

def numeric_input(label, value="0"):
    txt = st.text_input(label, value=str(value))
    return int(txt) if txt.isdigit() else 0

# ✅ PDF Receipt Generator
def generate_receipt(name, mobile, payment_date, filename="receipt.pdf"):
    c = canvas.Canvas(filename, pagesize=A4)
    width, height = A4

    # Logo
    if os.path.exists(LOGO_FILE):
        c.drawImage(LOGO_FILE, 50, height - 100, width=80, height=80)

    # Title
    c.setFont("Helvetica-Bold", 20)
    c.drawCentredString(width/2, height - 50, "V.R. FITNESS CENTRE")

    # Line
    c.line(50, height - 110, width - 50, height - 110)

    # Member Details
    c.setFont("Helvetica", 14)
    c.drawString(100, height - 150, f"Name: {name}")
    c.drawString(100, height - 180, f"Mobile No: {mobile}")
    c.drawString(100, height - 210, f"Payment Date: {payment_date}")
    c.drawString(100, height - 240, f"Payment Status: Payment done")

    # Thanks Note
    c.setFont("Helvetica-Bold", 16)
    c.drawCentredString(width/2, height - 300, "Thanks for choosing V.R. FITNESS CENTRE")

    c.showPage()
    c.save()
    return filename

def download_pdf_button(file_path, label="📥 Download Receipt"):
    with open(file_path, "rb") as f:
        pdf_data = f.read()
    b64 = base64.b64encode(pdf_data).decode()
    href = f'<a href="data:application/pdf;base64,{b64}" download="{os.path.basename(file_path)}">{label}</a>'
    st.markdown(href, unsafe_allow_html=True)

# ---------------- APP ----------------
st.set_page_config(page_title="Gym Registration", page_icon="🏋", layout="centered")

# ---- LOGO + TITLE ----
col1, col2 = st.columns([1, 5])
with col1:
    if os.path.exists(LOGO_FILE):
        logo_base64 = get_base64_of_image(LOGO_FILE)
        st.markdown(
            f"<div style='margin-top:10px;'><img src='data:image/png;base64,{logo_base64}' width='70'></div>",
            unsafe_allow_html=True
        )

with col2:
    st.markdown("<h1 style='margin-top:15px;'>V.R. FITNESS CENTRE</h1>", unsafe_allow_html=True)

# ---- MENU ----
menu = st.sidebar.radio("📌 Menu", ["➕ Add Member", "🛠 Manage Members"])

# =====================================================
# =============== ADD MEMBER SECTION ==================
# =====================================================
if menu == "➕ Add Member":
    st.markdown("### 📝 Member Information")
    col1, col2 = st.columns(2)

    with col1:
        admission_no = st.text_input("📌 Admission No").strip()
        name = st.text_input("👤 Name")
        age = numeric_input("🎂 Age")
        mobile_no = st.text_input("📱 Mobile No")

    with col2:
        aadhaar_no = st.text_input("🆔 Aadhaar No")
        village = st.text_input("🏡 Village")
        occupation = st.text_input("💼 Occupation")
        joining_date = st.date_input("📅 Joining Date", datetime.today())

    st.markdown("---")
    st.markdown("### 🎟 Package & Plan")

    col1, col2 = st.columns(2)
    with col1:
        package_type = st.selectbox("📦 Membership Package", ["Monthly", "Quarterly", "Yearly"])
    with col2:
        plan_type = st.selectbox("⚡ Plan Type", ["Strength", "Strength + Cardio"])

    payment_type = st.radio("💳 Payment Type", ["Cash", "Card", "UPI"], horizontal=True)

    st.markdown("---")
    st.markdown("### 💰 Admission Fee")

    st.info(f"Total Admission Fee: Rs. {ADMISSION_FEE}")
    ad_fee_choice = st.radio("Admission Fee Paid?", ["Yes", "No"], horizontal=True, key="ad_fee")

    if ad_fee_choice == "Yes":
        admission_fee_paid = ADMISSION_FEE
        admission_fee_due = 0
    else:
        admission_fee_paid = numeric_input("How much Paid? (Admission Fee)")
        admission_fee_due = ADMISSION_FEE - admission_fee_paid

    st.markdown("### 💳 Membership Fee")
    membership_fee = FEE_STRUCTURE[plan_type][package_type]

    membership_fee_paid = numeric_input("How much Paid? (Membership Fee)")
    membership_fee_due = numeric_input("Membership Fee Due (Manual Entry)")

    payment_due_date = st.date_input("Payment Due Date (Manual Entry)", datetime.today())

    # ✅ Auto set "No Dues"
    if admission_fee_due == 0 and membership_fee_due == 0:
        payment_due_date = "No Dues"

    if st.button("💾 Save & Generate Receipt", use_container_width=True):
        formatted_aadhaar = format_aadhaar(aadhaar_no)
        formatted_mobile = format_mobile(mobile_no)

        record = {
            "Admission No": str(admission_no),
            "Joining Date": str(joining_date),
            "Name": name,
            "Age": age,
            "Mobile No": formatted_mobile,
            "Aadhaar No": formatted_aadhaar,
            "Village": village,
            "Occupation": occupation,
            "Package Type": package_type,
            "Plan Type": plan_type,
            "Admission Fee Paid": admission_fee_paid,
            "Admission Fee Due": admission_fee_due,
            "Membership Fee Paid": membership_fee_paid,
            "Membership Fee Due": membership_fee_due,
            "Payment Type": payment_type,
            "Payment Due Date": str(payment_due_date),
        }

        errors = validate_inputs(record)
        if errors:
            for e in errors:
                st.error(e)
            st.stop()

        if os.path.exists(MEMBERS_FILE):
            df = pd.read_excel(MEMBERS_FILE, dtype=str)
            df = pd.concat([df, pd.DataFrame([record])], ignore_index=True)
        else:
            df = pd.DataFrame([record], columns=COLUMNS)

        df.to_excel(MEMBERS_FILE, index=False)
        apply_red_highlight(MEMBERS_FILE)
        st.success("✅ Member added successfully!")

        # ✅ Generate receipt if no dues
        if admission_fee_due == 0 and membership_fee_due == 0:
            receipt_file = generate_receipt(name, formatted_mobile, datetime.today().strftime("%Y-%m-%d"))
            download_pdf_button(receipt_file, "📥 Download Receipt")

# =====================================================
# =============== MANAGE MEMBERS ======================
# =====================================================
# =====================================================
# =============== MANAGE MEMBERS ======================
# =====================================================
if menu == "🛠 Manage Members":
    if not os.path.exists(MEMBERS_FILE):
        st.warning("No records found. Please add members first.")
    else:
        df = pd.read_excel(MEMBERS_FILE, dtype=str)
        styled_df = df.style.apply(highlight_overdue, axis=1)
        st.dataframe(styled_df, use_container_width=True)

        # ✅ Updated search: by Name or Mobile No
        search_query = st.text_input("🔍 Search by Name or Mobile No:").strip()
        if search_query:
            matches = df[
                df["Name"].str.contains(search_query, case=False, na=False) |
                df["Mobile No"].str.contains(search_query, case=False, na=False)
            ]

            if not matches.empty:
                st.info(f"✅ Found {len(matches)} matching record(s). Select one to manage.")

                selected_index = st.selectbox(
                    "Select Member", 
                    matches.index,
                    format_func=lambda i: f"{matches.loc[i,'Name']} ({matches.loc[i,'Mobile No']})"
                )

                row = matches.loc[selected_index].to_dict()

                st.write("### ✏ Update Member Details")
                new_name = st.text_input("👤 Name", row["Name"])
                new_mobile = st.text_input("📱 Mobile No", row["Mobile No"])
                new_package = st.selectbox(
                    "📦 Membership Package", ["Monthly", "Quarterly", "Yearly"],
                    index=["Monthly", "Quarterly", "Yearly"].index(row["Package Type"])
                )
                new_plan = st.selectbox(
                    "⚡ Plan Type", ["Strength", "Strength + Cardio"],
                    index=["Strength", "Strength + Cardio"].index(row["Plan Type"])
                )
                new_payment_type = st.radio(
                    "💳 Payment Type", ["Cash", "Card", "UPI"],
                    index=["Cash", "Card", "UPI"].index(row["Payment Type"])
                )

                new_admission_fee_paid = numeric_input("Admission Fee Paid", row["Admission Fee Paid"])
                new_admission_fee_due = ADMISSION_FEE - new_admission_fee_paid

                new_membership_fee_paid = numeric_input("Membership Fee Paid", row["Membership Fee Paid"])
                new_membership_fee_due = numeric_input("Membership Fee Due (Manual Entry)", row["Membership Fee Due"])

                payment_due_date = st.date_input(
                    "Payment Due Date (Manual Entry)", 
                    pd.to_datetime(row["Payment Due Date"]).date() if row["Payment Due Date"] != "No Dues" else datetime.today()
                )

                # ✅ Auto set "No Dues" on update
                if new_admission_fee_due == 0 and new_membership_fee_due == 0:
                    payment_due_date = "No Dues"

                if st.button("💾 Update Record"):
                    df.loc[df["Admission No"] == row["Admission No"], [
                        "Name", "Mobile No", "Package Type", "Plan Type", "Payment Type",
                        "Admission Fee Paid", "Admission Fee Due",
                        "Membership Fee Paid", "Membership Fee Due",
                        "Payment Due Date"
                    ]] = [
                        new_name, new_mobile, new_package, new_plan, new_payment_type,
                        new_admission_fee_paid, new_admission_fee_due,
                        new_membership_fee_paid, new_membership_fee_due,
                        str(payment_due_date)
                    ]

                    df.to_excel(MEMBERS_FILE, index=False)
                    apply_red_highlight(MEMBERS_FILE)

                    st.success("✅ Record updated!")

                    if new_admission_fee_due == 0 and new_membership_fee_due == 0:
                        st.balloons()
                        st.success("🎉 All dues cleared!")

                        # ✅ Generate receipt on update if no dues
                        receipt_file = generate_receipt(new_name, new_mobile, datetime.today().strftime("%Y-%m-%d"))
                        download_pdf_button(receipt_file, "📥 Download Receipt")

                if st.button("🗑 Delete Record"):
                    df = df[df["Admission No"] != row["Admission No"]]
                    df.to_excel(MEMBERS_FILE, index=False)
                    apply_red_highlight(MEMBERS_FILE)
                    st.success("🗑 Record deleted successfully!")

            else:
                st.error("❌ No record found with that Name or Mobile No")

