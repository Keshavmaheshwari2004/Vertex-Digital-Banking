
import streamlit as st
import json
import csv
import hashlib
import re
from io import BytesIO

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from pathlib import Path
from datetime import datetime
from random import randint


# ==================================================
# 1. PAGE CONFIGURATION
# ==================================================

st.set_page_config(
    page_title="ATM Banking System",
    page_icon="🏦",
    layout="wide"
)


# ==================================================
# 1A. SESSION STATE DEFAULTS
# Initialize every form key BEFORE its widget is created.
# ==================================================

SESSION_DEFAULTS = {
    "new_full_name": "",
    "new_father_name": "",
    "new_mother_name": "",
    "new_dob": datetime(2000, 1, 1).date(),
    "new_gender": "Male",
    "new_mobile": "",
    "new_email": "",
    "new_marital_status": "Single",
    "new_house_number": "",
    "new_locality": "",
    "new_city": "",
    "new_state": "",
    "new_postal_code": "",
    "new_country": "India",
    "new_aadhaar": "",
    "new_pan": "",
    "new_bank_name": "Canara Bank",
    "new_branch_name": "",
    "new_account_type": "Savings Account",
    "new_pin": "",
    "new_confirm_pin": "",
    "create_step": 1,
    "saved_personal_details": {},
    "saved_address_details": {},
    "saved_kyc_details": {},
    "last_created_account": None,
    "active_account_number": None,
    "service_menu": "🏠 Home",
    "redirect_home": False,
}

for state_key, default_value in SESSION_DEFAULTS.items():
    if state_key not in st.session_state:
        st.session_state[state_key] = default_value


# ==================================================
# 2. FILE PATHS
# ==================================================

# Cloud-compatible project storage directory.
# Note: Streamlit Community Cloud local storage is not permanent.
DATA_DIR = Path(__file__).resolve().parent / "data"

JSON_FILE = DATA_DIR / "atm_accounts.json"
LOG_FILE = DATA_DIR / "ATM.csv"
ACCOUNT_CSV_FOLDER = DATA_DIR / "ATM_Account_Statements"

DATA_DIR.mkdir(parents=True, exist_ok=True)
ACCOUNT_CSV_FOLDER.mkdir(parents=True, exist_ok=True)


# ==================================================
# 3. CUSTOM CSS
# ==================================================

st.markdown("""
<style>
/* Global page background and Streamlit's top header */
.stApp {
    background: radial-gradient(circle at top right, #16365A 0%, #0B1424 48%, #07111F 100%);
    color: #F8FAFC;
}
header[data-testid="stHeader"], [data-testid="stToolbar"] {
    background: #0B1424 !important;
}
header[data-testid="stHeader"] {
    height: 3.5rem;
}
/* Keep the first row safely below Streamlit's fixed header */
.block-container {
    max-width: 1450px;
    padding-top: 4.5rem !important;
    padding-bottom: 2.5rem !important;
}
[data-testid="stAppViewContainer"] > .main {
    background: transparent;
}
h1, h2, h3, h4 { color: #F8FAFC !important; }
p, label, [data-testid="stMarkdownContainer"] { color: #D7E0ED; }
[data-testid="stSidebar"] {
    background: linear-gradient(180deg, #10243A 0%, #0A1423 100%);
    border-right: 1px solid #29415D;
}
[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p { color: #D7E0ED; }
[data-testid="stSidebar"] [data-testid="stRadio"] label {
    background: rgba(255,255,255,0.035);
    border-radius: 8px;
    padding: 5px 8px;
    margin: 2px 0;
}
.stButton > button {
    background: linear-gradient(135deg, #16B8D4, #1685D8);
    color: white;
    border: 1px solid #36C5E5;
    border-radius: 9px;
    padding: 9px 16px;
    font-weight: 650;
    width: 100%;
    min-height: 42px;
    transition: all .2s ease;
}
.stButton > button:hover {
    background: linear-gradient(135deg, #19C6B0, #1685D8);
    color: white;
    border-color: #53E3D2;
}
.stTextInput input, .stNumberInput input, [data-baseweb="select"] {
    background-color: #14263B;
    color: white;
    border: 1px solid #3B5875;
    border-radius: 8px;
}
[data-testid="stVerticalBlockBorderWrapper"] {
    background: linear-gradient(145deg, rgba(25,49,73,.96), rgba(13,30,49,.96));
    border: 1px solid #286080;
    border-radius: 14px;
}
[data-testid="stMetricValue"] { color: #55D6E8; }
hr { border-color: #29415D; }
div[data-testid="stAlert"] { border-radius: 12px; }
@media (max-width: 800px) {
    .block-container { padding-top: 3.8rem !important; }
}
</style>
""", unsafe_allow_html=True)


# ==================================================
# 4. HELPER FUNCTIONS
# ==================================================

def hash_pin(pin):
    return hashlib.sha256(pin.encode()).hexdigest()


def safe_filename(name):

    name = re.sub(
        r'[<>:"/\\\\|?*]',
        "",
        name
    )

    name = re.sub(
        r"\s+",
        "_",
        name.strip()
    )

    return name or "Account_Holder"


def get_account_excel_path(account):
    """Return the permanent two-worksheet Excel statement path for this account."""
    filename = (
        f"{safe_filename(account.name)}_"
        f"{account.account_number}.xlsx"
    )
    return ACCOUNT_CSV_FOLDER / filename


def create_account_statement_excel(account):
    """Create a formatted Excel statement with two separate worksheets."""
    workbook = Workbook()
    details_sheet = workbook.active
    details_sheet.title = "Account Holder Details"
    history_sheet = workbook.create_sheet("Transaction History")

    customer = account.customer_details or {}
    personal = customer.get("personal") or {}
    address = customer.get("address") or {}
    kyc = customer.get("kyc") or {}
    bank = customer.get("bank") or {}

    def detail(section, key, fallback_key=None):
        value = section.get(key, "") if isinstance(section, dict) else ""
        if value in (None, "") and isinstance(customer, dict):
            value = customer.get(fallback_key or key, "")
        return value if value is not None else ""

    def excel_date(value):
        """Convert supported date strings into real Excel dates."""
        if value in (None, ""):
            return ""
        if isinstance(value, datetime):
            return value.date()
        if hasattr(value, "year") and hasattr(value, "month") and hasattr(value, "day"):
            return value
        value = str(value).strip()
        for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%Y/%m/%d"):
            try:
                return datetime.strptime(value, fmt).date()
            except ValueError:
                continue
        return value

    details_rows = [
        ("ACCOUNT HOLDER DETAILS", ""),
        ("Account Holder Name", account.name),
        ("Father's Name", detail(personal, "father_name")),
        ("Mother's Name", detail(personal, "mother_name")),
        ("Date of Birth", excel_date(detail(personal, "dob"))),
        ("Gender", detail(personal, "gender")),
        ("Mobile Number", str(detail(personal, "mobile"))),
        ("Email Address", detail(personal, "email")),
        ("Marital Status", detail(personal, "marital_status")),
        ("House Number", detail(address, "house_number")),
        ("Street / Locality", detail(address, "street_locality")),
        ("City", detail(address, "city")),
        ("State", detail(address, "state")),
        ("PIN Code", str(detail(address, "pin_code"))),
        ("Country", detail(address, "country")),
        ("Aadhaar Number (Demo)", str(detail(kyc, "aadhaar_number"))),
        ("PAN Number (Demo)", str(detail(kyc, "pan_number")).upper()),
        ("Bank Name", account.bank_name),
        ("Branch Name", detail(bank, "branch_name")),
        ("IFSC Code (Demo)", str(detail(bank, "ifsc_code")).upper()),
        ("Account Number", str(account.account_number)),
        ("Account Type", account.account_type),
        ("Opening Date", excel_date(detail(bank, "opening_date"))),
        ("Current Balance", float(account.balance)),
    ]

    for row in details_rows:
        details_sheet.append(row)

    details_sheet.merge_cells("A1:B1")
    details_sheet["A1"].alignment = Alignment(horizontal="center", vertical="center")

    history_headers = [
        "Date", "Time", "Account Holder", "Bank", "Account Number",
        "Account Type", "Activity", "Amount", "Balance", "Details"
    ]
    history_sheet.append(history_headers)

    # Read the main ATM log so the statement contains all events for this account.
    account_history = []
    if LOG_FILE.exists() and LOG_FILE.stat().st_size > 0:
        with open(LOG_FILE, "r", newline="", encoding="utf-8-sig") as source_file:
            reader = csv.DictReader(source_file)
            for transaction in reader:
                if str(transaction.get("Account Number", "")).strip() == str(account.account_number):
                    account_history.append(transaction)

    def sort_key(item):
        raw_date = str(item.get("Date", ""))
        raw_time = str(item.get("Time", ""))
        for fmt in ("%Y-%m-%d %H:%M:%S", "%d-%m-%Y %H:%M:%S"):
            try:
                return datetime.strptime(f"{raw_date} {raw_time}", fmt)
            except ValueError:
                pass
        return datetime.min

    account_history.sort(key=sort_key, reverse=True)

    for transaction in account_history:
        date_value = excel_date(transaction.get("Date", ""))
        try:
            amount_value = float(str(transaction.get("Amount", "0")).replace(",", "") or 0)
        except ValueError:
            amount_value = 0.0
        try:
            balance_value = float(str(transaction.get("Balance", "0")).replace(",", "") or 0)
        except ValueError:
            balance_value = 0.0

        history_sheet.append([
            date_value,
            transaction.get("Time", ""),
            transaction.get("Account Holder", account.name),
            transaction.get("Bank", account.bank_name),
            str(transaction.get("Account Number", account.account_number)),
            transaction.get("Account Type", account.account_type),
            transaction.get("Activity", ""),
            amount_value,
            balance_value,
            transaction.get("Details", ""),
        ])

    # Professional formatting shared by both sheets.
    header_fill = PatternFill("solid", fgColor="17365D")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    title_fill = PatternFill("solid", fgColor="0F6B78")
    label_fill = PatternFill("solid", fgColor="DCE6F1")
    thin_gray = Side(style="thin", color="D9E2F3")

    for sheet in (details_sheet, history_sheet):
        sheet.sheet_view.showGridLines = False
        sheet.freeze_panes = "A2"
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
        sheet.page_setup.fitToWidth = 1
        sheet.page_setup.fitToHeight = 0
        sheet.sheet_view.zoomScale = 90
        for row in sheet.iter_rows():
            for cell in row:
                cell.border = Border(bottom=thin_gray)
                cell.alignment = Alignment(vertical="center", wrap_text=True)

    # Details worksheet: clear title, wide label/value columns, readable dates.
    details_sheet.row_dimensions[1].height = 30
    details_sheet["A1"].fill = title_fill
    details_sheet["A1"].font = Font(color="FFFFFF", bold=True, size=14)
    details_sheet.column_dimensions["A"].width = 31
    details_sheet.column_dimensions["B"].width = 48
    for row_num in range(2, details_sheet.max_row + 1):
        details_sheet.cell(row_num, 1).font = Font(bold=True, color="17365D")
        details_sheet.cell(row_num, 1).fill = label_fill
        details_sheet.row_dimensions[row_num].height = 22
    for cell_ref in ("B5", "B23"):
        if details_sheet[cell_ref].value != "":
            details_sheet[cell_ref].number_format = "dd-mm-yyyy"
    details_sheet["B24"].number_format = '₹#,##0.00'
    # Identifier fields are text by design, preserving leading zeroes and full digits.
    for row_num in (7, 14, 16, 20, 21):
        details_sheet.cell(row_num, 2).number_format = "@"
        details_sheet.cell(row_num, 2).quotePrefix = True

    # Transaction worksheet: explicit widths prevent clipped headings/details.
    widths = {
        "A": 14, "B": 12, "C": 27, "D": 20, "E": 22,
        "F": 20, "G": 20, "H": 18, "I": 18, "J": 48,
    }
    for column, width in widths.items():
        history_sheet.column_dimensions[column].width = width
    history_sheet.row_dimensions[1].height = 30
    for cell in history_sheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row_num in range(2, history_sheet.max_row + 1):
        history_sheet.row_dimensions[row_num].height = 22
        history_sheet.cell(row_num, 1).number_format = "dd-mm-yyyy"
        history_sheet.cell(row_num, 5).number_format = "@"
        history_sheet.cell(row_num, 5).quotePrefix = True
        history_sheet.cell(row_num, 8).number_format = '₹#,##0.00'
        history_sheet.cell(row_num, 9).number_format = '₹#,##0.00'

    # Details sheet title is merged, so style the second sheet's header separately.
    history_sheet.auto_filter.ref = history_sheet.dimensions
    details_sheet.auto_filter.ref = f"A1:B{details_sheet.max_row}"

    output = BytesIO()
    workbook.save(output)
    output.seek(0)
    return output.getvalue()


# ==================================================
# 5. CSV FILE HANDLING
# ==================================================

CSV_FIELDS = [
    "Date",
    "Time",
    "Account Holder",
    "Bank",
    "Account Number",
    "Account Type",
    "Activity",
    "Amount",
    "Balance",
    "Details"
]


def write_csv_file(
    file_path,
    account,
    activity,
    amount=0,
    details=""
):

    file_path.parent.mkdir(
        parents=True,
        exist_ok=True
    )

    file_exists = (
        file_path.exists()
        and file_path.stat().st_size > 0
    )

    now = datetime.now()

    row = {
        "Date": now.strftime("%Y-%m-%d"),
        "Time": now.strftime("%H:%M:%S"),
        "Account Holder": account.name,
        "Bank": account.bank_name,
        "Account Number": account.account_number,
        "Account Type": account.account_type,
        "Activity": activity,
        "Amount": f"{amount:.2f}",
        "Balance": f"{account.balance:.2f}",
        "Details": details
    }

    with open(
        file_path,
        "a",
        newline="",
        encoding="utf-8-sig"
    ) as file:

        writer = csv.DictWriter(
            file,
            fieldnames=CSV_FIELDS
        )

        if not file_exists:
            writer.writeheader()

        writer.writerow(row)


def write_log(
    account,
    activity,
    amount=0,
    details=""
):

    # Main ATM CSV
    write_csv_file(
        LOG_FILE,
        account,
        activity,
        amount,
        details
    )

    # Create/update one permanent Excel file named after the account holder.
    # It always contains two worksheets: Account Holder Details and Transaction History.
    excel_path = get_account_excel_path(account)
    excel_path.parent.mkdir(parents=True, exist_ok=True)
    excel_path.write_bytes(create_account_statement_excel(account))

    # Remove the old per-account CSV, if it exists, to avoid opening the wrong file.
    legacy_csv_path = ACCOUNT_CSV_FOLDER / (
        f"{safe_filename(account.name)}_{account.account_number}.csv"
    )
    if legacy_csv_path.exists():
        try:
            legacy_csv_path.unlink()
        except OSError:
            pass


# ==================================================
# 6. BANK ACCOUNT CLASS
# ==================================================

class BankAccount:

    def __init__(
        self,
        name,
        bank_name,
        account_number,
        pin,
        balance=0,
        transactions=None,
        customer_details=None
    ):

        self.name = name
        self.bank_name = bank_name
        self.account_number = account_number

        self.__pin_hash = hash_pin(pin)
        self.__balance = float(balance)

        self.transactions = transactions or []
        self.customer_details = customer_details or {}

    @property
    def balance(self):
        return self.__balance

    @property
    def account_type(self):
        return "Bank Account"

    def verify_pin(self, pin):

        return (
            self.__pin_hash == hash_pin(pin)
        )

    def change_pin(
        self,
        old_pin,
        new_pin
    ):

        if not self.verify_pin(old_pin):
            return False

        self.__pin_hash = hash_pin(new_pin)

        return True

    def deposit(self, amount):

        if amount < 1000:
            raise ValueError(
                "Minimum deposit amount is ₹1000."
            )

        self.__balance += amount

        self.add_transaction(
            "Deposit",
            amount
        )

    def withdraw(self, amount):

        if amount < 1000:
            raise ValueError(
                "Minimum withdrawal amount is ₹1000."
            )

        if amount > self.__balance:
            raise ValueError(
                "Insufficient balance."
            )

        self.__balance -= amount

        self.add_transaction(
            "Withdrawal",
            amount
        )

    def add_transaction(
        self,
        activity,
        amount
    ):

        transaction = {
            "activity": activity,
            "amount": amount,
            "balance": self.__balance,
            "date": datetime.now().strftime(
                "%Y-%m-%d %H:%M:%S"
            )
        }

        self.transactions.append(transaction)

    def to_dict(self):

        return {
            "name": self.name,
            "bank_name": self.bank_name,
            "account_number": self.account_number,
            "pin_hash": self.__pin_hash,
            "balance": self.__balance,
            "account_type": self.account_type,
            "transactions": self.transactions,
            "customer_details": self.customer_details
        }

    @classmethod
    def from_dict(cls, data):

        account_type = data.get(
            "account_type",
            "Savings Account"
        )

        if account_type == "Savings Account":
            account_class = SavingsAccount
        else:
            account_class = CurrentAccount

        obj = account_class.__new__(account_class)

        obj.name = data["name"]
        obj.bank_name = data["bank_name"]
        obj.account_number = data["account_number"]

        obj._BankAccount__pin_hash = data["pin_hash"]

        obj._BankAccount__balance = float(
            data["balance"]
        )

        obj.transactions = data.get(
            "transactions",
            []
        )
        obj.customer_details = data.get(
            "customer_details",
            {}
        )

        return obj


# ==================================================
# 7. INHERITANCE
# ==================================================

class SavingsAccount(BankAccount):

    @property
    def account_type(self):
        return "Savings Account"


class CurrentAccount(BankAccount):

    @property
    def account_type(self):
        return "Current Account"


# ==================================================
# 8. JSON FILE HANDLING
# ==================================================

def load_accounts():

    if not JSON_FILE.exists():
        return {}

    try:

        with open(
            JSON_FILE,
            "r",
            encoding="utf-8"
        ) as file:

            data = json.load(file)

        accounts_data = {}

        for number, details in data.items():

            accounts_data[number] = (
                BankAccount.from_dict(details)
            )

        return accounts_data

    except (
        json.JSONDecodeError,
        OSError,
        KeyError,
        TypeError,
        ValueError
    ):

        st.error(
            "Unable to load account data."
        )

        return {}


def save_accounts():

    data = {
        number: account.to_dict()
        for number, account in accounts.items()
    }

    try:

        with open(
            JSON_FILE,
            "w",
            encoding="utf-8"
        ) as file:

            json.dump(
                data,
                file,
                indent=4
            )

    except OSError as error:

        st.error(
            f"File saving error: {error}"
        )


# ==================================================
# 9. GLOBAL ACCOUNTS
# ==================================================

accounts = load_accounts()


# ==================================================
# 10. CREATE ACCOUNT FUNCTION
# ==================================================

def create_account(
    name,
    bank_name,
    pin,
    account_type,
    customer_details
):

    name = name.strip()

    if not name:
        raise ValueError("Enter account holder name.")

    if len(pin) != 4 or not pin.isdigit():
        raise ValueError("PIN must contain exactly 4 digits.")

    personal = (customer_details or {}).get("personal") or {}
    kyc = (customer_details or {}).get("kyc") or {}
    email = str(personal.get("email", "")).strip().casefold()
    aadhaar = re.sub(r"\D", "", str(kyc.get("aadhaar_number", "")))
    pan = str(kyc.get("pan_number", "")).strip().upper()

    if email and email in get_existing_customer_values("email"):
        raise ValueError("This Gmail/Email address is already registered. Please use a different email address.")
    if aadhaar and aadhaar in get_existing_customer_values("aadhaar_number"):
        raise ValueError("This Aadhaar number is already registered. Please enter a different Aadhaar number.")
    if pan and pan in get_existing_customer_values("pan_number"):
        raise ValueError("This PAN Card number is already registered. Please enter a different PAN number.")

    account_number = str(randint(1000000000, 9999999999))

    while account_number in accounts:
        account_number = str(randint(1000000000, 9999999999))

    if account_type == "Savings Account":
        account = SavingsAccount(
            name, bank_name, account_number, pin,
            customer_details=customer_details
        )
    else:
        account = CurrentAccount(
            name, bank_name, account_number, pin,
            customer_details=customer_details
        )

    accounts[account_number] = account
    save_accounts()

    write_log(
        account,
        "Account Created",
        details="New account created successfully."
    )

    return account


def get_existing_customer_values(field_name):
    """Return normalized email/Aadhaar values already used by saved accounts."""
    existing = set()
    for saved_account in accounts.values():
        customer = saved_account.customer_details or {}
        personal = customer.get("personal") or {}
        kyc = customer.get("kyc") or {}

        if field_name == "email":
            value = personal.get("email") or customer.get("email") or ""
            value = str(value).strip().casefold()
        elif field_name == "aadhaar_number":
            value = kyc.get("aadhaar_number") or customer.get("aadhaar_number") or ""
            value = re.sub(r"\D", "", str(value))
        elif field_name == "pan_number":
            value = kyc.get("pan_number") or customer.get("pan_number") or ""
            value = str(value).strip().upper()
        else:
            continue

        if value:
            existing.add(value)
    return existing


def get_account(account_number):

    return accounts.get(account_number)


# ==================================================
# 12. SESSION STATE
# ==================================================

if "active_account_number" not in st.session_state:

    st.session_state.active_account_number = None


if "service_menu" not in st.session_state:

    st.session_state.service_menu = "🏠 Home"


if "last_created_account" not in st.session_state:

    st.session_state.last_created_account = None


if "redirect_home" not in st.session_state:

    st.session_state.redirect_home = False


if st.session_state.redirect_home:

    st.session_state.service_menu = "🏠 Home"

    st.session_state.redirect_home = False


account = get_account(
    st.session_state.active_account_number
)


# ==================================================
# 13. SIDEBAR
# ==================================================

st.sidebar.markdown(
    "<div style='text-align:center;padding:12px 4px 18px;'>"
    "<div style='font-size:42px;'>🏦</div>"
    "<div style='font-size:19px;font-weight:800;color:#F8FAFC;'>Vertex Digital Banking</div>"
    "<div style='font-size:11px;color:#8FAAC5;margin-top:4px;'>SECURE • SIMPLE • DIGITAL</div>"
    "</div>",
    unsafe_allow_html=True
)
st.sidebar.divider()

menu = st.sidebar.radio(
    "BANKING MENU",
    [
        "🏠 Home",
        "🆕 Create Account",
        "🔐 Login",
        "🔑 Change PIN",
        "💵 Deposit",
        "💸 Withdraw",
        "📊 Check Balance",
        "📜 Transaction History",
        "🚪 Logout"
    ],
    key="service_menu",
    label_visibility="collapsed"
)

st.sidebar.divider()
st.sidebar.caption("Vertex Digital Banking")
st.sidebar.caption("Python  •  Streamlit  •  JSON  •  Excel")


def go_to_service(service):
    st.session_state.service_menu = service


# ==================================================
# 14. ACCOUNT HEADER
# ==================================================

if account:

    with st.container(border=True):

        st.subheader(
            f"Welcome, {account.name}!"
        )

        st.write(
            f"**Bank:** {account.bank_name}"
        )

        st.write(
            f"**Account:** ****{account.account_number[-4:]}"
        )

        st.write(
            f"**Account Type:** {account.account_type}"
        )


# ==================================================
# 15. HOME PAGE
# ==================================================

if menu == "🏠 Home":

    top_left, login_col = st.columns([7, 1.1], vertical_alignment="center")
    with top_left:
        st.markdown(
            "<div style='font-size:25px;font-weight:800;color:#F8FAFC;'>🏦 Vertex Digital Banking</div>",
            unsafe_allow_html=True
        )
    with login_col:
        st.button("Login", key="home_login", on_click=go_to_service, args=("🔐 Login",))

    st.markdown(
        "<div style='padding:18px 0 10px;'>"
        "<div style='font-size:29px;font-weight:800;color:#F8FAFC;'>Welcome to "
        "<span style='color:#61C9EC;'>Vertex Digital Banking</span></div>"
        "<div style='font-size:14px;color:#AFC1D4;margin-top:5px;'>"
        "Your Trusted Partner for Smarter, Simpler & Secure Banking."
        "</div></div>",
        unsafe_allow_html=True
    )

    st.info("ℹ️  Please create an account or login to access banking services.")
    st.markdown("### Available Banking Services")

    service_cards = [
        ("🏦", "Create Bank Account", "Open a new bank account", "🆕 Create Account", "Create Account"),
        ("🔐", "Customer Login", "Securely access your account", "🔐 Login", "Customer Login"),
        ("🔑", "Change ATM PIN", "Update your account PIN", "🔑 Change PIN", "Change ATM PIN"),
        ("💵", "Deposit Money", "Add money to your account", "💵 Deposit", "Deposit Money"),
        ("💸", "Withdraw Money", "Withdraw from your account", "💸 Withdraw", "Withdraw Money"),
        ("💳", "Check Account Balance", "View your available balance", "📊 Check Balance", "Balance"),
        ("📜", "View Transaction History", "Review recent account activity", "📜 Transaction History", "Transaction History"),
    ]

    rows = [service_cards[:4], service_cards[4:]]
    for row_index, row_cards in enumerate(rows):
        cols = st.columns(4 if row_index == 0 else 3)
        for col, card in zip(cols, row_cards):
            icon, title, description, destination, button_label = card
            with col:
                with st.container(border=True):
                    st.markdown(
                        f"<div style='font-size:30px;margin-bottom:7px;'>{icon}</div>"
                        f"<div style='font-size:16px;font-weight:750;color:#F8FAFC;'>{title}</div>"
                        f"<div style='font-size:12px;color:#9FB5CB;min-height:34px;margin-top:5px;'>{description}</div>",
                        unsafe_allow_html=True
                    )
                    st.button(
                        button_label,
                        key=f"home_card_{row_index}_{title}",
                        on_click=go_to_service,
                        args=(destination,)
                    )

    st.caption("Demo banking application. Do not enter real Aadhaar, PAN, bank credentials, or money.")


# ==================================================
# 16. CREATE ACCOUNT
# ==================================================

elif menu == "🆕 Create Account":

    st.subheader("🆕 Create New Bank Account")
    st.write("Complete all four steps to open a demo bank account.")

    if "create_step" not in st.session_state:
        st.session_state.create_step = 1

    if "last_created_account" not in st.session_state:
        st.session_state.last_created_account = None

    step = st.session_state.create_step

    # Progress must stay between 0.0 and 1.0.
    # Step 5 means account creation is complete, so show 100%.
    progress_value = min(max(step, 0), 4) / 4
    st.progress(progress_value)

    if step == 5:
        st.caption("Account creation completed")
    else:
        st.caption(f"Step {step} of 4")

    # ACCOUNT CREATION COMPLETED
    if step == 5:
        st.success("Your account has already been created successfully.")
        st.info("The account creation form will not appear again automatically.")
        if st.button("Create Another Bank Account"):
            st.session_state.create_step = 1
            st.session_state.last_created_account = None
            st.session_state.saved_personal_details = {}
            st.session_state.saved_address_details = {}
            st.session_state.saved_kyc_details = {}
            st.rerun()

    # STEP 1: PERSONAL DETAILS
    elif step == 1:
        st.markdown("### 1. Personal Details")

        with st.form("personal_details_form"):
            st.text_input("Full Name", key="new_full_name")
            st.text_input("Father's Name", key="new_father_name")
            st.text_input("Mother's Name", key="new_mother_name")
            st.date_input("Date of Birth", key="new_dob")
            st.selectbox("Gender", ["Male", "Female", "Other"], key="new_gender")
            st.text_input("Mobile Number", max_chars=10, key="new_mobile")
            st.text_input("Email Address", key="new_email")
            st.selectbox("Marital Status", ["Single", "Married", "Other"], key="new_marital_status")

            if st.form_submit_button("Next: Address Details"):
                if not st.session_state.new_full_name.strip():
                    st.error("Please enter your full name.")
                elif not st.session_state.new_mobile.isdigit() or len(st.session_state.new_mobile) != 10:
                    st.error("Mobile number must contain exactly 10 digits.")
                elif not re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", st.session_state.new_email):
                    st.error("Please enter a valid email address.")
                elif st.session_state.new_email.strip().casefold() in get_existing_customer_values("email"):
                    st.error("This Gmail/Email address is already registered. Please use a different email address.")
                else:
                    # Save submitted personal details separately from widget state.
                    st.session_state.saved_personal_details = {
                        "full_name": st.session_state.get("new_full_name", "").strip(),
                        "father_name": st.session_state.get("new_father_name", "").strip(),
                        "mother_name": st.session_state.get("new_mother_name", "").strip(),
                        "dob": str(st.session_state.get("new_dob", "")),
                        "gender": st.session_state.get("new_gender", "Male"),
                        "mobile": st.session_state.get("new_mobile", ""),
                        "email": st.session_state.get("new_email", "").strip(),
                        "marital_status": st.session_state.get("new_marital_status", "Single")
                    }
                    st.session_state.create_step = 2
                    st.rerun()

    # STEP 2: ADDRESS DETAILS
    elif step == 2:
        st.markdown("### 2. Address Details")

        with st.form("address_details_form"):
            st.text_input("House Number", key="new_house_number")
            st.text_input("Street / Locality", key="new_locality")
            st.text_input("City", key="new_city")
            st.text_input("State", key="new_state")
            st.text_input("PIN Code", max_chars=6, key="new_postal_code")
            st.text_input("Country", key="new_country")

            col1, col2 = st.columns(2)
            back = col1.form_submit_button("Back")
            next_step = col2.form_submit_button("Next: KYC Details")

            if back:
                st.session_state.create_step = 1
                st.rerun()

            if next_step:
                if not st.session_state.new_city.strip() or not st.session_state.new_state.strip():
                    st.error("Please enter City and State.")
                elif not st.session_state.new_postal_code.isdigit() or len(st.session_state.new_postal_code) != 6:
                    st.error("PIN Code must contain exactly 6 digits.")
                else:
                    st.session_state.saved_address_details = {
                        "house_number": st.session_state.get("new_house_number", "").strip(),
                        "street_locality": st.session_state.get("new_locality", "").strip(),
                        "city": st.session_state.get("new_city", "").strip(),
                        "state": st.session_state.get("new_state", "").strip(),
                        "pin_code": st.session_state.get("new_postal_code", ""),
                        "country": st.session_state.get("new_country", "India").strip()
                    }
                    st.session_state.create_step = 3
                    st.rerun()

    # STEP 3: KYC DETAILS
    elif step == 3:
        st.markdown("### 3. KYC Details")
        st.warning("Demo project only. Do not enter real Aadhaar, PAN, or other sensitive information.")

        with st.form("kyc_details_form"):
            st.text_input("Aadhaar Number (12 digits)", max_chars=12, key="new_aadhaar")
            st.text_input("PAN Card Number", max_chars=10, key="new_pan")

            col1, col2 = st.columns(2)
            back = col1.form_submit_button("Back")
            next_step = col2.form_submit_button("Next: Bank Details")

            if back:
                st.session_state.create_step = 2
                st.rerun()

            if next_step:
                if not st.session_state.new_aadhaar.isdigit() or len(st.session_state.new_aadhaar) != 12:
                    st.error("Aadhaar Number must contain exactly 12 digits.")
                elif st.session_state.new_aadhaar in get_existing_customer_values("aadhaar_number"):
                    st.error("This Aadhaar number is already registered. Please enter a different Aadhaar number.")
                elif not re.match(r"^[A-Z]{5}[0-9]{4}[A-Z]$", st.session_state.new_pan.strip().upper()):
                    st.error("Enter a valid PAN format, e.g. ABCDE1234F.")
                elif st.session_state.new_pan.strip().upper() in get_existing_customer_values("pan_number"):
                    st.error("This PAN Card number is already registered. Please enter a different PAN number.")
                else:
                    st.session_state.saved_kyc_details = {
                        "aadhaar_number": st.session_state.get("new_aadhaar", ""),
                        "pan_number": st.session_state.get("new_pan", "").strip().upper()
                    }
                    st.session_state.create_step = 4
                    st.rerun()

    # STEP 4: BANK ACCOUNT DETAILS
    elif step == 4:
        st.markdown("### 4. Bank Account Details")

        # Bank and branch are outside the form so IFSC preview updates automatically.
        bank_name = st.selectbox(
            "Select Bank",
            [
                "Canara Bank",
                "State Bank of India",
                "HDFC Bank",
                "ICICI Bank",
                "Punjab National Bank",
                "Axis Bank"
            ],
            key="new_bank_name"
        )

        branch_name = st.text_input(
            "Branch Name",
            key="new_branch_name"
        )

        # DEMO ONLY: this creates a sample IFSC-shaped code, not a real bank IFSC.
        bank_prefixes = {
            "Canara Bank": "CNRB",
            "State Bank of India": "SBIN",
            "HDFC Bank": "HDFC",
            "ICICI Bank": "ICIC",
            "Punjab National Bank": "PUNB",
            "Axis Bank": "UTIB"
        }

        if branch_name.strip():
            branch_seed = f"{bank_name}|{branch_name.strip().lower()}"
            branch_code = int(hashlib.sha256(branch_seed.encode()).hexdigest()[:8], 16) % 900000 + 100000
            generated_ifsc = f"{bank_prefixes[bank_name]}0{branch_code}"
        else:
            generated_ifsc = "Enter branch name to generate IFSC"

        st.text_input(
            "IFSC Code (Automatically Generated - Demo)",
            value=generated_ifsc,
            disabled=True
        )
        st.caption("Demo project: this is a sample code in IFSC format, not a verified/usable bank IFSC. Real IFSC codes are assigned by banks.")

        with st.form("bank_details_form"):
            account_type = st.selectbox(
                "Account Type",
                ["Savings Account", "Current Account"],
                key="new_account_type"
            )
            opening_date = datetime.now().strftime("%Y-%m-%d")
            st.text_input("Opening Date (Automatic)", value=opening_date, disabled=True)
            st.text_input("Create 4-Digit ATM PIN", type="password", max_chars=4, key="new_pin")
            st.text_input("Confirm ATM PIN", type="password", max_chars=4, key="new_confirm_pin")

            col1, col2 = st.columns(2)
            back = col1.form_submit_button("Back")
            submitted = col2.form_submit_button("Create Bank Account")

            if back:
                st.session_state.create_step = 3
                st.rerun()

            if submitted:
                try:
                    if not branch_name.strip():
                        raise ValueError("Please enter Branch Name.")

                    if len(st.session_state.new_pin) != 4 or not st.session_state.new_pin.isdigit():
                        raise ValueError("ATM PIN must contain exactly 4 digits.")

                    if st.session_state.new_pin != st.session_state.new_confirm_pin:
                        raise ValueError("ATM PIN does not match.")

                    personal = st.session_state.get("saved_personal_details", {})
                    address = st.session_state.get("saved_address_details", {})
                    kyc = st.session_state.get("saved_kyc_details", {})

                    # Use the saved Step 1 value as the single source of truth.
                    account_holder_name = personal.get("full_name", "").strip()
                    if not account_holder_name:
                        raise ValueError(
                            "Full Name was not saved. Please go Back to Personal Details and enter the name again."
                        )

                    customer_details = {
                        "personal": personal,
                        "address": address,
                        "kyc": kyc,
                        "bank": {
                            "branch_name": branch_name.strip(),
                            "ifsc_code": generated_ifsc,
                            "opening_date": opening_date
                        }
                    }

                    new_account = create_account(
                        account_holder_name,
                        bank_name,
                        st.session_state.new_pin,
                        account_type,
                        customer_details
                    )

                    st.session_state.last_created_account = {
                        "name": new_account.name,
                        "bank": new_account.bank_name,
                        "number": new_account.account_number,
                        "type": new_account.account_type,
                        "details": customer_details
                    }

                    # Mark account creation as completed so Step 1 does not reopen
                    # every time the user visits the Create Account menu.
                    st.session_state.create_step = 5
                    # Clear only the saved step snapshots; keep the result visible.
                    st.session_state.saved_personal_details = {}
                    st.session_state.saved_address_details = {}
                    st.session_state.saved_kyc_details = {}
                    st.success("Bank Account Created Successfully!")
                    st.rerun()

                except ValueError as error:
                    st.error(str(error))
                except OSError as error:
                    st.error(f"File error: {error}")

    # Show account details only on the completed creation screen.
    # This prevents old account details from appearing before a new account is created.
    created = st.session_state.get("last_created_account")

    if st.session_state.get("create_step") == 5 and created is not None:
        st.divider()
        st.success("Your Bank Account Details")

        with st.container(border=True):
            st.subheader(f"Welcome, {created['name']}!")
            st.write(f"**Bank:** {created['bank']}")
            st.write(f"**Account Type:** {created['type']}")
            st.write(f"**Branch:** {created['details']['bank']['branch_name']}")
            st.write(f"**IFSC:** {created['details']['bank']['ifsc_code']}")
            st.write(f"**Opening Date:** {created['details']['bank']['opening_date']}")
            st.markdown("### Your Account Number")
            st.code(created["number"], language=None)
            st.info("Please save your account number. You will need it to login.")
            st.caption("Account information is saved in your local JSON file.")


elif menu == "🔐 Login":

    st.subheader("Customer Login")

    account_number = st.text_input(
        "Enter Account Number"
    )

    pin = st.text_input(
        "Enter ATM PIN",
        type="password",
        max_chars=4
    )

    if st.button("Login"):

        customer = get_account(account_number)

        if customer is None:

            st.error("Account not found.")

        elif len(pin) != 4 or not pin.isdigit():

            st.error(
                "Enter a valid 4-digit PIN."
            )

        elif customer.verify_pin(pin):

            st.session_state.active_account_number = (
                account_number
            )

            write_log(
                customer,
                "Login",
                details="Customer login successful."
            )

            save_accounts()

            st.success(
                "Login Successful!"
            )

            st.rerun()

        else:

            st.error("Incorrect PIN.")


# ==================================================
# 18. CHANGE PIN
# ==================================================

elif menu == "🔑 Change PIN":

    st.subheader("Change ATM PIN")

    if not account:

        st.warning("Please login first.")

    else:

        old_pin = st.text_input(
            "Enter Old PIN",
            type="password",
            max_chars=4
        )

        new_pin = st.text_input(
            "Enter New PIN",
            type="password",
            max_chars=4
        )

        confirm_pin = st.text_input(
            "Confirm New PIN",
            type="password",
            max_chars=4
        )

        if st.button("Change PIN"):

            if len(new_pin) != 4 or not new_pin.isdigit():

                st.error(
                    "New PIN must contain 4 digits."
                )

            elif new_pin != confirm_pin:

                st.error(
                    "New PIN does not match."
                )

            elif account.change_pin(
                old_pin,
                new_pin
            ):

                save_accounts()

                write_log(
                    account,
                    "PIN Changed",
                    details="ATM PIN changed successfully."
                )

                st.success(
                    "PIN Changed Successfully!"
                )

            else:

                st.error(
                    "Incorrect Old PIN."
                )


# ==================================================
# 19. DEPOSIT
# ==================================================

elif menu == "💵 Deposit":

    st.subheader("Deposit Money")

    if not account:

        st.warning("Please login first.")

    else:

        amount = st.number_input(
            "Enter Deposit Amount",
            min_value=0.0,
            step=1000.0
        )

        pin = st.text_input(
            "Enter ATM PIN",
            type="password",
            max_chars=4
        )

        if st.button("Deposit Money"):

            try:

                if len(pin) != 4 or not pin.isdigit():

                    raise ValueError(
                        "Enter valid 4-digit PIN."
                    )

                if not account.verify_pin(pin):

                    raise ValueError(
                        "Incorrect PIN."
                    )

                account.deposit(amount)

                save_accounts()

                write_log(
                    account,
                    "Deposit",
                    amount,
                    "Money deposited successfully."
                )

                st.success(
                    "Money Deposited Successfully!"
                )

                st.metric(
                    "Available Balance",
                    f"₹ {account.balance:,.2f}"
                )

            except ValueError as error:

                st.error(str(error))


# ==================================================
# 20. WITHDRAW
# ==================================================

elif menu == "💸 Withdraw":

    st.subheader("Withdraw Money")

    if not account:

        st.warning("Please login first.")

    else:

        amount = st.number_input(
            "Enter Withdrawal Amount",
            min_value=0.0,
            step=1000.0
        )

        pin = st.text_input(
            "Enter ATM PIN",
            type="password",
            max_chars=4
        )

        if st.button("Withdraw Money"):

            try:

                if len(pin) != 4 or not pin.isdigit():

                    raise ValueError(
                        "Enter valid 4-digit PIN."
                    )

                if not account.verify_pin(pin):

                    raise ValueError(
                        "Incorrect PIN."
                    )

                account.withdraw(amount)

                save_accounts()

                write_log(
                    account,
                    "Withdrawal",
                    amount,
                    "Money withdrawn successfully."
                )

                st.success(
                    "Withdrawal Successful!"
                )

                st.metric(
                    "Available Balance",
                    f"₹ {account.balance:,.2f}"
                )

            except ValueError as error:

                st.error(str(error))


# ==================================================
# 21. CHECK BALANCE
# ==================================================

elif menu == "📊 Check Balance":

    st.subheader(
        "Check Account Balance"
    )

    if not account:

        st.warning("Please login first.")

    else:

        pin = st.text_input(
            "Enter ATM PIN",
            type="password",
            max_chars=4
        )

        if st.button("View Balance"):

            if len(pin) != 4 or not pin.isdigit():

                st.error(
                    "Enter a valid 4-digit PIN."
                )

            elif account.verify_pin(pin):

                st.success(
                    "PIN Verified Successfully!"
                )

                with st.container(border=True):

                    st.subheader(
                        "💰 AVAILABLE BALANCE"
                    )

                    st.title(
                        f"₹ {account.balance:,.2f}"
                    )

                    st.divider()

                    st.write(
                        f"**Account Holder:** {account.name}"
                    )

                    st.write(
                        f"**Bank:** {account.bank_name}"
                    )

                    st.write(
                        f"**Account Number:** ****{account.account_number[-4:]}"
                    )

            else:

                st.error("Invalid PIN.")


# ==================================================
# 22. TRANSACTION HISTORY
# ==================================================

elif menu == "📜 Transaction History":

    st.subheader("Transaction History")

    if not account:

        st.warning("Please login first.")

    else:

        history = sorted(
            account.transactions,
            key=lambda x: x.get("date", ""),
            reverse=True
        )

        if history:
            st.dataframe(
                history,
                use_container_width=True,
                hide_index=True
            )
        else:
            st.info("No transactions available yet. Your Excel statement will still include Account Holder Details and an empty Transaction History sheet.")

        # Save and offer the same permanent account-holder-named Excel workbook.
        excel_path = get_account_excel_path(account)
        excel_path.parent.mkdir(parents=True, exist_ok=True)
        excel_data = create_account_statement_excel(account)
        excel_path.write_bytes(excel_data)

        # Clean up the old per-account CSV when an existing customer opens history.
        legacy_csv_path = ACCOUNT_CSV_FOLDER / (
            f"{safe_filename(account.name)}_{account.account_number}.csv"
        )
        if legacy_csv_path.exists():
            try:
                legacy_csv_path.unlink()
            except OSError:
                pass

        st.success(
            f"Excel statement ready: {excel_path.name}\n\n"
            "It contains two worksheets: Account Holder Details and Transaction History."
        )
        st.download_button(
            label="Download Account Statement (.xlsx) – 2 Worksheets",
            data=excel_data,
            file_name=excel_path.name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )


# ==================================================
# 23. LOGOUT
# ==================================================

elif menu == "🚪 Logout":

    if account:
        write_log(
            account,
            "Logout",
            details="Customer logged out."
        )
        save_accounts()
        st.success("Logged Out Successfully!")
    else:
        st.info("No customer is currently logged in.")

    # End the login session and clear the old account-creation preview.
    # The actual bank account remains safely stored in the JSON file.
    st.session_state.active_account_number = None
    st.session_state.last_created_account = None
    st.session_state.create_step = 1
    st.session_state.saved_personal_details = {}
    st.session_state.saved_address_details = {}
    st.session_state.saved_kyc_details = {}

    # Redirect on the next rerun before the sidebar widget is created.
    st.session_state.redirect_home = True
    st.rerun()


# ==================================================
# 24. FOOTER
# ==================================================

