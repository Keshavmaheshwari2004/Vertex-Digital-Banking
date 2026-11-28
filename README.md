# 🏦 Vertex Digital Banking System

A Python-based Digital Banking application built using **Streamlit**. This project allows users to create bank accounts, log in, manage their ATM PIN, deposit and withdraw money, and download account statements in Excel format.

## 🚀 Features

- Create a New Bank Account
- Customer Login
- Change ATM PIN
- Deposit Money
- Withdraw Money
- View Transaction History
- Generate and Download Excel Account Statements
- Excel statement contains two worksheets:
  - Account Holder Details
  - Transaction History

## 🛠️ Technologies Used

- Python
- Streamlit
- JSON
- CSV
- OpenPyXL
- Git & GitHub

## 📂 Project Structure

```text
Vertex-Digital-Banking/
│
├── app.py
├── requirements.txt
├── README.md
├── .gitignore
└── data/
    └── ATM_Account_Statements/
```

## 💻 Installation and Run Locally

**1. Clone the repository**

```bash
git clone https://github.com/YOUR-USERNAME/Vertex-Digital-Banking.git
```

**2. Open the project folder**

```bash
cd Vertex-Digital-Banking
```

**3. Install dependencies**

```bash
pip install -r requirements.txt
```

**4. Run the application**

```bash
streamlit run app.py
```

## 📊 Excel Account Statement

The application generates downloadable Excel account statements (`.xlsx`) using OpenPyXL.

Each statement contains:
- Account Holder Details
- Transaction History

## 🌐 Deployment

This application can be deployed using Streamlit Community Cloud.

## ⚠️ Disclaimer

This project is developed for educational and demonstration purposes only. It is not a production-ready banking application. Do not enter real banking credentials, PINs, or personal financial information.

## 👨‍💻 Developer

**Keshav Maheshwari**

