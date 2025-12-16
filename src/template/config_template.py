
# --- VISUALS ---
FONTS = {
    "main": "Segoe UI"
}

COLORS = {
    "line": "#dfe6e9",
    "line_dark": "#b2bec3",
    "green": "#00b894",
    "red": "#d63031",
    "bg_header": "#f1f2f6",
    "bg_pending": "#fff3cd",
    "tab_trans": "#0984e3",
    "tab_config": "#6c5ce7",
    "tab_hidden": "#b2bec3",
    "header_text": "white",
    "header_bg": "#2d3436"
}

# --- DATA CATEGORIES ---
TX_TYPES = ["expense", "income"]

CATEGORIES_LIST = [
    "Savings ➞ Emergency Fund",
    "Savings ➞ Investments",
    "Savings ➞ Retirement",
    "Housing ➞ Rent/Mortgage",
    "Housing ➞ Utilities",
    "Housing ➞ Maintenance",
    "Housing ➞ Internet/Phone",
    "Food ➞ Groceries",
    "Food ➞ Restaurants",
    "Food ➞ Delivery",
    "Food ➞ Coffee",
    "Food ➞ Snacks",
    "Transport ➞ Gas/Fuel",
    "Transport ➞ Uber/Taxi",
    "Transport ➞ Public Transit",
    "Transport ➞ Car Maintenance",
    "Lifestyle ➞ Travel",
    "Lifestyle ➞ Hobbies",
    "Lifestyle ➞ Clothing",
    "Lifestyle ➞ Personal Care",
    "Health ➞ Pharmacy",
    "Health ➞ Doctors",
    "Health ➞ Insurance",
    "Subs ➞ Streaming",
    "Subs ➞ Software",
    "Subs ➞ Gym",
    "Income ➞ Salary",
    "Income ➞ Bonus",
    "Income ➞ Interest",
    "Income ➞ Refunds",
    "Financial ➞ Credit Card Payment",
    "Financial ➞ Bank Fees",
    "Other ➞ Unknown"
]
CATEGORIES_LIST.sort()

# --- INITIAL DATA ---
EXAMPLE_TRANS = {
    "date": ["2023-10-01", "2023-10-02"],
    "date_posted": ["2023-10-03", ""],
    "type": ["expense", "expense"],
    "category": ["Food ➞ Restaurants", "Food ➞ Groceries"],
    "account": ["amex_gold", "visa_blue"],
    "amount": [45.50, 120.00],
    "description": ["Team Lunch", "Weekly Groceries"]
}

EXAMPLE_CONFIG = {
    "account": ["amex_gold", "visa_blue", "debit_main", "cash"],
    "account_type": ["credit", "credit", "debit", "cash"],
    "credit_limit": [10000, 5000, 0, 0],
    "statement_day": [15, 28, None, None],
    "payment_due_day": [10, 23, None, None]
}