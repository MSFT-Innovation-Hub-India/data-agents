"""
Indian Banking Demo Data Generator - COMPLETE VERSION
Generates realistic Indian banking data with 70,000+ entries across 22 interconnected tables
Bank: ABC Bank | Branch: Mumbai Main Branch (BR0001) | IFSC: ABCB0000001
"""

import pandas as pd
import random
import string
from datetime import datetime, timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
import warnings
warnings.filterwarnings('ignore')

# Set random seed for reproducibility
random.seed(42)

# ============== BANK CONFIGURATION ==============
BANK_NAME = "ABC Bank"
BANK_CODE = "ABCB"
BRANCH_CODE = "BR0001"
BRANCH_NAME = "Mumbai Main Branch"
IFSC_CODE = "ABCB0000001"

# ============== INDIAN DATA CONSTANTS ==============

INDIAN_FIRST_NAMES_MALE = [
    "Aarav", "Vivaan", "Aditya", "Vihaan", "Arjun", "Sai", "Reyansh", "Ayaan", "Krishna", "Ishaan",
    "Shaurya", "Atharv", "Advik", "Pranav", "Advaith", "Aarush", "Kabir", "Ritvik", "Anirudh", "Dhruv",
    "Harsh", "Rohan", "Rahul", "Vikram", "Amit", "Suresh", "Rajesh", "Mahesh", "Ganesh", "Ramesh",
    "Vijay", "Ajay", "Sanjay", "Pradeep", "Deepak", "Ashok", "Ravi", "Sunil", "Anil", "Manoj",
    "Pankaj", "Nikhil", "Sachin", "Gaurav", "Varun", "Karan", "Aryan", "Dev", "Yash", "Raj",
    "Mohit", "Sumit", "Ankit", "Vishal", "Kunal", "Manish", "Rakesh", "Dinesh", "Naresh", "Prakash"
]

INDIAN_FIRST_NAMES_FEMALE = [
    "Saanvi", "Aanya", "Aadhya", "Aaradhya", "Ananya", "Pari", "Anika", "Navya", "Angel", "Diya",
    "Myra", "Sara", "Iraa", "Ahana", "Anvi", "Prisha", "Riya", "Aarohi", "Anaya", "Pihu",
    "Priya", "Neha", "Pooja", "Shreya", "Divya", "Kavita", "Sunita", "Geeta", "Rekha", "Meena",
    "Nisha", "Asha", "Usha", "Sudha", "Madhu", "Manju", "Suman", "Kiran", "Jyoti", "Deepa"
]

INDIAN_LAST_NAMES = [
    "Sharma", "Verma", "Gupta", "Singh", "Kumar", "Patel", "Reddy", "Rao", "Nair", "Menon",
    "Iyer", "Iyengar", "Pillai", "Nambiar", "Joshi", "Kulkarni", "Deshmukh", "Patil", "Jadhav", "Shinde",
    "Pawar", "More", "Gaikwad", "Chavan", "Sawant", "Naik", "Agarwal", "Bansal", "Goel", "Jain",
    "Mukherjee", "Banerjee", "Chatterjee", "Ghosh", "Das", "Roy", "Mishra", "Tripathi", "Pandey", "Dubey"
]

LOCAL_CITIES = ["Mumbai", "Thane", "Navi Mumbai", "Kalyan", "Dombivli", "Panvel", "Vasai-Virar", "Mira-Bhayandar"]

INDIAN_CITIES = {
    "Maharashtra": ["Mumbai", "Pune", "Nagpur", "Thane", "Nashik"],
    "Karnataka": ["Bangalore", "Mysore", "Hubli", "Mangalore"],
    "Tamil Nadu": ["Chennai", "Coimbatore", "Madurai"],
    "Telangana": ["Hyderabad", "Warangal", "Nizamabad"],
    "Gujarat": ["Ahmedabad", "Surat", "Vadodara", "Rajkot"],
    "Delhi": ["New Delhi", "Delhi", "Dwarka", "Rohini"],
    "West Bengal": ["Kolkata", "Howrah", "Durgapur"],
    "Kerala": ["Thiruvananthapuram", "Kochi", "Kozhikode"],
    "Uttar Pradesh": ["Lucknow", "Kanpur", "Noida", "Ghaziabad"]
}

INDIAN_STATES = list(INDIAN_CITIES.keys())

OTHER_BANKS = [
    ("State Bank of India", "SBIN"), ("HDFC Bank", "HDFC"), ("ICICI Bank", "ICIC"),
    ("Axis Bank", "UTIB"), ("Kotak Mahindra Bank", "KKBK"), ("Punjab National Bank", "PUNB"),
    ("Bank of Baroda", "BARB"), ("Canara Bank", "CNRB"), ("Union Bank of India", "UBIN"),
    ("Yes Bank", "YESB"), ("IndusInd Bank", "INDB"), ("Federal Bank", "FDRL")
]

OCCUPATIONS = [
    "Software Engineer", "Doctor", "Teacher", "Business Owner", "Chartered Accountant", "Lawyer",
    "Government Employee", "Bank Employee", "Consultant", "Manager", "Engineer", "Architect",
    "Scientist", "Professor", "Pharmacist", "Marketing Executive", "Sales Manager", "HR Manager",
    "Data Analyst", "Project Manager", "Civil Engineer", "Entrepreneur", "Retired", "Homemaker"
]

MERCHANT_CATEGORIES = [
    "Grocery", "Restaurant", "Fuel Station", "E-commerce", "Electronics", "Fashion & Apparel",
    "Travel & Tourism", "Healthcare", "Education", "Entertainment", "Utilities", "Insurance",
    "Telecom", "Jewellery", "Home & Living", "Sports & Fitness"
]

MERCHANT_NAMES = [
    "Reliance Fresh", "Big Bazaar", "DMart", "More Supermarket", "Flipkart", "Amazon India",
    "Myntra", "Swiggy", "Zomato", "Uber", "Ola", "MakeMyTrip", "Croma", "Vijay Sales",
    "Tanishq", "Apollo Pharmacy", "IRCTC", "BookMyShow", "PVR Cinemas", "Dominos",
    "McDonalds", "KFC", "HP Petrol", "Indian Oil", "Bharat Petroleum", "Airtel", "Jio"
]

ISSUE_TYPES = [
    "Account Statement Request", "Cheque Book Request", "Card Replacement", "PIN Reset",
    "Transaction Dispute", "Loan Enquiry", "Account Update", "KYC Update", "Mobile Banking Issue",
    "Net Banking Issue", "ATM Card Issue", "Fund Transfer Failed", "Interest Rate Query",
    "Account Closure Request", "Nomination Update", "Address Change", "Locker Access Issue"
]

DOCUMENT_TYPES = [
    "Aadhaar Card", "PAN Card", "Passport", "Voter ID", "Driving License",
    "Electricity Bill", "Bank Statement", "Salary Slip", "IT Return", "Property Documents",
    "Business Registration", "GST Certificate", "Photograph", "Signature Specimen"
]

RELATIONSHIPS = ["Father", "Mother", "Spouse", "Son", "Daughter", "Brother", "Sister", "Other"]

# ============== HELPER FUNCTIONS ==============

def generate_pan():
    letters = string.ascii_uppercase
    return f"{random.choice(letters)}{random.choice(letters)}{random.choice(letters)}{random.choice('ABCFGHLJPT')}{random.choice(letters)}{random.randint(1000, 9999)}{random.choice(letters)}"

def generate_aadhaar_masked():
    return f"XXXX-XXXX-{random.randint(1000, 9999)}"

def generate_mobile():
    prefixes = ['98', '97', '96', '95', '94', '93', '91', '90', '89', '88', '87', '86', '85', '84', '83', '82', '81', '80', '79', '78', '77', '76']
    return f"+91-{random.choice(prefixes)}{random.randint(10000000, 99999999)}"

def generate_email(first_name, last_name):
    domains = ['gmail.com', 'yahoo.com', 'outlook.com', 'hotmail.com', 'rediffmail.com']
    separator = random.choice(['', '.', '_'])
    number = random.choice(['', str(random.randint(1, 999))])
    return f"{first_name.lower()}{separator}{last_name.lower()}{number}@{random.choice(domains)}"

def generate_address():
    house_types = ["Flat", "House", "Apartment", "Villa", "Plot"]
    street_names = ["MG Road", "Gandhi Nagar", "Nehru Street", "Park Street", "Lake View", "Green Park", 
                   "Shanti Nagar", "Sector", "Phase", "Block", "Layout", "Colony", "Enclave"]
    return f"{random.choice(house_types)} No. {random.randint(1, 500)}, {random.choice(street_names)} {random.randint(1, 25)}"

def generate_account_number():
    return ''.join([str(random.randint(0, 9)) for _ in range(random.randint(12, 14))])

def generate_card_number_masked():
    return f"XXXX-XXXX-XXXX-{random.randint(1000, 9999)}"

def generate_full_card_number():
    return ''.join([str(random.randint(0, 9)) for _ in range(16)])

def generate_ip():
    return f"{random.randint(1, 255)}.{random.randint(0, 255)}.{random.randint(0, 255)}.{random.randint(1, 255)}"

def generate_reference():
    return ''.join(random.choices(string.ascii_uppercase + string.digits, k=12))

def random_date(start_date, end_date):
    delta = end_date - start_date
    if delta.days <= 0:
        return start_date
    return start_date + timedelta(days=random.randint(0, delta.days))

def random_datetime(start_date, end_date):
    delta = end_date - start_date
    total_seconds = int(delta.total_seconds())
    if total_seconds <= 0:
        return start_date
    return start_date + timedelta(seconds=random.randint(0, total_seconds))

def generate_indian_name():
    gender = random.choice(["Male", "Female"])
    if gender == "Male":
        first_name = random.choice(INDIAN_FIRST_NAMES_MALE)
    else:
        first_name = random.choice(INDIAN_FIRST_NAMES_FEMALE)
    last_name = random.choice(INDIAN_LAST_NAMES)
    return f"{first_name} {last_name}", gender

# ============== DATA GENERATION FUNCTIONS ==============

def generate_branch_employee_data(num_employees=50):
    """Generate Branch & Employee Data for SINGLE BRANCH"""
    print("Generating Branch & Employee Data...")
    
    # SINGLE BRANCH
    branches = [{
        "Branch_Code": BRANCH_CODE,
        "Branch_Name": BRANCH_NAME,
        "Bank_Name": BANK_NAME,
        "IFSC_Code": IFSC_CODE,
        "City": "Mumbai",
        "State": "Maharashtra",
        "Region": "West",
        "Address": "ABC Bank Building, Nariman Point, Mumbai - 400021",
        "Phone": "+91-22-22001234",
        "Email": "mumbai.main@abcbank.com",
        "Branch_Manager_ID": "EMP00001",
        "Opening_Date": "2010-01-15",
        "Branch_Type": "Metro",
        "Is_Currency_Chest": "Yes",
        "Locker_Facility": "Yes",
        "Working_Hours": "10:00 AM - 4:00 PM"
    }]
    
    employees = []
    roles = ["Branch Manager", "Assistant Manager", "Relationship Manager", "Senior Teller", "Teller", 
             "Customer Service Executive", "Loan Officer", "Senior Loan Officer", "Operations Executive",
             "Compliance Officer", "IT Support", "Security Officer", "Cashier", "Back Office Executive"]
    
    departments = ["Retail Banking", "Corporate Banking", "Loans", "Operations", "Compliance", "IT", "Customer Service", "Cash"]
    
    for i in range(1, num_employees + 1):
        name, gender = generate_indian_name()
        
        if i == 1:
            role, dept = "Branch Manager", "Retail Banking"
        elif i == 2:
            role, dept = "Assistant Manager", "Retail Banking"
        elif i <= 10:
            role, dept = "Relationship Manager", "Retail Banking"
        else:
            role = random.choice(roles[4:])
            dept = random.choice(departments)
        
        joining_date = random_date(datetime(2010, 1, 1), datetime(2024, 12, 31))
        
        employees.append({
            "Employee_ID": f"EMP{str(i).zfill(5)}",
            "Employee_Name": name,
            "Gender": gender,
            "Role": role,
            "Department": dept,
            "Branch_Code": BRANCH_CODE,
            "Email": f"emp{str(i).zfill(5)}@abcbank.com",
            "Phone": generate_mobile(),
            "Joining_Date": joining_date.strftime("%Y-%m-%d"),
            "Reporting_To": "EMP00001" if i > 1 else "",
            "Employee_Status": "Active",
            "Performance_Rating": round(random.uniform(3.0, 5.0), 1)
        })
    
    return pd.DataFrame(branches), pd.DataFrame(employees)


def generate_customer_master_data(num_customers=3000, num_employees=50):
    """Generate Customer Master Data with all fields"""
    print("Generating Customer Master Data...")
    
    customers = []
    today = datetime.now()
    
    for i in range(1, num_customers + 1):
        gender = random.choice(["Male", "Female"])
        if gender == "Male":
            first_name = random.choice(INDIAN_FIRST_NAMES_MALE)
        else:
            first_name = random.choice(INDIAN_FIRST_NAMES_FEMALE)
        
        last_name = random.choice(INDIAN_LAST_NAMES)
        full_name = f"{first_name} {last_name}"
        
        # 85% from Mumbai area
        if random.random() < 0.85:
            city = random.choice(LOCAL_CITIES)
            state = "Maharashtra"
            postal_code = str(random.randint(400001, 400104))
        else:
            state = random.choice(INDIAN_STATES)
            city = random.choice(INDIAN_CITIES[state])
            postal_code = str(random.randint(100000, 999999))
        
        dob = random_date(datetime(1960, 1, 1), datetime(2003, 12, 31))
        age = (today - dob).days // 365
        
        customer_type = random.choices(["Individual", "Business"], weights=[92, 8])[0]
        
        # Income based on occupation and age
        occupation = random.choice(OCCUPATIONS)
        base_income = random.randint(300000, 5000000)
        if age > 45:
            base_income = int(base_income * 1.3)
        if occupation in ["Doctor", "Chartered Accountant", "Lawyer", "Business Owner"]:
            base_income = int(base_income * 1.5)
        
        onboarding_date = random_date(datetime(2010, 1, 1), today - timedelta(days=30))
        kyc_date = onboarding_date + timedelta(days=random.randint(0, 30))
        
        # Customer segment based on income
        if base_income >= 5000000:
            segment = "Ultra HNI"
        elif base_income >= 2500000:
            segment = "HNI"
        elif base_income >= 1000000:
            segment = "Mass Affluent"
        else:
            segment = "Mass"
        
        risk_profile = random.choices(["Low", "Medium", "High"], weights=[60, 30, 10])[0]
        nri_status = random.choices(["Yes", "No"], weights=[5, 95])[0]
        
        customers.append({
            "Customer_ID": f"CUST{str(i).zfill(7)}",
            "Full_Name": full_name,
            "Date_of_Birth": dob.strftime("%Y-%m-%d"),
            "Age": age,
            "Gender": gender,
            "Mobile_Number": generate_mobile(),
            "Alternate_Mobile": generate_mobile() if random.random() > 0.7 else "",
            "Email_ID": generate_email(first_name, last_name),
            "Address_Line1": generate_address(),
            "City": city,
            "State": state,
            "Country": "India",
            "Postal_Code": postal_code,
            "Aadhaar_Number": generate_aadhaar_masked(),
            "PAN_Number": generate_pan(),
            "KYC_Status": random.choices(["Verified", "Pending", "Expired"], weights=[85, 10, 5])[0],
            "KYC_Verified_Date": kyc_date.strftime("%Y-%m-%d") if random.random() > 0.1 else "",
            "Customer_Type": customer_type,
            "Nationality": "Indian",
            "Marital_Status": random.choice(["Single", "Married", "Divorced", "Widowed"]),
            "Occupation": occupation,
            "Employer_Name": f"{random.choice(['Tata', 'Reliance', 'Infosys', 'Wipro', 'HCL', 'TCS', 'Tech Mahindra', 'L&T', 'Bajaj', 'Mahindra'])} {random.choice(['Ltd', 'Industries', 'Technologies', 'Group'])}" if occupation not in ["Retired", "Homemaker", "Business Owner"] else "",
            "Annual_Income": base_income,
            "Customer_Segment": segment,
            "Risk_Profile": risk_profile,
            "NRI_Status": nri_status,
            "FATCA_Declaration_Date": onboarding_date.strftime("%Y-%m-%d") if nri_status == "No" else "",
            "Communication_Preference": random.choice(["SMS", "Email", "Both", "None"]),
            "Preferred_Language": random.choice(["English", "Hindi", "Marathi"]),
            "Customer_Onboarding_Date": onboarding_date.strftime("%Y-%m-%d"),
            "Relationship_Manager_ID": f"EMP{str(random.randint(3, min(10, num_employees))).zfill(5)}",
            "Total_Relationship_Value": 0,  # Will be calculated later
            "Customer_Status": random.choices(["Active", "Inactive", "Dormant"], weights=[90, 5, 5])[0],
            "Last_Interaction_Date": random_date(today - timedelta(days=180), today).strftime("%Y-%m-%d")
        })
    
    return pd.DataFrame(customers)


def generate_account_data(customer_df, num_accounts=5000):
    """Generate Account Data with all fields"""
    print("Generating Account Data...")
    
    accounts = []
    customer_ids = customer_df["Customer_ID"].tolist()
    today = datetime.now()
    
    # Each customer gets at least one account
    for idx, cust_id in enumerate(customer_ids):
        cust_onboarding = datetime.strptime(customer_df.iloc[idx]["Customer_Onboarding_Date"], "%Y-%m-%d")
        
        account_type = random.choices(["Savings", "Current"], weights=[80, 20])[0]
        opening_date = cust_onboarding + timedelta(days=random.randint(0, 7))
        
        balance = random.randint(5000, 5000000)
        min_balance = 10000 if account_type == "Savings" else 25000
        
        status = random.choices(["Active", "Dormant", "Frozen"], weights=[90, 8, 2])[0]
        
        accounts.append({
            "Account_Number": generate_account_number(),
            "Customer_ID": cust_id,
            "Account_Type": account_type,
            "Account_Subtype": "Regular" if account_type == "Savings" else "Business Current",
            "Account_Status": status,
            "Branch_Code": BRANCH_CODE,
            "IFSC_Code": IFSC_CODE,
            "Opening_Date": opening_date.strftime("%Y-%m-%d"),
            "Closing_Date": "",
            "Current_Balance": balance,
            "Available_Balance": int(balance * random.uniform(0.85, 1.0)),
            "Lien_Amount": 0,
            "Minimum_Balance_Required": min_balance,
            "Interest_Rate": round(random.uniform(2.5, 4.0), 2) if account_type == "Savings" else 0,
            "Last_Interest_Credit_Date": random_date(opening_date, today).strftime("%Y-%m-%d"),
            "Last_Transaction_Date": random_date(opening_date, today).strftime("%Y-%m-%d"),
            "Overdraft_Limit": random.choice([0, 10000, 25000, 50000, 100000]) if account_type == "Current" else 0,
            "Cheque_Book_Issued": random.choices(["Yes", "No"], weights=[70, 30])[0],
            "Debit_Card_Issued": random.choices(["Yes", "No"], weights=[85, 15])[0],
            "Internet_Banking_Enabled": random.choices(["Yes", "No"], weights=[80, 20])[0],
            "Mobile_Banking_Enabled": random.choices(["Yes", "No"], weights=[75, 25])[0],
            "SMS_Alert_Enabled": random.choices(["Yes", "No"], weights=[90, 10])[0],
            "Email_Alert_Enabled": random.choices(["Yes", "No"], weights=[70, 30])[0],
            "Joint_Account_Flag": random.choices(["Yes", "No"], weights=[15, 85])[0],
            "Mode_of_Operation": random.choice(["Single", "Either or Survivor", "Jointly"]) if random.random() > 0.85 else "Single",
            "TDS_Applicable": random.choices(["Yes", "No"], weights=[20, 80])[0],
            "Account_Nickname": ""
        })
    
    # Add more accounts to reach target
    remaining = num_accounts - len(accounts)
    for _ in range(remaining):
        cust_idx = random.randint(0, len(customer_ids) - 1)
        cust_id = customer_ids[cust_idx]
        cust_onboarding = datetime.strptime(customer_df.iloc[cust_idx]["Customer_Onboarding_Date"], "%Y-%m-%d")
        
        account_type = random.choices(["Savings", "Current"], weights=[60, 40])[0]
        opening_date = random_date(cust_onboarding, today - timedelta(days=30))
        
        balance = random.randint(5000, 3000000)
        status = random.choices(["Active", "Dormant", "Closed"], weights=[85, 10, 5])[0]
        
        closing_date = ""
        if status == "Closed":
            closing_date = random_date(opening_date + timedelta(days=30), today).strftime("%Y-%m-%d")
            balance = 0
        
        accounts.append({
            "Account_Number": generate_account_number(),
            "Customer_ID": cust_id,
            "Account_Type": account_type,
            "Account_Subtype": "Regular" if account_type == "Savings" else "Business Current",
            "Account_Status": status,
            "Branch_Code": BRANCH_CODE,
            "IFSC_Code": IFSC_CODE,
            "Opening_Date": opening_date.strftime("%Y-%m-%d"),
            "Closing_Date": closing_date,
            "Current_Balance": balance,
            "Available_Balance": int(balance * random.uniform(0.85, 1.0)),
            "Lien_Amount": 0,
            "Minimum_Balance_Required": 10000 if account_type == "Savings" else 25000,
            "Interest_Rate": round(random.uniform(2.5, 4.0), 2) if account_type == "Savings" else 0,
            "Last_Interest_Credit_Date": random_date(opening_date, today).strftime("%Y-%m-%d") if status != "Closed" else "",
            "Last_Transaction_Date": random_date(opening_date, today).strftime("%Y-%m-%d"),
            "Overdraft_Limit": random.choice([0, 10000, 25000]) if account_type == "Current" else 0,
            "Cheque_Book_Issued": random.choices(["Yes", "No"], weights=[60, 40])[0],
            "Debit_Card_Issued": random.choices(["Yes", "No"], weights=[75, 25])[0],
            "Internet_Banking_Enabled": random.choices(["Yes", "No"], weights=[70, 30])[0],
            "Mobile_Banking_Enabled": random.choices(["Yes", "No"], weights=[65, 35])[0],
            "SMS_Alert_Enabled": random.choices(["Yes", "No"], weights=[85, 15])[0],
            "Email_Alert_Enabled": random.choices(["Yes", "No"], weights=[60, 40])[0],
            "Joint_Account_Flag": random.choices(["Yes", "No"], weights=[10, 90])[0],
            "Mode_of_Operation": "Single",
            "TDS_Applicable": random.choices(["Yes", "No"], weights=[15, 85])[0],
            "Account_Nickname": ""
        })
    
    return pd.DataFrame(accounts)


def generate_fd_data(customer_df, account_df, num_fds=1500):
    """Generate Fixed Deposit Data"""
    print("Generating Fixed Deposit Data...")
    
    fds = []
    customer_ids = customer_df["Customer_ID"].tolist()
    today = datetime.now()
    
    # Create account lookup
    customer_accounts = {}
    for _, row in account_df.iterrows():
        cust_id = row["Customer_ID"]
        if cust_id not in customer_accounts:
            customer_accounts[cust_id] = []
        customer_accounts[cust_id].append(row["Account_Number"])
    
    fd_tenures = [7, 15, 30, 45, 60, 90, 120, 180, 270, 365, 540, 730, 1095, 1825]  # days
    
    for i in range(1, num_fds + 1):
        cust_idx = random.randint(0, len(customer_ids) - 1)
        cust_id = customer_ids[cust_idx]
        cust_onboarding = datetime.strptime(customer_df.iloc[cust_idx]["Customer_Onboarding_Date"], "%Y-%m-%d")
        
        linked_account = customer_accounts.get(cust_id, ["N/A"])[0]
        
        tenure_days = random.choice(fd_tenures)
        opening_date = random_date(max(cust_onboarding, datetime(2020, 1, 1)), today - timedelta(days=30))
        maturity_date = opening_date + timedelta(days=tenure_days)
        
        fd_amount = random.choice([25000, 50000, 100000, 200000, 500000, 1000000, 2500000, 5000000])
        
        # Interest rate based on tenure
        if tenure_days <= 90:
            interest_rate = round(random.uniform(4.0, 5.5), 2)
        elif tenure_days <= 365:
            interest_rate = round(random.uniform(5.5, 6.5), 2)
        else:
            interest_rate = round(random.uniform(6.5, 7.5), 2)
        
        # Senior citizen gets extra 0.5%
        if customer_df.iloc[cust_idx]["Age"] >= 60:
            interest_rate += 0.5
        
        # Calculate maturity amount
        years = tenure_days / 365
        maturity_amount = int(fd_amount * (1 + interest_rate/100) ** years)
        
        if maturity_date < today:
            status = random.choices(["Matured", "Renewed", "Premature_Closed"], weights=[50, 40, 10])[0]
        else:
            status = "Active"
        
        fds.append({
            "FD_ID": f"FD{str(i).zfill(8)}",
            "Customer_ID": cust_id,
            "Linked_Account_Number": linked_account,
            "FD_Amount": fd_amount,
            "Interest_Rate": interest_rate,
            "Tenure_Days": tenure_days,
            "Opening_Date": opening_date.strftime("%Y-%m-%d"),
            "Maturity_Date": maturity_date.strftime("%Y-%m-%d"),
            "Maturity_Amount": maturity_amount,
            "Interest_Payout_Frequency": random.choice(["Monthly", "Quarterly", "At_Maturity"]),
            "Interest_Payout_Account": linked_account,
            "Auto_Renewal_Flag": random.choices(["Yes", "No"], weights=[60, 40])[0],
            "FD_Status": status,
            "Premature_Closure_Date": random_date(opening_date + timedelta(days=30), maturity_date).strftime("%Y-%m-%d") if status == "Premature_Closed" else "",
            "Penalty_Amount": int(fd_amount * 0.01) if status == "Premature_Closed" else 0,
            "TDS_Deducted": random.choices(["Yes", "No"], weights=[30, 70])[0],
            "Form_15G_15H_Submitted": random.choices(["Yes", "No"], weights=[40, 60])[0],
            "Loan_Against_FD": random.choices(["Yes", "No"], weights=[10, 90])[0]
        })
    
    return pd.DataFrame(fds)


def generate_debit_card_data(customer_df, account_df, num_cards=4000):
    """Generate Debit Card Data"""
    print("Generating Debit Card Data...")
    
    cards = []
    today = datetime.now()
    
    # Get accounts with debit cards issued
    eligible_accounts = account_df[account_df["Debit_Card_Issued"] == "Yes"][["Account_Number", "Customer_ID", "Opening_Date"]].to_dict('records')
    
    card_types = ["Classic", "Gold", "Platinum", "Business"]
    card_networks = ["Visa", "MasterCard", "RuPay"]
    
    for i in range(1, min(num_cards + 1, len(eligible_accounts) + 1)):
        acc = eligible_accounts[i - 1] if i <= len(eligible_accounts) else random.choice(eligible_accounts)
        
        acc_opening = datetime.strptime(acc["Opening_Date"], "%Y-%m-%d")
        issue_date = acc_opening + timedelta(days=random.randint(1, 14))
        expiry_date = issue_date + timedelta(days=365 * random.randint(3, 5))
        
        card_type = random.choices(card_types, weights=[40, 35, 20, 5])[0]
        
        # Limits based on card type
        if card_type == "Platinum":
            atm_limit = random.choice([50000, 100000, 150000])
            pos_limit = random.choice([200000, 300000, 500000])
            online_limit = random.choice([100000, 200000, 300000])
        elif card_type == "Gold":
            atm_limit = random.choice([25000, 50000, 75000])
            pos_limit = random.choice([100000, 150000, 200000])
            online_limit = random.choice([50000, 100000, 150000])
        else:
            atm_limit = random.choice([10000, 25000, 40000])
            pos_limit = random.choice([50000, 75000, 100000])
            online_limit = random.choice([25000, 50000, 75000])
        
        status = "Active" if expiry_date > today else "Expired"
        if status == "Active" and random.random() < 0.05:
            status = random.choice(["Blocked", "Hot_Listed"])
        
        cards.append({
            "Debit_Card_ID": f"DC{str(i).zfill(8)}",
            "Card_Number": generate_card_number_masked(),
            "Account_Number": acc["Account_Number"],
            "Customer_ID": acc["Customer_ID"],
            "Card_Type": card_type,
            "Card_Network": random.choices(card_networks, weights=[35, 35, 30])[0],
            "Issue_Date": issue_date.strftime("%Y-%m-%d"),
            "Expiry_Date": expiry_date.strftime("%Y-%m-%d"),
            "Card_Status": status,
            "Daily_ATM_Limit": atm_limit,
            "Daily_POS_Limit": pos_limit,
            "Daily_Online_Limit": online_limit,
            "International_Usage_Flag": random.choices(["Enabled", "Disabled"], weights=[40, 60])[0],
            "Contactless_Enabled": random.choices(["Yes", "No"], weights=[70, 30])[0],
            "PIN_Set": "Yes",
            "Last_PIN_Change_Date": random_date(issue_date, today).strftime("%Y-%m-%d"),
            "Last_Used_Date": random_date(issue_date, today).strftime("%Y-%m-%d") if status == "Active" else "",
            "Linked_to_UPI": random.choices(["Yes", "No"], weights=[80, 20])[0]
        })
    
    return pd.DataFrame(cards)


def generate_nominee_data(customer_df, account_df, fd_df, loan_df=None):
    """Generate Nominee Data for accounts, FDs, and loans"""
    print("Generating Nominee Data...")
    
    nominees = []
    counter = 1
    
    # Nominees for accounts
    for _, acc in account_df.iterrows():
        if random.random() < 0.75:  # 75% accounts have nominees
            name, _ = generate_indian_name()
            nominees.append({
                "Nominee_ID": f"NOM{str(counter).zfill(8)}",
                "Entity_Type": "Account",
                "Entity_ID": acc["Account_Number"],
                "Customer_ID": acc["Customer_ID"],
                "Nominee_Name": name,
                "Relationship": random.choice(RELATIONSHIPS),
                "Nominee_DOB": random_date(datetime(1960, 1, 1), datetime(2005, 12, 31)).strftime("%Y-%m-%d"),
                "Nominee_Address": generate_address() + ", Mumbai",
                "Nominee_Phone": generate_mobile(),
                "Percentage_Share": 100,
                "Is_Minor": "No",
                "Guardian_Name": "",
                "Nomination_Date": acc["Opening_Date"],
                "Nomination_Status": "Active"
            })
            counter += 1
    
    # Nominees for FDs
    for _, fd in fd_df.iterrows():
        if random.random() < 0.85:  # 85% FDs have nominees
            name, _ = generate_indian_name()
            nominees.append({
                "Nominee_ID": f"NOM{str(counter).zfill(8)}",
                "Entity_Type": "Fixed_Deposit",
                "Entity_ID": fd["FD_ID"],
                "Customer_ID": fd["Customer_ID"],
                "Nominee_Name": name,
                "Relationship": random.choice(RELATIONSHIPS),
                "Nominee_DOB": random_date(datetime(1960, 1, 1), datetime(2005, 12, 31)).strftime("%Y-%m-%d"),
                "Nominee_Address": generate_address() + ", Mumbai",
                "Nominee_Phone": generate_mobile(),
                "Percentage_Share": 100,
                "Is_Minor": "No",
                "Guardian_Name": "",
                "Nomination_Date": fd["Opening_Date"],
                "Nomination_Status": "Active"
            })
            counter += 1
    
    return pd.DataFrame(nominees)


def generate_beneficiary_data(customer_df, num_beneficiaries=6000):
    """Generate Beneficiary Master Data"""
    print("Generating Beneficiary Data...")
    
    beneficiaries = []
    customer_ids = customer_df["Customer_ID"].tolist()
    today = datetime.now()
    
    for i in range(1, num_beneficiaries + 1):
        cust_id = random.choice(customer_ids)
        name, _ = generate_indian_name()
        
        bank = random.choice(OTHER_BANKS)
        
        added_date = random_date(datetime(2020, 1, 1), today)
        
        beneficiaries.append({
            "Beneficiary_ID": f"BEN{str(i).zfill(8)}",
            "Customer_ID": cust_id,
            "Beneficiary_Name": name,
            "Beneficiary_Nickname": name.split()[0],
            "Account_Number": generate_account_number(),
            "IFSC_Code": f"{bank[1]}0{str(random.randint(1, 9999)).zfill(6)}",
            "Bank_Name": bank[0],
            "Account_Type": random.choice(["Savings", "Current"]),
            "Beneficiary_Type": random.choice(["Individual", "Corporate"]),
            "Mobile_Number": generate_mobile(),
            "Email_ID": generate_email(name.split()[0], name.split()[1]),
            "Added_Date": added_date.strftime("%Y-%m-%d"),
            "Verified_Date": (added_date + timedelta(hours=random.randint(1, 48))).strftime("%Y-%m-%d"),
            "Verification_Mode": random.choice(["Penny_Drop", "NPCI_Validation", "Manual"]),
            "Is_Verified": random.choices(["Yes", "No"], weights=[95, 5])[0],
            "Daily_Transfer_Limit": random.choice([100000, 200000, 500000, 1000000]),
            "Is_Active": random.choices(["Yes", "No"], weights=[90, 10])[0],
            "Last_Transfer_Date": random_date(added_date, today).strftime("%Y-%m-%d") if random.random() > 0.3 else ""
        })
    
    return pd.DataFrame(beneficiaries)


def generate_standing_instructions(customer_df, account_df, num_instructions=1000):
    """Generate Standing Instructions / Auto-Pay Data"""
    print("Generating Standing Instructions Data...")
    
    instructions = []
    today = datetime.now()
    
    # Create account lookup
    customer_accounts = {}
    for _, row in account_df.iterrows():
        cust_id = row["Customer_ID"]
        if cust_id not in customer_accounts:
            customer_accounts[cust_id] = []
        customer_accounts[cust_id].append(row["Account_Number"])
    
    biller_categories = {
        "Utility": ["MSEB Electricity", "Mahanagar Gas", "Tata Power", "BEST", "MTNL"],
        "Insurance": ["LIC Premium", "ICICI Prudential", "HDFC Life", "Max Life", "SBI Life"],
        "Loan_EMI": ["Home Loan EMI", "Car Loan EMI", "Personal Loan EMI", "Education Loan EMI"],
        "Investment": ["SIP - Mutual Fund", "RD Installment", "PPF Contribution", "NPS Contribution"],
        "Subscription": ["Netflix", "Amazon Prime", "Hotstar", "Spotify", "Newspaper"],
        "Rent": ["House Rent", "Office Rent", "Shop Rent"]
    }
    
    frequencies = ["Monthly", "Quarterly", "Half_Yearly", "Yearly", "Weekly"]
    
    for i in range(1, num_instructions + 1):
        cust_id = random.choice(list(customer_accounts.keys()))
        from_account = customer_accounts[cust_id][0]
        
        category = random.choice(list(biller_categories.keys()))
        biller = random.choice(biller_categories[category])
        
        frequency = random.choices(frequencies, weights=[60, 15, 10, 10, 5])[0]
        
        if category == "Loan_EMI":
            amount = random.choice([10000, 15000, 20000, 25000, 30000, 50000])
        elif category == "Investment":
            amount = random.choice([1000, 2000, 5000, 10000, 25000])
        elif category == "Rent":
            amount = random.choice([15000, 20000, 25000, 30000, 50000])
        elif category == "Utility":
            amount = random.randint(500, 5000)
        elif category == "Insurance":
            amount = random.choice([5000, 10000, 25000, 50000])
        else:
            amount = random.choice([199, 299, 499, 999, 1499])
        
        start_date = random_date(datetime(2022, 1, 1), today - timedelta(days=60))
        end_date = start_date + timedelta(days=365 * random.randint(1, 5))
        
        # Calculate next execution
        if frequency == "Monthly":
            next_exec = datetime(today.year, today.month, random.randint(1, 28))
            if next_exec < today:
                next_exec = datetime(today.year, today.month + 1 if today.month < 12 else 1, random.randint(1, 28))
        else:
            next_exec = random_date(today, today + timedelta(days=90))
        
        status = "Active" if end_date > today else "Expired"
        if status == "Active" and random.random() < 0.1:
            status = random.choice(["Paused", "Cancelled"])
        
        instructions.append({
            "SI_ID": f"SI{str(i).zfill(8)}",
            "Customer_ID": cust_id,
            "From_Account": from_account,
            "To_Account_Biller": generate_account_number() if category in ["Rent", "Loan_EMI"] else f"BILLER_{biller.replace(' ', '_').upper()}",
            "Biller_Name": biller,
            "Biller_Category": category,
            "Amount": amount,
            "Frequency": frequency,
            "Execution_Day": random.randint(1, 28),
            "Start_Date": start_date.strftime("%Y-%m-%d"),
            "End_Date": end_date.strftime("%Y-%m-%d"),
            "Next_Execution_Date": next_exec.strftime("%Y-%m-%d") if status == "Active" else "",
            "Last_Execution_Date": random_date(start_date, today).strftime("%Y-%m-%d"),
            "Last_Execution_Status": random.choices(["Success", "Failed"], weights=[92, 8])[0],
            "Total_Executions": random.randint(1, 36),
            "Failed_Count": random.randint(0, 3),
            "SI_Status": status,
            "Created_Date": start_date.strftime("%Y-%m-%d"),
            "Created_By": "Customer" if random.random() > 0.2 else "Bank"
        })
    
    return pd.DataFrame(instructions)


def generate_transaction_data(account_df, customer_df, num_transactions=15000):
    """Generate Transaction Data with all fields"""
    print("Generating Transaction Data...")
    
    transactions = []
    account_numbers = account_df["Account_Number"].tolist()
    account_to_customer = dict(zip(account_df["Account_Number"], account_df["Customer_ID"]))
    account_to_balance = dict(zip(account_df["Account_Number"], account_df["Current_Balance"]))
    
    today = datetime.now()
    channels = ["UPI", "NEFT", "RTGS", "ATM", "Branch", "Cheque", "IMPS", "POS", "Net_Banking", "Mobile_Banking"]
    channel_weights = [30, 12, 5, 12, 8, 5, 8, 10, 5, 5]
    
    for i in range(1, num_transactions + 1):
        account = random.choice(account_numbers)
        customer_id = account_to_customer[account]
        balance = account_to_balance.get(account, 50000)
        
        trans_datetime = random_datetime(datetime(2024, 1, 1), today)
        trans_type = random.choices(["Debit", "Credit"], weights=[55, 45])[0]
        channel = random.choices(channels, weights=channel_weights)[0]
        
        # Amount based on channel
        if channel == "RTGS":
            amount = random.randint(200000, 5000000)
        elif channel == "NEFT":
            amount = random.randint(10000, 500000)
        elif channel == "UPI":
            amount = random.randint(100, 100000)
        elif channel == "ATM":
            amount = random.choice([500, 1000, 2000, 5000, 10000, 20000])
        elif channel == "POS":
            amount = random.randint(100, 50000)
        else:
            amount = random.randint(500, 200000)
        
        status = random.choices(["Success", "Failed", "Reversed", "Pending"], weights=[92, 5, 2, 1])[0]
        
        # Counterparty
        counterparty_account = generate_account_number() if trans_type == "Debit" else ""
        counterparty_bank = random.choice(OTHER_BANKS)[0] if counterparty_account else ""
        
        merchant = ""
        merchant_category = ""
        if channel in ["UPI", "POS"] and trans_type == "Debit":
            merchant = random.choice(MERCHANT_NAMES)
            merchant_category = random.choice(MERCHANT_CATEGORIES)
        
        # Location - primarily Mumbai area
        if random.random() < 0.85:
            city = random.choice(LOCAL_CITIES)
            state = "Maharashtra"
        else:
            state = random.choice(INDIAN_STATES)
            city = random.choice(INDIAN_CITIES[state])
        
        # Calculate balance after transaction
        if trans_type == "Debit":
            balance_after = balance - amount
        else:
            balance_after = balance + amount
        
        # Charges
        charges = 0
        if channel == "NEFT" and amount > 200000:
            charges = 25
        elif channel == "RTGS":
            charges = 50 if amount < 500000 else 0
        
        transactions.append({
            "Transaction_ID": f"TXN{str(i).zfill(10)}",
            "Account_Number": account,
            "Customer_ID": customer_id,
            "Transaction_Date": trans_datetime.strftime("%Y-%m-%d"),
            "Transaction_Time": trans_datetime.strftime("%H:%M:%S"),
            "Value_Date": trans_datetime.strftime("%Y-%m-%d"),
            "Transaction_Type": trans_type,
            "Channel": channel,
            "Amount": amount,
            "Currency": "INR",
            "Balance_After_Transaction": max(0, balance_after),
            "Transaction_Status": status,
            "Counterparty_Account": counterparty_account,
            "Counterparty_Bank": counterparty_bank,
            "Counterparty_Name": f"{random.choice(INDIAN_FIRST_NAMES_MALE + INDIAN_FIRST_NAMES_FEMALE)} {random.choice(INDIAN_LAST_NAMES)}" if counterparty_account else "",
            "Merchant_Name": merchant,
            "Merchant_Category": merchant_category,
            "Reference_Number": generate_reference(),
            "UTR_Number": f"ABCB{trans_datetime.strftime('%Y%m%d')}{str(random.randint(100000, 999999))}" if channel in ["NEFT", "RTGS", "IMPS"] else "",
            "Description": f"{trans_type} via {channel}" + (f" at {merchant}" if merchant else ""),
            "Location": f"{city}, {state}",
            "Device_ID": f"DEV{random.randint(100000, 999999)}" if channel in ["UPI", "ATM", "POS", "Mobile_Banking"] else "",
            "IP_Address": generate_ip() if channel in ["UPI", "NEFT", "RTGS", "IMPS", "Net_Banking", "Mobile_Banking"] else "",
            "Charges_Applied": charges,
            "GST_on_Charges": round(charges * 0.18, 2),
            "Remarks": ""
        })
    
    return pd.DataFrame(transactions)


def generate_loan_data(customer_df, num_loans=2000):
    """Generate Loan Data with all fields"""
    print("Generating Loan Data...")
    
    loans = []
    customer_ids = customer_df["Customer_ID"].tolist()
    today = datetime.now()
    
    loan_types = ["Home", "Personal", "Auto", "Education", "Gold", "Business", "Loan_Against_Property", "Two_Wheeler"]
    loan_weights = [20, 25, 15, 10, 10, 8, 7, 5]
    
    for i in range(1, num_loans + 1):
        cust_idx = random.randint(0, len(customer_ids) - 1)
        cust_id = customer_ids[cust_idx]
        cust_onboarding = datetime.strptime(customer_df.iloc[cust_idx]["Customer_Onboarding_Date"], "%Y-%m-%d")
        
        loan_type = random.choices(loan_types, weights=loan_weights)[0]
        
        # Loan parameters based on type
        if loan_type == "Home":
            loan_amount = random.randint(2000000, 50000000)
            tenure = random.choice([120, 180, 240, 300, 360])
            interest_rate = round(random.uniform(8.0, 10.5), 2)
            collateral = "Property"
            processing_fee_pct = 0.5
        elif loan_type == "Personal":
            loan_amount = random.randint(100000, 2500000)
            tenure = random.choice([12, 24, 36, 48, 60])
            interest_rate = round(random.uniform(10.5, 16.0), 2)
            collateral = ""
            processing_fee_pct = 2.0
        elif loan_type == "Auto":
            loan_amount = random.randint(300000, 3000000)
            tenure = random.choice([36, 48, 60, 72, 84])
            interest_rate = round(random.uniform(7.5, 11.0), 2)
            collateral = "Vehicle"
            processing_fee_pct = 1.0
        elif loan_type == "Education":
            loan_amount = random.randint(500000, 5000000)
            tenure = random.choice([60, 84, 120, 180])
            interest_rate = round(random.uniform(8.0, 12.0), 2)
            collateral = ""
            processing_fee_pct = 0.5
        elif loan_type == "Gold":
            loan_amount = random.randint(50000, 1000000)
            tenure = random.choice([6, 12, 24, 36])
            interest_rate = round(random.uniform(7.0, 10.0), 2)
            collateral = "Gold"
            processing_fee_pct = 0.25
        elif loan_type == "Loan_Against_Property":
            loan_amount = random.randint(1000000, 20000000)
            tenure = random.choice([60, 120, 180, 240])
            interest_rate = round(random.uniform(9.0, 12.0), 2)
            collateral = "Property"
            processing_fee_pct = 1.0
        elif loan_type == "Two_Wheeler":
            loan_amount = random.randint(50000, 300000)
            tenure = random.choice([12, 24, 36, 48])
            interest_rate = round(random.uniform(9.0, 15.0), 2)
            collateral = "Vehicle"
            processing_fee_pct = 1.5
        else:  # Business
            loan_amount = random.randint(500000, 10000000)
            tenure = random.choice([36, 60, 84, 120])
            interest_rate = round(random.uniform(9.0, 14.0), 2)
            collateral = random.choice(["Property", "Inventory", "Equipment"])
            processing_fee_pct = 1.0
        
        # Calculate EMI
        monthly_rate = interest_rate / 12 / 100
        emi = int(loan_amount * monthly_rate * ((1 + monthly_rate) ** tenure) / (((1 + monthly_rate) ** tenure) - 1))
        
        application_date = random_date(max(cust_onboarding, datetime(2018, 1, 1)), today - timedelta(days=120))
        sanction_date = application_date + timedelta(days=random.randint(7, 30))
        disbursement_date = sanction_date + timedelta(days=random.randint(1, 14))
        first_emi_date = disbursement_date + timedelta(days=30)
        maturity_date = disbursement_date + timedelta(days=tenure * 30)
        
        # Calculate outstanding based on time elapsed
        months_elapsed = min((today - disbursement_date).days // 30, tenure)
        emis_paid = months_elapsed
        principal_paid_ratio = months_elapsed / tenure if tenure > 0 else 0
        outstanding = int(loan_amount * (1 - principal_paid_ratio * 0.8))
        emis_overdue = 0
        dpd = 0
        
        status = "Active"
        if maturity_date < today:
            status = random.choices(["Closed", "NPA"], weights=[90, 10])[0]
            outstanding = 0 if status == "Closed" else outstanding
        elif random.random() < 0.03:
            status = "NPA"
            emis_overdue = random.randint(3, 6)
            dpd = emis_overdue * 30
        elif random.random() < 0.05:
            emis_overdue = random.randint(1, 2)
            dpd = emis_overdue * 30
        
        loans.append({
            "Loan_ID": f"LN{str(i).zfill(8)}",
            "Customer_ID": cust_id,
            "Loan_Type": loan_type,
            "Application_Date": application_date.strftime("%Y-%m-%d"),
            "Sanction_Date": sanction_date.strftime("%Y-%m-%d"),
            "Loan_Amount": loan_amount,
            "Sanctioned_Amount": loan_amount,
            "Disbursed_Amount": int(loan_amount * random.uniform(0.95, 1.0)),
            "Interest_Rate": interest_rate,
            "Interest_Type": random.choice(["Floating", "Fixed"]),
            "Tenure_Months": tenure,
            "EMI_Amount": emi,
            "EMI_Due_Date": random.randint(1, 28),
            "First_EMI_Date": first_emi_date.strftime("%Y-%m-%d"),
            "Disbursement_Date": disbursement_date.strftime("%Y-%m-%d"),
            "Maturity_Date": maturity_date.strftime("%Y-%m-%d"),
            "Outstanding_Principal": outstanding,
            "Outstanding_Interest": int(outstanding * monthly_rate * emis_overdue) if emis_overdue > 0 else 0,
            "Total_Outstanding": outstanding + int(outstanding * monthly_rate * emis_overdue) if emis_overdue > 0 else outstanding,
            "EMIs_Paid": emis_paid,
            "EMIs_Remaining": max(0, tenure - emis_paid),
            "EMIs_Overdue": emis_overdue,
            "Days_Past_Due": dpd,
            "Loan_Status": status,
            "Collateral_Type": collateral,
            "Collateral_Value": int(loan_amount * random.uniform(1.1, 1.5)) if collateral else 0,
            "Collateral_Description": f"{collateral} - {random.choice(['Residential', 'Commercial', 'Industrial'])}" if collateral == "Property" else collateral,
            "Processing_Fee": int(loan_amount * processing_fee_pct / 100),
            "Insurance_Premium": int(loan_amount * 0.005) if random.random() > 0.4 else 0,
            "Moratorium_Period_Months": random.choice([0, 3, 6]) if loan_type == "Education" else 0,
            "Credit_Score_At_Sanction": random.randint(650, 850),
            "Prepayment_Allowed": random.choices(["Yes", "No"], weights=[80, 20])[0],
            "Prepayment_Penalty_Pct": round(random.uniform(2, 4), 1) if random.random() > 0.5 else 0,
            "Restructured_Flag": random.choices(["Yes", "No"], weights=[5, 95])[0],
            "Loan_Officer_ID": f"EMP{str(random.randint(11, 20)).zfill(5)}"
        })
    
    return pd.DataFrame(loans)


def generate_guarantor_data(loan_df):
    """Generate Guarantor Data for loans"""
    print("Generating Guarantor Data...")
    
    guarantors = []
    counter = 1
    
    # Loans that typically need guarantors
    for _, loan in loan_df.iterrows():
        if loan["Loan_Type"] in ["Personal", "Education", "Business"] and random.random() < 0.6:
            name, gender = generate_indian_name()
            
            guarantors.append({
                "Guarantor_ID": f"GRT{str(counter).zfill(6)}",
                "Loan_ID": loan["Loan_ID"],
                "Customer_ID": loan["Customer_ID"],
                "Guarantor_Name": name,
                "Guarantor_PAN": generate_pan(),
                "Guarantor_Aadhaar": generate_aadhaar_masked(),
                "Relationship_With_Borrower": random.choice(["Father", "Mother", "Spouse", "Sibling", "Friend", "Business_Partner"]),
                "Guarantor_Occupation": random.choice(OCCUPATIONS),
                "Guarantor_Annual_Income": random.randint(300000, 2000000),
                "Guarantor_Address": generate_address() + ", Mumbai, Maharashtra",
                "Guarantor_Phone": generate_mobile(),
                "Guarantee_Amount": loan["Loan_Amount"],
                "Guarantee_Type": random.choice(["Personal", "Corporate"]),
                "Guarantee_Status": "Active" if loan["Loan_Status"] in ["Active", "NPA"] else "Released",
                "Added_Date": loan["Sanction_Date"]
            })
            counter += 1
    
    return pd.DataFrame(guarantors)


def generate_loan_transactions(loan_df, account_df):
    """Generate Loan Transactions Data - EMI payments, prepayments, disbursements"""
    print("Generating Loan Transactions Data...")
    
    loan_transactions = []
    today = datetime.now()
    
    # Create account lookup for customers
    customer_accounts = {}
    for _, row in account_df.iterrows():
        cust_id = row["Customer_ID"]
        if cust_id not in customer_accounts:
            customer_accounts[cust_id] = []
        customer_accounts[cust_id].append(row["Account_Number"])
    
    transaction_counter = 1
    
    for _, loan in loan_df.iterrows():
        loan_id = loan["Loan_ID"]
        customer_id = loan["Customer_ID"]
        emi_amount = loan["EMI_Amount"]
        disbursement_date = datetime.strptime(loan["Disbursement_Date"], "%Y-%m-%d")
        loan_status = loan["Loan_Status"]
        tenure = loan["Tenure_Months"]
        loan_amount = loan["Loan_Amount"]
        interest_rate = loan["Interest_Rate"]
        
        customer_account = customer_accounts.get(customer_id, ["N/A"])[0]
        
        # 1. Disbursement Transaction
        loan_transactions.append({
            "Loan_Transaction_ID": f"LTX{str(transaction_counter).zfill(10)}",
            "Loan_ID": loan_id,
            "Customer_ID": customer_id,
            "Linked_Account_Number": customer_account,
            "Transaction_Date": disbursement_date.strftime("%Y-%m-%d"),
            "Transaction_Type": "Disbursement",
            "Amount": loan["Disbursed_Amount"],
            "Principal_Component": loan["Disbursed_Amount"],
            "Interest_Component": 0,
            "Outstanding_After_Transaction": loan_amount,
            "Payment_Mode": "NEFT",
            "Reference_Number": generate_reference(),
            "Transaction_Status": "Success",
            "Remarks": f"Loan disbursement for {loan['Loan_Type']} loan"
        })
        transaction_counter += 1
        
        # 2. Generate EMI payment transactions
        emis_paid = loan["EMIs_Paid"]
        outstanding = loan_amount
        monthly_rate = interest_rate / 12 / 100
        
        for month in range(1, emis_paid + 1):
            emi_date = disbursement_date + timedelta(days=30 * month)
            if emi_date > today:
                break
            
            interest_component = int(outstanding * monthly_rate)
            principal_component = emi_amount - interest_component
            outstanding = max(0, outstanding - principal_component)
            
            # Some EMIs might be delayed for NPA loans
            if loan_status == "NPA" and month > emis_paid - loan["EMIs_Overdue"]:
                status = "Failed"
            else:
                status = random.choices(["Success", "Delayed"], weights=[95, 5])[0]
            
            payment_modes = ["Auto_Debit", "NEFT", "UPI", "Branch", "Cheque"]
            
            loan_transactions.append({
                "Loan_Transaction_ID": f"LTX{str(transaction_counter).zfill(10)}",
                "Loan_ID": loan_id,
                "Customer_ID": customer_id,
                "Linked_Account_Number": customer_account,
                "Transaction_Date": emi_date.strftime("%Y-%m-%d"),
                "Transaction_Type": "EMI_Payment",
                "Amount": emi_amount,
                "Principal_Component": principal_component,
                "Interest_Component": interest_component,
                "Outstanding_After_Transaction": outstanding,
                "Payment_Mode": random.choices(payment_modes, weights=[50, 20, 15, 10, 5])[0],
                "Reference_Number": generate_reference(),
                "Transaction_Status": status,
                "Remarks": f"EMI {month} of {tenure}"
            })
            transaction_counter += 1
        
        # 3. Prepayments for some loans
        if loan["Prepayment_Allowed"] == "Yes" and random.random() < 0.12 and loan_status == "Active":
            prepay_date = random_date(disbursement_date + timedelta(days=180), today)
            prepay_amount = random.randint(50000, min(500000, int(loan_amount * 0.3)))
            
            loan_transactions.append({
                "Loan_Transaction_ID": f"LTX{str(transaction_counter).zfill(10)}",
                "Loan_ID": loan_id,
                "Customer_ID": customer_id,
                "Linked_Account_Number": customer_account,
                "Transaction_Date": prepay_date.strftime("%Y-%m-%d"),
                "Transaction_Type": "Prepayment",
                "Amount": prepay_amount,
                "Principal_Component": prepay_amount,
                "Interest_Component": 0,
                "Outstanding_After_Transaction": max(0, outstanding - prepay_amount),
                "Payment_Mode": random.choice(["NEFT", "RTGS", "Branch"]),
                "Reference_Number": generate_reference(),
                "Transaction_Status": "Success",
                "Remarks": "Part prepayment"
            })
            transaction_counter += 1
        
        # 4. Closed loans have final settlement
        if loan_status == "Closed":
            close_date = datetime.strptime(loan["Maturity_Date"], "%Y-%m-%d")
            if close_date <= today:
                loan_transactions.append({
                    "Loan_Transaction_ID": f"LTX{str(transaction_counter).zfill(10)}",
                    "Loan_ID": loan_id,
                    "Customer_ID": customer_id,
                    "Linked_Account_Number": customer_account,
                    "Transaction_Date": close_date.strftime("%Y-%m-%d"),
                    "Transaction_Type": "Loan_Closure",
                    "Amount": 0,
                    "Principal_Component": 0,
                    "Interest_Component": 0,
                    "Outstanding_After_Transaction": 0,
                    "Payment_Mode": "System",
                    "Reference_Number": generate_reference(),
                    "Transaction_Status": "Success",
                    "Remarks": "Loan fully repaid and closed"
                })
                transaction_counter += 1
    
    return pd.DataFrame(loan_transactions)


def generate_credit_card_data(customer_df, num_cards=2500):
    """Generate Credit Card Data"""
    print("Generating Credit Card Data...")
    
    cards = []
    customer_ids = customer_df["Customer_ID"].tolist()
    today = datetime.now()
    
    card_types = ["Platinum", "Gold", "Silver", "Titanium", "Classic", "Signature", "Infinite", "Business"]
    card_weights = [15, 25, 25, 10, 10, 5, 5, 5]
    
    for i in range(1, num_cards + 1):
        cust_idx = random.randint(0, len(customer_ids) - 1)
        cust_id = customer_ids[cust_idx]
        income = customer_df.iloc[cust_idx]["Annual_Income"]
        
        card_type = random.choices(card_types, weights=card_weights)[0]
        
        # Credit limit based on card type and income
        if card_type in ["Infinite", "Signature"]:
            credit_limit = min(income, random.randint(500000, 2000000))
        elif card_type in ["Platinum", "Titanium"]:
            credit_limit = min(income * 0.8, random.randint(200000, 700000))
        elif card_type == "Gold":
            credit_limit = min(income * 0.6, random.randint(100000, 300000))
        elif card_type == "Business":
            credit_limit = random.randint(300000, 1000000)
        else:
            credit_limit = min(income * 0.4, random.randint(25000, 150000))
        
        credit_limit = int(credit_limit)
        utilization = random.uniform(0, 0.8)
        outstanding = int(credit_limit * utilization)
        available = credit_limit - outstanding
        
        issue_date = random_date(datetime(2020, 1, 1), today - timedelta(days=30))
        expiry_date = issue_date + timedelta(days=365 * random.randint(3, 5))
        
        status = "Active" if expiry_date > today else "Expired"
        if status == "Active" and random.random() < 0.05:
            status = random.choice(["Blocked", "Suspended"])
        
        last_payment = random_date(today - timedelta(days=60), today - timedelta(days=1))
        
        cards.append({
            "Credit_Card_ID": f"CC{str(i).zfill(8)}",
            "Card_Number": generate_card_number_masked(),
            "Customer_ID": cust_id,
            "Card_Type": card_type,
            "Card_Network": random.choice(["Visa", "MasterCard", "RuPay"]),
            "Card_Status": status,
            "Issue_Date": issue_date.strftime("%Y-%m-%d"),
            "Expiry_Date": expiry_date.strftime("%Y-%m-%d"),
            "Credit_Limit": credit_limit,
            "Available_Limit": available if status == "Active" else 0,
            "Current_Outstanding": outstanding if status == "Active" else 0,
            "Billing_Cycle_Date": random.randint(1, 28),
            "Payment_Due_Date": random.randint(1, 28),
            "Minimum_Due": max(int(outstanding * 0.05), 200) if outstanding > 0 else 0,
            "Last_Statement_Amount": int(outstanding * random.uniform(0.8, 1.2)),
            "Last_Payment_Amount": random.randint(1000, outstanding) if outstanding > 0 else 0,
            "Last_Payment_Date": last_payment.strftime("%Y-%m-%d"),
            "Reward_Points": random.randint(0, 50000),
            "Cash_Limit": int(credit_limit * 0.4),
            "International_Usage": random.choices(["Enabled", "Disabled"], weights=[60, 40])[0],
            "Contactless_Enabled": random.choices(["Yes", "No"], weights=[75, 25])[0],
            "EMI_on_Card_Active": random.choices(["Yes", "No"], weights=[20, 80])[0],
            "Annual_Fee": random.choice([0, 500, 1000, 2500, 5000]),
            "Annual_Fee_Due_Date": issue_date.strftime("%Y-%m-%d")
        })
    
    return pd.DataFrame(cards)


def generate_cheque_data(customer_df, account_df, transaction_df, num_cheques=2000):
    """Generate Cheque Data"""
    print("Generating Cheque Data...")
    
    cheques = []
    today = datetime.now()
    
    # Get eligible accounts (Savings/Current with cheque books)
    eligible_accounts = account_df[(account_df["Account_Type"].isin(["Savings", "Current"])) & 
                                   (account_df["Cheque_Book_Issued"] == "Yes")][["Account_Number", "Customer_ID", "Opening_Date"]].to_dict('records')
    
    cheque_transactions = transaction_df[transaction_df["Channel"] == "Cheque"]["Transaction_ID"].tolist()
    
    bounce_reasons = [
        "Insufficient Funds", "Signature Mismatch", "Account Closed", "Payment Stopped",
        "Cheque Post-Dated", "Cheque Stale/Expired", "Amount Mismatch", "Alterations",
        "Drawer Signature Required", "Account Frozen"
    ]
    
    payees = {
        "Individual": lambda: f"{random.choice(INDIAN_FIRST_NAMES_MALE + INDIAN_FIRST_NAMES_FEMALE)} {random.choice(INDIAN_LAST_NAMES)}",
        "Business": lambda: random.choice(["Reliance Industries", "Tata Motors", "Infosys", "Wipro", "L&T", "Bajaj Auto", "Asian Paints"]),
        "Utility": lambda: random.choice(["MSEB Electricity", "Mahanagar Gas", "Tata Power", "MTNL", "BMC Property Tax"]),
        "Government": lambda: random.choice(["Income Tax Dept", "GST Council", "Passport Office", "RTO Maharashtra"])
    }
    
    for i in range(1, num_cheques + 1):
        acc = random.choice(eligible_accounts)
        acc_opening = datetime.strptime(acc["Opening_Date"], "%Y-%m-%d")
        
        issue_date = random_date(max(acc_opening, datetime(2023, 1, 1)), today - timedelta(days=7))
        cheque_date = issue_date + timedelta(days=random.randint(-30, 90))
        
        if cheque_date > today:
            status = "Issued"
            clearing_date, bounce_reason, presentation_date = "", "", ""
        else:
            status = random.choices(["Cleared", "Bounced", "Stopped", "Expired"], weights=[70, 15, 10, 5])[0]
            presentation_date = cheque_date.strftime("%Y-%m-%d")
            if status == "Cleared":
                clearing_date = (cheque_date + timedelta(days=random.randint(1, 3))).strftime("%Y-%m-%d")
                bounce_reason = ""
            elif status == "Bounced":
                clearing_date = ""
                bounce_reason = random.choice(bounce_reasons)
            else:
                clearing_date = ""
                bounce_reason = "Payment Stopped" if status == "Stopped" else "Cheque Stale"
        
        payee_type = random.choices(["Individual", "Business", "Utility", "Government"], weights=[50, 25, 15, 10])[0]
        
        cheques.append({
            "Cheque_ID": f"CHQ{str(i).zfill(8)}",
            "Cheque_Number": str(random.randint(100000, 999999)),
            "Cheque_Book_Series": f"CB{str(random.randint(1, 1000)).zfill(6)}",
            "Account_Number": acc["Account_Number"],
            "Customer_ID": acc["Customer_ID"],
            "MICR_Code": f"400002{str(random.randint(100, 999))}",
            "Cheque_Type": random.choice(["Bearer", "Order", "Crossed", "Account_Payee"]),
            "Issue_Date": issue_date.strftime("%Y-%m-%d"),
            "Cheque_Date": cheque_date.strftime("%Y-%m-%d"),
            "Payee_Name": payees[payee_type](),
            "Payee_Category": payee_type,
            "Amount": random.randint(1000, 500000),
            "Cheque_Status": status,
            "Presentation_Date": presentation_date,
            "Presentation_Bank": random.choice([b[0] for b in OTHER_BANKS]) if status in ["Cleared", "Bounced"] else "",
            "Clearing_Date": clearing_date,
            "Bounce_Reason": bounce_reason,
            "Bounce_Charges": 500 if status == "Bounced" else 0,
            "Linked_Transaction_ID": random.choice(cheque_transactions) if cheque_transactions and status == "Cleared" else "",
            "Remarks": f"Cheque {status.lower()}"
        })
    
    return pd.DataFrame(cheques)


def generate_remittance_data(customer_df, account_df, num_remittances=1500):
    """Generate Remittance Data"""
    print("Generating Remittance Data...")
    
    remittances = []
    customer_ids = customer_df["Customer_ID"].tolist()
    today = datetime.now()
    
    customer_accounts = {row["Customer_ID"]: row["Account_Number"] for _, row in account_df.iterrows()}
    
    international_countries = [
        ("United States", "USD", 83.5), ("United Kingdom", "GBP", 105.2), ("UAE", "AED", 22.7),
        ("Singapore", "SGD", 62.1), ("Canada", "CAD", 61.8), ("Australia", "AUD", 54.3),
        ("Germany", "EUR", 90.5), ("Saudi Arabia", "SAR", 22.3), ("Qatar", "QAR", 22.9)
    ]
    
    purposes = {
        "Domestic": ["Family Maintenance", "Education Fees", "Medical Expenses", "Property Purchase", "Business Payment", "Rent Payment"],
        "International": ["Family Maintenance", "Education Abroad", "Medical Treatment", "Business Payment", "Gift", "Travel"]
    }
    
    for i in range(1, num_remittances + 1):
        cust_id = random.choice(customer_ids)
        sender_account = customer_accounts.get(cust_id, "N/A")
        
        is_international = random.random() < 0.30
        remit_datetime = random_datetime(datetime(2024, 1, 1), today)
        
        if is_international:
            country, currency, rate = random.choice(international_countries)
            amount_inr = random.randint(50000, 2000000)
            amount_foreign = round(amount_inr / rate, 2)
            remit_type = "International"
            purpose = random.choice(purposes["International"])
            channel = random.choice(["SWIFT", "Wire_Transfer"])
            charges = random.randint(500, 2500)
        else:
            country, currency, rate = "India", "INR", 1.0
            amount_inr = random.randint(5000, 500000)
            amount_foreign = amount_inr
            remit_type = "Domestic"
            purpose = random.choice(purposes["Domestic"])
            channel = random.choice(["NEFT", "RTGS", "IMPS"])
            charges = random.choice([0, 5, 10, 25])
        
        beneficiary_name, _ = generate_indian_name()
        
        remittances.append({
            "Remittance_ID": f"RMT{str(i).zfill(8)}",
            "Customer_ID": cust_id,
            "Sender_Account_Number": sender_account,
            "Remittance_Type": remit_type,
            "Remittance_Date": remit_datetime.strftime("%Y-%m-%d"),
            "Remittance_Time": remit_datetime.strftime("%H:%M:%S"),
            "Amount_INR": amount_inr,
            "Amount_Foreign_Currency": amount_foreign,
            "Currency": currency,
            "Exchange_Rate": rate,
            "Beneficiary_Name": beneficiary_name,
            "Beneficiary_Account": generate_account_number(),
            "Beneficiary_Bank": random.choice([b[0] for b in OTHER_BANKS]) if remit_type == "Domestic" else f"{random.choice(['Citibank', 'HSBC', 'Standard Chartered'])} - {country}",
            "Beneficiary_Country": country,
            "Purpose": purpose,
            "Purpose_Code": f"P{random.randint(1001, 1999)}",
            "Channel": channel,
            "Charges": charges,
            "GST_on_Charges": round(charges * 0.18, 2),
            "Status": random.choices(["Completed", "Pending", "Failed"], weights=[88, 8, 4])[0],
            "Reference_Number": generate_reference(),
            "Remarks": f"{remit_type} transfer"
        })
    
    return pd.DataFrame(remittances)


def generate_interest_charges_ledger(account_df, num_records=8000):
    """Generate Interest & Charges Ledger"""
    print("Generating Interest & Charges Ledger...")
    
    ledger = []
    today = datetime.now()
    
    eligible_accounts = account_df[account_df["Account_Status"] == "Active"][["Account_Number", "Customer_ID", "Account_Type", "Current_Balance"]].to_dict('records')
    
    charge_types = [
        ("Interest_Credit", "Quarterly interest credit", lambda: random.randint(100, 5000)),
        ("Minimum_Balance_Charge", "Non-maintenance of minimum balance", lambda: random.choice([150, 300, 500])),
        ("SMS_Charges", "SMS alert charges", lambda: random.choice([15, 25, 30])),
        ("ATM_Charges", "Non-home ATM usage charges", lambda: 21),
        ("Cheque_Return_Charges", "Cheque bounce charges", lambda: 500),
        ("Debit_Card_Annual_Fee", "Annual debit card fee", lambda: random.choice([150, 200, 300])),
        ("NEFT_Charges", "NEFT transfer charges", lambda: random.choice([5, 10, 25])),
        ("Statement_Charges", "Physical statement request", lambda: 50),
        ("Account_Closure_Charges", "Premature closure charges", lambda: 500),
        ("Duplicate_Statement_Charges", "Duplicate statement request", lambda: 100)
    ]
    
    for i in range(1, num_records + 1):
        acc = random.choice(eligible_accounts)
        charge_type, description, amount_func = random.choice(charge_types)
        
        trans_date = random_date(datetime(2024, 1, 1), today)
        amount = amount_func()
        
        # Interest credits are positive, charges are negative
        is_credit = charge_type == "Interest_Credit"
        
        ledger.append({
            "Ledger_ID": f"LED{str(i).zfill(10)}",
            "Account_Number": acc["Account_Number"],
            "Customer_ID": acc["Customer_ID"],
            "Transaction_Date": trans_date.strftime("%Y-%m-%d"),
            "Value_Date": trans_date.strftime("%Y-%m-%d"),
            "Type": charge_type,
            "Description": description,
            "Debit_Amount": 0 if is_credit else amount,
            "Credit_Amount": amount if is_credit else 0,
            "Balance_After": acc["Current_Balance"] + (amount if is_credit else -amount),
            "GST_Amount": 0 if is_credit else round(amount * 0.18, 2),
            "Reference_Number": generate_reference(),
            "Remarks": ""
        })
    
    return pd.DataFrame(ledger)


def generate_document_master(customer_df, num_documents=7000):
    """Generate Document Master"""
    print("Generating Document Master...")
    
    documents = []
    customer_ids = customer_df["Customer_ID"].tolist()
    today = datetime.now()
    
    for i in range(1, num_documents + 1):
        cust_id = random.choice(customer_ids)
        doc_type = random.choice(DOCUMENT_TYPES)
        
        upload_date = random_date(datetime(2018, 1, 1), today)
        
        # Expiry date for certain documents
        if doc_type in ["Passport", "Driving License"]:
            expiry_date = upload_date + timedelta(days=365 * random.randint(5, 10))
        else:
            expiry_date = None
        
        documents.append({
            "Document_ID": f"DOC{str(i).zfill(8)}",
            "Customer_ID": cust_id,
            "Document_Type": doc_type,
            "Document_Number": generate_reference() if doc_type not in ["Photograph", "Signature Specimen"] else "",
            "Upload_Date": upload_date.strftime("%Y-%m-%d"),
            "Verified_By": f"EMP{str(random.randint(1, 50)).zfill(5)}",
            "Verification_Date": (upload_date + timedelta(days=random.randint(0, 3))).strftime("%Y-%m-%d"),
            "Document_Status": random.choices(["Verified", "Pending", "Rejected", "Expired"], weights=[85, 8, 2, 5])[0],
            "Expiry_Date": expiry_date.strftime("%Y-%m-%d") if expiry_date else "",
            "Storage_Path": f"/documents/{cust_id}/{doc_type.replace(' ', '_').lower()}.pdf",
            "Remarks": ""
        })
    
    return pd.DataFrame(documents)


def generate_locker_data(customer_df, num_lockers=300):
    """Generate Locker/Safe Deposit Box Data"""
    print("Generating Locker Data...")
    
    lockers = []
    customer_ids = customer_df["Customer_ID"].tolist()
    today = datetime.now()
    
    locker_sizes = [("Small", 2500), ("Medium", 5000), ("Large", 10000), ("Extra_Large", 20000)]
    
    for i in range(1, num_lockers + 1):
        cust_id = random.choice(customer_ids)
        size, rent = random.choice(locker_sizes)
        
        start_date = random_date(datetime(2015, 1, 1), today - timedelta(days=90))
        
        lockers.append({
            "Locker_ID": f"LKR{str(i).zfill(6)}",
            "Customer_ID": cust_id,
            "Branch_Code": BRANCH_CODE,
            "Locker_Number": f"{random.choice(['A', 'B', 'C', 'D'])}-{str(random.randint(1, 200)).zfill(3)}",
            "Locker_Size": size,
            "Annual_Rent": rent,
            "Rent_Due_Date": random_date(today, today + timedelta(days=365)).strftime("%Y-%m-%d"),
            "Security_Deposit": rent * 3,
            "Agreement_Start_Date": start_date.strftime("%Y-%m-%d"),
            "Agreement_End_Date": (start_date + timedelta(days=365 * 3)).strftime("%Y-%m-%d"),
            "Last_Access_Date": random_date(start_date, today).strftime("%Y-%m-%d"),
            "Total_Accesses": random.randint(1, 50),
            "Nominee_Name": f"{random.choice(INDIAN_FIRST_NAMES_MALE + INDIAN_FIRST_NAMES_FEMALE)} {random.choice(INDIAN_LAST_NAMES)}",
            "Nominee_Relationship": random.choice(RELATIONSHIPS),
            "Locker_Status": random.choices(["Active", "Surrendered", "Drilled"], weights=[90, 8, 2])[0],
            "Key_Holder_1": cust_id,
            "Key_Holder_2": f"CUST{str(random.randint(1, 3000)).zfill(7)}" if random.random() > 0.7 else "",
            "Operation_Mode": random.choice(["Single", "Joint"])
        })
    
    return pd.DataFrame(lockers)


def generate_risk_fraud_data(customer_df, account_df, transaction_df, num_alerts=800):
    """Generate Risk & Fraud Data"""
    print("Generating Risk & Fraud Data...")
    
    alerts = []
    customer_ids = customer_df["Customer_ID"].tolist()
    account_numbers = account_df["Account_Number"].tolist()
    transaction_ids = transaction_df["Transaction_ID"].tolist()
    today = datetime.now()
    
    rules = {
        "AML": ["Large_Cash_Transaction", "Structuring_Detected", "High_Risk_Country", "Unusual_Pattern", "PEP_Transaction", "Sanctioned_Entity"],
        "Fraud": ["Unusual_Login_Location", "Multiple_Failed_Attempts", "Card_Not_Present_High_Value", "Velocity_Breach", "Device_Mismatch", "Account_Takeover"],
        "Compliance": ["KYC_Expired", "Missing_Documentation", "Regulatory_Reporting", "Risk_Rating_Change", "Dormant_Account_Activity"]
    }
    
    for i in range(1, num_alerts + 1):
        alert_type = random.choices(["AML", "Fraud", "Compliance"], weights=[40, 35, 25])[0]
        alert_date = random_datetime(datetime(2024, 1, 1), today)
        status = random.choices(["Open", "Closed", "Escalated", "Under_Investigation"], weights=[25, 50, 15, 10])[0]
        
        alerts.append({
            "Alert_ID": f"ALT{str(i).zfill(7)}",
            "Customer_ID": random.choice(customer_ids),
            "Account_Number": random.choice(account_numbers),
            "Alert_Type": alert_type,
            "Alert_Subtype": random.choice(rules[alert_type]),
            "Risk_Score": random.randint(50, 100),
            "Alert_Date": alert_date.strftime("%Y-%m-%d %H:%M:%S"),
            "Alert_Status": status,
            "Assigned_To": f"EMP{str(random.randint(1, 50)).zfill(5)}",
            "Investigation_Notes": "Under review" if status != "Closed" else "No suspicious activity",
            "Resolution_Date": (alert_date + timedelta(days=random.randint(1, 30))).strftime("%Y-%m-%d") if status == "Closed" else "",
            "Resolution_Notes": "False positive" if status == "Closed" else "",
            "Freeze_Flag": "Yes" if status == "Escalated" and random.random() > 0.5 else "No",
            "Freeze_Date": alert_date.strftime("%Y-%m-%d") if status == "Escalated" else "",
            "Suspicious_Transaction_ID": random.choice(transaction_ids) if alert_type == "Fraud" else "",
            "SAR_Filed": random.choices(["Yes", "No"], weights=[10, 90])[0],
            "STR_Reference": f"STR{generate_reference()}" if random.random() > 0.9 else ""
        })
    
    return pd.DataFrame(alerts)


def generate_digital_banking_data(customer_df, num_records=3500):
    """Generate Digital Banking Data"""
    print("Generating Digital Banking Data...")
    
    digital_data = []
    customer_ids = customer_df["Customer_ID"].tolist()
    today = datetime.now()
    
    device_types = ["Android", "iOS", "Windows", "MacOS"]
    os_versions = {
        "Android": ["Android 12", "Android 13", "Android 14"],
        "iOS": ["iOS 16", "iOS 17", "iOS 18"],
        "Windows": ["Windows 10", "Windows 11"],
        "MacOS": ["macOS Ventura", "macOS Sonoma"]
    }
    
    for i in range(1, num_records + 1):
        cust_id = random.choice(customer_ids)
        device_type = random.choices(device_types, weights=[45, 35, 15, 5])[0]
        
        registration_date = random_date(datetime(2020, 1, 1), today - timedelta(days=30))
        last_login = random_datetime(today - timedelta(days=30), today)
        
        digital_data.append({
            "Login_ID": f"USR{str(i).zfill(8)}",
            "Customer_ID": cust_id,
            "Username": f"user{cust_id[4:]}",
            "Registration_Date": registration_date.strftime("%Y-%m-%d"),
            "Last_Login_Date": last_login.strftime("%Y-%m-%d %H:%M:%S"),
            "Device_Type": device_type,
            "OS_Version": random.choice(os_versions[device_type]),
            "App_Version": random.choice(["5.0.1", "5.2.3", "6.0.0", "6.1.2"]),
            "Device_ID": f"DEV{random.randint(100000, 999999)}",
            "Last_IP_Address": generate_ip(),
            "Failed_Login_Attempts": random.choices([0, 1, 2, 3], weights=[70, 20, 7, 3])[0],
            "Account_Locked": random.choices(["Yes", "No"], weights=[3, 97])[0],
            "Two_Factor_Enabled": random.choices(["Yes", "No"], weights=[75, 25])[0],
            "Biometric_Enabled": random.choices(["Yes", "No"], weights=[60, 40])[0],
            "UPI_Linked": random.choices(["Yes", "No"], weights=[80, 20])[0],
            "Session_Duration_Avg": random.randint(60, 1800),
            "Last_Password_Change": random_date(registration_date, today).strftime("%Y-%m-%d"),
            "Login_Status": "Active"
        })
    
    return pd.DataFrame(digital_data)


def generate_compliance_audit_data(customer_df, account_df, transaction_df, employee_df, num_records=2000):
    """Generate Compliance & Audit Data"""
    print("Generating Compliance & Audit Data...")
    
    audit_data = []
    customer_ids = customer_df["Customer_ID"].tolist()
    account_numbers = account_df["Account_Number"].tolist()
    transaction_ids = transaction_df["Transaction_ID"].tolist()
    employee_ids = employee_df["Employee_ID"].tolist()
    today = datetime.now()
    
    actions = {
        "Customer": ["Profile_Update", "KYC_Update", "Risk_Rating_Change", "Contact_Update", "Document_Upload", "Segment_Change"],
        "Account": ["Status_Change", "Limit_Update", "Nominee_Update", "Interest_Rate_Change", "Cheque_Book_Issue", "Debit_Card_Issue"],
        "Transaction": ["Reversal", "Dispute_Raised", "Fraud_Flag", "Compliance_Review", "Manual_Approval", "Hold_Release"]
    }
    
    for i in range(1, num_records + 1):
        entity_type = random.choice(["Customer", "Account", "Transaction"])
        
        if entity_type == "Customer":
            entity_id = random.choice(customer_ids)
        elif entity_type == "Account":
            entity_id = random.choice(account_numbers)
        else:
            entity_id = random.choice(transaction_ids)
        
        action = random.choice(actions[entity_type])
        action_time = random_datetime(datetime(2024, 1, 1), today)
        
        audit_data.append({
            "Audit_ID": f"AUD{str(i).zfill(8)}",
            "Entity_Type": entity_type,
            "Entity_ID": entity_id,
            "Action_Performed": action,
            "Action_By": random.choice(employee_ids),
            "Action_Timestamp": action_time.strftime("%Y-%m-%d %H:%M:%S"),
            "Old_Value": f"Previous_{action.split('_')[0]}",
            "New_Value": f"Updated_{action.split('_')[0]}",
            "IP_Address": generate_ip(),
            "Device_Info": f"Desktop - {random.choice(['Chrome', 'Firefox', 'Edge'])}",
            "Approval_Required": random.choices(["Yes", "No"], weights=[30, 70])[0],
            "Approved_By": random.choice(employee_ids) if random.random() > 0.7 else "",
            "Regulatory_Report_Flag": random.choices(["Yes", "No"], weights=[15, 85])[0],
            "Report_Date": action_time.strftime("%Y-%m-%d") if random.random() > 0.85 else "",
            "Remarks": ""
        })
    
    return pd.DataFrame(audit_data)


def generate_service_operations_data(customer_df, employee_df, num_tickets=1500):
    """Generate Service & Operations Data"""
    print("Generating Service & Operations Data...")
    
    tickets = []
    customer_ids = customer_df["Customer_ID"].tolist()
    employee_ids = employee_df["Employee_ID"].tolist()
    today = datetime.now()
    
    for i in range(1, num_tickets + 1):
        created_date = random_datetime(datetime(2024, 1, 1), today)
        priority = random.choices(["Low", "Medium", "High", "Critical"], weights=[30, 45, 20, 5])[0]
        
        sla_hours = {"Critical": 4, "High": 24, "Medium": 48, "Low": 72}[priority]
        status = random.choices(["Open", "In_Progress", "Resolved", "Closed", "Escalated"], weights=[12, 18, 25, 40, 5])[0]
        
        resolved_date = None
        if status in ["Resolved", "Closed"]:
            resolved_date = created_date + timedelta(hours=random.randint(1, sla_hours * 2))
        
        tickets.append({
            "Ticket_ID": f"TKT{str(i).zfill(8)}",
            "Customer_ID": random.choice(customer_ids),
            "Issue_Type": random.choice(ISSUE_TYPES),
            "Issue_Description": f"Customer reported issue with {random.choice(['account', 'card', 'transaction', 'service'])}",
            "Channel": random.choice(["Call", "Email", "Branch", "Chat", "Mobile_App", "Web"]),
            "Priority": priority,
            "Status": status,
            "Created_Date": created_date.strftime("%Y-%m-%d %H:%M:%S"),
            "Resolved_Date": resolved_date.strftime("%Y-%m-%d %H:%M:%S") if resolved_date else "",
            "Assigned_To": random.choice(employee_ids),
            "Escalated_To": random.choice(employee_ids) if status == "Escalated" else "",
            "SLA_Hours": sla_hours,
            "SLA_Breach_Flag": "Yes" if resolved_date and (resolved_date - created_date).total_seconds() / 3600 > sla_hours else "No",
            "Resolution_Notes": "Issue resolved successfully" if status in ["Resolved", "Closed"] else "",
            "Customer_Satisfaction_Rating": random.randint(1, 5) if status == "Closed" else None,
            "Reopen_Count": random.choices([0, 1, 2], weights=[85, 12, 3])[0]
        })
    
    return pd.DataFrame(tickets)


def generate_account_closure_requests(account_df, num_requests=200):
    """Generate Account Closure Requests"""
    print("Generating Account Closure Requests...")
    
    requests = []
    closed_accounts = account_df[account_df["Account_Status"] == "Closed"][["Account_Number", "Customer_ID", "Closing_Date"]].to_dict('records')
    today = datetime.now()
    
    for i in range(1, min(num_requests + 1, len(closed_accounts) + 1)):
        acc = closed_accounts[i - 1] if i <= len(closed_accounts) else random.choice(closed_accounts)
        
        request_date = datetime.strptime(acc["Closing_Date"], "%Y-%m-%d") - timedelta(days=random.randint(7, 30)) if acc["Closing_Date"] else random_date(datetime(2024, 1, 1), today)
        
        requests.append({
            "Closure_Request_ID": f"CLR{str(i).zfill(6)}",
            "Account_Number": acc["Account_Number"],
            "Customer_ID": acc["Customer_ID"],
            "Request_Date": request_date.strftime("%Y-%m-%d"),
            "Closure_Reason": random.choice(["Moving to another bank", "Account not needed", "Relocating", "Poor service", "High charges", "Better offers elsewhere"]),
            "Final_Balance": random.randint(0, 10000),
            "Payout_Mode": random.choice(["Cheque", "NEFT", "Cash"]),
            "Payout_Account": generate_account_number() if random.random() > 0.3 else "",
            "Approved_By": f"EMP{str(random.randint(1, 10)).zfill(5)}",
            "Approval_Date": (request_date + timedelta(days=random.randint(1, 7))).strftime("%Y-%m-%d"),
            "Closure_Date": acc["Closing_Date"],
            "Status": "Completed",
            "Exit_Interview_Done": random.choices(["Yes", "No"], weights=[40, 60])[0],
            "Feedback": random.choice(["Satisfied", "Neutral", "Dissatisfied", ""])
        })
    
    return pd.DataFrame(requests)


def style_excel_sheet(ws, header_fill, border):
    """Apply styling to Excel sheet"""
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
            if cell.row > 1:
                cell.border = border
                cell.alignment = Alignment(horizontal="left", vertical="center")
        ws.column_dimensions[column_letter].width = min(max_length + 2, 40)
    
    ws.freeze_panes = 'A2'


def create_excel_file(dataframes, output_path):
    """Create formatted Excel file with all data"""
    print("\nCreating Excel file...")
    
    wb = Workbook()
    
    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )
    
    sheet_order = [
        ("1_Customer_Master", "customers"),
        ("2_Account_Data", "accounts"),
        ("3_FD_Data", "fds"),
        ("4_Transaction_Data", "transactions"),
        ("5_Loan_Data", "loans"),
        ("6_Loan_Transactions", "loan_transactions"),
        ("7_Credit_Card_Data", "credit_cards"),
        ("8_Debit_Card_Data", "debit_cards"),
        ("9_Cheque_Data", "cheques"),
        ("10_Remittance_Data", "remittances"),
        ("11_Beneficiary_Data", "beneficiaries"),
        ("12_Standing_Instruct", "standing_instructions"),
        ("13_Nominee_Data", "nominees"),
        ("14_Guarantor_Data", "guarantors"),
        ("15_Interest_Charges", "interest_charges"),
        ("16_Document_Master", "documents"),
        ("17_Locker_Data", "lockers"),
        ("18_Risk_Fraud_Data", "risk_fraud"),
        ("19_Digital_Banking", "digital"),
        ("20_Compliance_Audit", "audit"),
        ("21_Service_Tickets", "service"),
        ("22_Closure_Requests", "closures"),
        ("23_Branch_Data", "branches"),
        ("24_Employee_Data", "employees")
    ]
    
    if 'Sheet' in wb.sheetnames:
        del wb['Sheet']
    
    for sheet_name, key in sheet_order:
        if key in dataframes and len(dataframes[key]) > 0:
            ws = wb.create_sheet(title=sheet_name)
            df = dataframes[key]
            
            for r_idx, row in enumerate(dataframe_to_rows(df, index=False, header=True), 1):
                for c_idx, value in enumerate(row, 1):
                    ws.cell(row=r_idx, column=c_idx, value=value)
            
            style_excel_sheet(ws, header_fill, thin_border)
            print(f"  - {sheet_name}: {len(df):,} records")
    
    wb.save(output_path)
    print(f"\n✅ Excel file saved: {output_path}")


def main():
    """Main function to generate all data"""
    print("=" * 70)
    print("   INDIAN BANKING DEMO DATA GENERATOR - COMPLETE VERSION")
    print(f"   Bank: {BANK_NAME} | Branch: {BRANCH_NAME} | IFSC: {IFSC_CODE}")
    print("=" * 70)
    print()
    
    NUM_EMPLOYEES = 50
    NUM_CUSTOMERS = 3000
    
    # Generate all datasets in order of dependencies
    print("Phase 1: Core Data...")
    branch_df, employee_df = generate_branch_employee_data(num_employees=NUM_EMPLOYEES)
    customer_df = generate_customer_master_data(num_customers=NUM_CUSTOMERS, num_employees=NUM_EMPLOYEES)
    account_df = generate_account_data(customer_df, num_accounts=5000)
    
    print("\nPhase 2: Products Data...")
    fd_df = generate_fd_data(customer_df, account_df, num_fds=1500)
    loan_df = generate_loan_data(customer_df, num_loans=2000)
    credit_card_df = generate_credit_card_data(customer_df, num_cards=2500)
    debit_card_df = generate_debit_card_data(customer_df, account_df, num_cards=4000)
    
    print("\nPhase 3: Transactions Data...")
    transaction_df = generate_transaction_data(account_df, customer_df, num_transactions=15000)
    loan_transactions_df = generate_loan_transactions(loan_df, account_df)
    cheque_df = generate_cheque_data(customer_df, account_df, transaction_df, num_cheques=2000)
    remittance_df = generate_remittance_data(customer_df, account_df, num_remittances=1500)
    
    print("\nPhase 4: Supporting Data...")
    beneficiary_df = generate_beneficiary_data(customer_df, num_beneficiaries=6000)
    standing_instructions_df = generate_standing_instructions(customer_df, account_df, num_instructions=1000)
    nominee_df = generate_nominee_data(customer_df, account_df, fd_df)
    guarantor_df = generate_guarantor_data(loan_df)
    interest_charges_df = generate_interest_charges_ledger(account_df, num_records=8000)
    document_df = generate_document_master(customer_df, num_documents=7000)
    locker_df = generate_locker_data(customer_df, num_lockers=300)
    
    print("\nPhase 5: Operations Data...")
    risk_fraud_df = generate_risk_fraud_data(customer_df, account_df, transaction_df, num_alerts=800)
    digital_df = generate_digital_banking_data(customer_df, num_records=3500)
    audit_df = generate_compliance_audit_data(customer_df, account_df, transaction_df, employee_df, num_records=2000)
    service_df = generate_service_operations_data(customer_df, employee_df, num_tickets=1500)
    closure_df = generate_account_closure_requests(account_df, num_requests=200)
    
    # Compile all dataframes
    dataframes = {
        "customers": customer_df,
        "accounts": account_df,
        "fds": fd_df,
        "transactions": transaction_df,
        "loans": loan_df,
        "loan_transactions": loan_transactions_df,
        "credit_cards": credit_card_df,
        "debit_cards": debit_card_df,
        "cheques": cheque_df,
        "remittances": remittance_df,
        "beneficiaries": beneficiary_df,
        "standing_instructions": standing_instructions_df,
        "nominees": nominee_df,
        "guarantors": guarantor_df,
        "interest_charges": interest_charges_df,
        "documents": document_df,
        "lockers": locker_df,
        "risk_fraud": risk_fraud_df,
        "digital": digital_df,
        "audit": audit_df,
        "service": service_df,
        "closures": closure_df,
        "branches": branch_df,
        "employees": employee_df
    }
    
    total_records = sum(len(df) for df in dataframes.values())
    print(f"\n📊 Total records generated: {total_records:,}")
    
    output_path = r"c:\Users\t-ronak\OneDrive - Microsoft\Desktop\fabric\Indian_Banking_Complete_Data.xlsx"
    create_excel_file(dataframes, output_path)
    
    print("\n" + "=" * 70)
    print("   DATA GENERATION COMPLETE!")
    print("=" * 70)
    
    print("\n📋 SUMMARY:")
    print("-" * 50)
    for name, df in dataframes.items():
        print(f"   {name.replace('_', ' ').title():.<35} {len(df):>8,} rows")
    print("-" * 50)
    print(f"   {'TOTAL':.<35} {total_records:>8,} rows")
    print()


if __name__ == "__main__":
    main()
