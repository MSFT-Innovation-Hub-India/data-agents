"""
Indian Banking Demo Data Generator
Generates realistic Indian banking data with 10,000+ entries across 10 interconnected tables
"""

import pandas as pd
import random
import string
import os
from datetime import datetime, timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
import warnings
warnings.filterwarnings('ignore')

# Set random seed for reproducibility
random.seed(42)

# ============== INDIAN DATA CONSTANTS ==============

INDIAN_FIRST_NAMES_MALE = [
    "Aarav", "Vivaan", "Aditya", "Vihaan", "Arjun", "Sai", "Reyansh", "Ayaan", "Krishna", "Ishaan",
    "Shaurya", "Atharv", "Advik", "Pranav", "Advaith", "Aarush", "Kabir", "Ritvik", "Anirudh", "Dhruv",
    "Harsh", "Rohan", "Rahul", "Vikram", "Amit", "Suresh", "Rajesh", "Mahesh", "Ganesh", "Ramesh",
    "Vijay", "Ajay", "Sanjay", "Pradeep", "Deepak", "Ashok", "Ravi", "Sunil", "Anil", "Manoj",
    "Pankaj", "Nikhil", "Sachin", "Gaurav", "Varun", "Karan", "Aryan", "Dev", "Yash", "Raj",
    "Mohit", "Sumit", "Ankit", "Vishal", "Kunal", "Manish", "Rakesh", "Dinesh", "Naresh", "Prakash",
    "Siddharth", "Akash", "Tushar", "Chirag", "Jayesh", "Hitesh", "Nilesh", "Paresh", "Bhavesh", "Yogesh"
]

INDIAN_FIRST_NAMES_FEMALE = [
    "Saanvi", "Aanya", "Aadhya", "Aaradhya", "Ananya", "Pari", "Anika", "Navya", "Angel", "Diya",
    "Myra", "Sara", "Iraa", "Ahana", "Anvi", "Prisha", "Riya", "Aarohi", "Anaya", "Pihu",
    "Priya", "Neha", "Pooja", "Shreya", "Divya", "Kavita", "Sunita", "Geeta", "Rekha", "Meena",
    "Lata", "Shanti", "Kamla", "Radha", "Sita", "Lakshmi", "Durga", "Parvati", "Sarita", "Anita",
    "Nisha", "Asha", "Usha", "Sudha", "Madhu", "Manju", "Suman", "Kiran", "Jyoti", "Deepa",
    "Sneha", "Swati", "Pallavi", "Rashmi", "Shweta", "Megha", "Kriti", "Nidhi", "Komal", "Simran"
]

INDIAN_LAST_NAMES = [
    "Sharma", "Verma", "Gupta", "Singh", "Kumar", "Patel", "Reddy", "Rao", "Nair", "Menon",
    "Iyer", "Iyengar", "Pillai", "Nambiar", "Joshi", "Kulkarni", "Deshmukh", "Patil", "Jadhav", "Shinde",
    "Pawar", "More", "Gaikwad", "Chavan", "Sawant", "Naik", "Kamat", "Bhat", "Hegde", "Shetty",
    "Agarwal", "Bansal", "Goel", "Jain", "Mittal", "Singhal", "Goyal", "Maheshwari", "Khandelwal", "Poddar",
    "Mukherjee", "Banerjee", "Chatterjee", "Ghosh", "Das", "Roy", "Sen", "Bose", "Dutta", "Chakraborty",
    "Mishra", "Tripathi", "Pandey", "Dubey", "Tiwari", "Shukla", "Srivastava", "Saxena", "Rastogi", "Awasthi",
    "Chowdhury", "Bhattacharya", "Ganguly", "Sarkar", "Kar", "Mandal", "Saha", "Dey", "Mitra", "Pal"
]

INDIAN_CITIES = {
    "Maharashtra": ["Mumbai", "Pune", "Nagpur", "Thane", "Nashik", "Aurangabad", "Solapur", "Kolhapur"],
    "Karnataka": ["Bangalore", "Mysore", "Hubli", "Mangalore", "Belgaum", "Dharwad", "Gulbarga"],
    "Tamil Nadu": ["Chennai", "Coimbatore", "Madurai", "Tiruchirappalli", "Salem", "Tirunelveli", "Erode"],
    "Telangana": ["Hyderabad", "Warangal", "Nizamabad", "Karimnagar", "Khammam", "Ramagundam"],
    "Gujarat": ["Ahmedabad", "Surat", "Vadodara", "Rajkot", "Bhavnagar", "Jamnagar", "Gandhinagar"],
    "Rajasthan": ["Jaipur", "Jodhpur", "Udaipur", "Kota", "Ajmer", "Bikaner", "Alwar", "Bharatpur"],
    "Uttar Pradesh": ["Lucknow", "Kanpur", "Agra", "Varanasi", "Allahabad", "Meerut", "Noida", "Ghaziabad"],
    "West Bengal": ["Kolkata", "Howrah", "Durgapur", "Asansol", "Siliguri", "Bardhaman", "Kharagpur"],
    "Kerala": ["Thiruvananthapuram", "Kochi", "Kozhikode", "Thrissur", "Kollam", "Alappuzha", "Kannur"],
    "Delhi": ["New Delhi", "Delhi", "Dwarka", "Rohini", "Saket", "Janakpuri"],
    "Punjab": ["Chandigarh", "Ludhiana", "Amritsar", "Jalandhar", "Patiala", "Bathinda"],
    "Haryana": ["Gurgaon", "Faridabad", "Panipat", "Ambala", "Karnal", "Hisar", "Rohtak"],
    "Madhya Pradesh": ["Bhopal", "Indore", "Jabalpur", "Gwalior", "Ujjain", "Sagar", "Rewa"],
    "Bihar": ["Patna", "Gaya", "Bhagalpur", "Muzaffarpur", "Darbhanga", "Purnia"],
    "Odisha": ["Bhubaneswar", "Cuttack", "Rourkela", "Berhampur", "Sambalpur", "Puri"]
}

INDIAN_STATES = list(INDIAN_CITIES.keys())

INDIAN_BANKS = [
    ("HDFC Bank", "HDFC"),
    ("State Bank of India", "SBIN"),
    ("ICICI Bank", "ICIC"),
    ("Axis Bank", "UTIB"),
    ("Kotak Mahindra Bank", "KKBK"),
    ("IndusInd Bank", "INDB"),
    ("Yes Bank", "YESB"),
    ("Punjab National Bank", "PUNB"),
    ("Bank of Baroda", "BARB"),
    ("Canara Bank", "CNRB"),
    ("Union Bank of India", "UBIN"),
    ("IDFC First Bank", "IDFB"),
    ("Federal Bank", "FDRL"),
    ("RBL Bank", "RATN"),
    ("South Indian Bank", "SIBL")
]

OCCUPATIONS = [
    "Software Engineer", "Doctor", "Teacher", "Business Owner", "Chartered Accountant", "Lawyer",
    "Government Employee", "Bank Employee", "Consultant", "Manager", "Engineer", "Architect",
    "Scientist", "Professor", "Pharmacist", "Marketing Executive", "Sales Manager", "HR Manager",
    "Data Analyst", "Project Manager", "Civil Engineer", "Mechanical Engineer", "Electrical Engineer",
    "Entrepreneur", "Farmer", "Retired", "Homemaker", "Student", "Freelancer", "Artist"
]

MERCHANT_CATEGORIES = [
    "Grocery", "Restaurant", "Fuel Station", "E-commerce", "Electronics", "Fashion & Apparel",
    "Travel & Tourism", "Healthcare", "Education", "Entertainment", "Utilities", "Insurance",
    "Telecom", "Jewellery", "Home & Living", "Sports & Fitness", "Books & Stationery"
]

MERCHANT_NAMES = [
    "Reliance Fresh", "Big Bazaar", "DMart", "More Supermarket", "Spencer's", "Flipkart",
    "Amazon India", "Myntra", "Swiggy", "Zomato", "Uber", "Ola", "MakeMyTrip", "Paytm Mall",
    "Croma", "Vijay Sales", "Tanishq", "Malabar Gold", "Apollo Pharmacy", "Medplus",
    "IRCTC", "BookMyShow", "PVR Cinemas", "INOX", "Dominos", "McDonalds", "KFC", "Pizza Hut",
    "Decathlon", "Nike", "Adidas", "Puma", "HP Petrol", "Indian Oil", "Bharat Petroleum",
    "Airtel", "Jio", "Vodafone", "Tata Power", "BESCOM", "MSEB", "LIC", "ICICI Prudential"
]

ISSUE_TYPES = [
    "Account Statement Request", "Cheque Book Request", "Card Replacement", "PIN Reset",
    "Transaction Dispute", "Loan Enquiry", "Account Update", "KYC Update", "Mobile Banking Issue",
    "Net Banking Issue", "ATM Card Issue", "Fund Transfer Failed", "Interest Rate Query",
    "Account Closure Request", "Nomination Update", "Address Change", "Account Freeze Request"
]

# ============== HELPER FUNCTIONS ==============

def generate_pan():
    """Generate a valid Indian PAN format"""
    letters = string.ascii_uppercase
    return f"{random.choice(letters)}{random.choice(letters)}{random.choice(letters)}{random.choice('ABCFGHLJPT')}{random.choice(letters)}{random.randint(1000, 9999)}{random.choice(letters)}"

def generate_aadhaar():
    """Generate a masked Aadhaar format"""
    return f"XXXX-XXXX-{random.randint(1000, 9999)}"

def generate_mobile():
    """Generate Indian mobile number"""
    prefixes = ['98', '97', '96', '95', '94', '93', '91', '90', '89', '88', '87', '86', '85', '84', '83', '82', '81', '80', '79', '78', '77', '76', '75', '74', '73', '72', '71', '70']
    return f"+91-{random.choice(prefixes)}{random.randint(10000000, 99999999)}"

def generate_email(first_name, last_name):
    """Generate email address"""
    domains = ['gmail.com', 'yahoo.com', 'outlook.com', 'hotmail.com', 'rediffmail.com']
    separator = random.choice(['', '.', '_'])
    number = random.choice(['', str(random.randint(1, 999))])
    return f"{first_name.lower()}{separator}{last_name.lower()}{number}@{random.choice(domains)}"

def generate_address():
    """Generate Indian address"""
    house_types = ["Flat", "House", "Apartment", "Villa", "Plot"]
    street_names = ["MG Road", "Gandhi Nagar", "Nehru Street", "Park Street", "Lake View", "Green Park", 
                   "Shanti Nagar", "Sector", "Phase", "Block", "Layout", "Colony", "Enclave", "Heights"]
    return f"{random.choice(house_types)} No. {random.randint(1, 500)}, {random.choice(street_names)} {random.randint(1, 25)}"

def generate_ifsc(bank_code, branch_code):
    """Generate IFSC code"""
    return f"{bank_code}0{str(branch_code).zfill(6)}"

def generate_account_number():
    """Generate 12-16 digit account number"""
    return ''.join([str(random.randint(0, 9)) for _ in range(random.randint(12, 16))])

def generate_card_number():
    """Generate masked card number"""
    return f"XXXX-XXXX-XXXX-{random.randint(1000, 9999)}"

def generate_ip():
    """Generate random IP address"""
    return f"{random.randint(1, 255)}.{random.randint(0, 255)}.{random.randint(0, 255)}.{random.randint(1, 255)}"

def random_date(start_date, end_date):
    """Generate random date between two dates"""
    delta = end_date - start_date
    if delta.days <= 0:
        return start_date  # Return start_date if invalid range
    random_days = random.randint(0, delta.days)
    return start_date + timedelta(days=random_days)

def random_datetime(start_date, end_date):
    """Generate random datetime between two dates"""
    delta = end_date - start_date
    total_seconds = int(delta.total_seconds())
    if total_seconds <= 0:
        return start_date  # Return start_date if invalid range
    random_seconds = random.randint(0, total_seconds)
    return start_date + timedelta(seconds=random_seconds)

# ============== DATA GENERATION FUNCTIONS ==============

def generate_customer_master_data(num_customers=3000, num_employees=50):
    """Generate Customer Master Data - All from Mumbai area for single branch"""
    print("Generating Customer Master Data...")
    
    customers = []
    today = datetime.now()
    
    # For single branch, customers are primarily from Mumbai/Maharashtra area
    local_cities = ["Mumbai", "Thane", "Navi Mumbai", "Kalyan", "Dombivli", "Panvel", "Vasai-Virar"]
    
    for i in range(1, num_customers + 1):
        gender = random.choice(["Male", "Female"])
        if gender == "Male":
            first_name = random.choice(INDIAN_FIRST_NAMES_MALE)
        else:
            first_name = random.choice(INDIAN_FIRST_NAMES_FEMALE)
        
        last_name = random.choice(INDIAN_LAST_NAMES)
        full_name = f"{first_name} {last_name}"
        
        # 85% from local area (Mumbai region), 15% from other parts
        if random.random() < 0.85:
            state = "Maharashtra"
            city = random.choice(local_cities)
        else:
            state = random.choice(INDIAN_STATES)
            city = random.choice(INDIAN_CITIES[state])
        
        dob = random_date(datetime(1960, 1, 1), datetime(2003, 12, 31))
        age = (today - dob).days // 365
        
        customer_type = random.choices(["Individual", "Business"], weights=[90, 10])[0]
        
        # Experience based on age (typically starts working at 21-23)
        if age <= 22:
            experience = 0
        elif age <= 25:
            experience = random.randint(0, 3)
        elif age <= 35:
            experience = random.randint(2, min(12, age - 22))
        elif age <= 50:
            experience = random.randint(8, min(28, age - 22))
        else:
            experience = random.randint(15, min(40, age - 22))
        
        # Education level: 1=Undergraduate, 2=Graduate, 3=Advanced/Professional
        education = random.choices([1, 2, 3], weights=[30, 45, 25])[0]
        
        # Family size (1-6 members)
        marital_status = random.choices(["Single", "Married", "Divorced", "Widowed"], weights=[25, 60, 10, 5])[0]
        if marital_status == "Single":
            family_size = random.choices([1, 2], weights=[70, 30])[0]  # Living alone or with parents
        elif marital_status == "Married":
            family_size = random.choices([2, 3, 4, 5, 6], weights=[15, 30, 35, 15, 5])[0]
        else:  # Divorced/Widowed
            family_size = random.choices([1, 2, 3, 4], weights=[40, 30, 20, 10])[0]
        
        # Income based on occupation, age, and education
        base_income = random.randint(300000, 5000000)
        if age > 40:
            base_income = int(base_income * 1.3)
        if education == 3:  # Advanced degree holders earn more
            base_income = int(base_income * 1.2)
        
        onboarding_date = random_date(datetime(2015, 1, 1), today - timedelta(days=30))
        kyc_date = onboarding_date + timedelta(days=random.randint(0, 30))
        
        # Calculate tenure in years
        tenure_years = (today - onboarding_date).days // 365
        
        risk_profile = random.choices(["Low", "Medium", "High"], weights=[60, 30, 10])[0]
        
        # Relationship Manager from the branch employees (typically RMs are employee 3-10)
        rm_id = f"EMP{str(random.randint(3, min(10, num_employees))).zfill(5)}"
        
        # Securities/Demat account - more likely for higher income customers
        has_securities = "Yes" if (random.random() < 0.15 + (0.15 if base_income > 1000000 else 0)) else "No"
        
        # Personal loan campaign acceptance - based on various factors
        # Lower income, longer tenure customers more likely to accept
        loan_acceptance_prob = 0.12
        if base_income < 800000:
            loan_acceptance_prob += 0.05
        if tenure_years > 3:
            loan_acceptance_prob += 0.03
        personal_loan_accepted = "Yes" if random.random() < loan_acceptance_prob else "No"
        
        # Customer churn - based on satisfaction, tenure, activity
        exited_prob = 0.15
        if tenure_years < 2:
            exited_prob += 0.05
        if age < 30:
            exited_prob += 0.03
        exited = "Yes" if random.random() < exited_prob else "No"
        
        # Satisfaction score (1-5)
        if exited == "Yes":
            satisfaction_score = random.choices([1, 2, 3, 4, 5], weights=[25, 30, 25, 15, 5])[0]
        else:
            satisfaction_score = random.choices([1, 2, 3, 4, 5], weights=[3, 7, 20, 40, 30])[0]
        
        customers.append({
            "Customer_ID": f"CUST{str(i).zfill(7)}",
            "Full_Name": full_name,
            "Date_of_Birth": dob.strftime("%Y-%m-%d"),
            "Age": age,
            "Gender": gender,
            "Mobile_Number": generate_mobile(),
            "Email_ID": generate_email(first_name, last_name),
            "Address_Line1": generate_address(),
            "City": city,
            "State": state,
            "Country": "India",
            "Postal_Code": str(random.randint(400001, 400104)) if city in local_cities else str(random.randint(100000, 999999)),
            "KYC_Status": random.choices(["Verified", "Pending", "Expired"], weights=[85, 10, 5])[0],
            "KYC_Verified_Date": kyc_date.strftime("%Y-%m-%d") if random.random() > 0.15 else "",
            "Customer_Type": customer_type,
            "PAN_or_Tax_ID": generate_pan(),
            "Aadhaar_Number": generate_aadhaar(),
            "Nationality": "Indian",
            "Resident_Status": random.choices(["Resident", "NRI", "NRO"], weights=[90, 7, 3])[0],
            "Marital_Status": marital_status,
            "Family_Size": family_size,
            "Education_Level": education,
            "Education_Description": {1: "Undergraduate", 2: "Graduate", 3: "Advanced/Professional"}[education],
            "Occupation": random.choice(OCCUPATIONS),
            "Experience_Years": experience,
            "Employer_Name": random.choice(["Tata Consultancy Services", "Infosys", "Wipro", "Reliance Industries", "HDFC Bank", "Self Employed", "Government of India", "State Bank of India", "L&T", "Mahindra", "Accenture", "Cognizant"]),
            "Annual_Income": base_income,
            "Customer_Segment": random.choices(["Mass", "Mass Affluent", "Affluent", "HNI", "Ultra HNI"], weights=[50, 25, 15, 8, 2])[0],
            "Risk_Profile": risk_profile,
            "Customer_Onboarding_Date": onboarding_date.strftime("%Y-%m-%d"),
            "Tenure_Years": tenure_years,
            "Relationship_Manager_ID": rm_id,
            "Preferred_Language": random.choices(["English", "Hindi", "Marathi", "Gujarati", "Tamil", "Telugu"], weights=[40, 30, 15, 5, 5, 5])[0],
            "Communication_Preference": random.choices(["Email", "SMS", "WhatsApp", "Phone Call"], weights=[35, 30, 25, 10])[0],
            "FATCA_Declaration": random.choices(["Submitted", "Pending", "Not Applicable"], weights=[75, 15, 10])[0],
            "PEP_Flag": random.choices(["No", "Yes"], weights=[98, 2])[0],
            "Deceased_Flag": random.choices(["No", "Yes"], weights=[99, 1])[0],
            "Securities_Account": has_securities,
            "Personal_Loan_Campaign_Accepted": personal_loan_accepted,
            "Exited": exited,
            "Satisfaction_Score": satisfaction_score
        })
    
    return pd.DataFrame(customers)


def generate_branch_employee_data(num_employees=50):
    """Generate Branch & Employee Data for SINGLE BRANCH"""
    print("Generating Branch & Employee Data (Single Branch)...")
    
    branches = []
    employees = []
    
    # SINGLE BRANCH - Mumbai Main Branch
    branch_code = "BR0001"
    branch_codes = [branch_code]
    
    branches.append({
        "Branch_Code": branch_code,
        "Branch_Name": "Mumbai Main Branch",
        "City": "Mumbai",
        "Region": "West",
        "Branch_Manager_ID": "EMP00001"
    })
    
    # Generate employees for the single branch
    roles = ["Branch Manager", "Assistant Manager", "Relationship Manager", "Teller", "Customer Service Executive", 
             "Loan Officer", "Operations Executive", "Compliance Officer", "IT Support", "Security Officer"]
    role_weights = [1, 2, 8, 10, 8, 6, 5, 3, 4, 3]  # Realistic distribution
    departments = ["Retail Banking", "Corporate Banking", "Loans", "Operations", "Compliance", "IT", "HR", "Finance"]
    
    # First employee is always the Branch Manager
    for i in range(1, num_employees + 1):
        gender = random.choice(["Male", "Female"])
        if gender == "Male":
            first_name = random.choice(INDIAN_FIRST_NAMES_MALE)
        else:
            first_name = random.choice(INDIAN_FIRST_NAMES_FEMALE)
        
        last_name = random.choice(INDIAN_LAST_NAMES)
        
        if i == 1:
            role = "Branch Manager"
            dept = "Retail Banking"
        else:
            role = random.choices(roles, weights=role_weights)[0]
            if role == "Branch Manager":
                role = "Assistant Manager"  # Only one branch manager
            dept = random.choice(departments)
        
        employees.append({
            "Employee_ID": f"EMP{str(i).zfill(5)}",
            "Employee_Name": f"{first_name} {last_name}",
            "Role": role,
            "Department": dept,
            "Branch_Code": branch_code,  # All employees in single branch
            "Joining_Date": random_date(datetime(2010, 1, 1), datetime(2024, 12, 31)).strftime("%Y-%m-%d"),
            "Performance_Rating": round(random.uniform(2.5, 5.0), 1)
        })
    
    return pd.DataFrame(branches), pd.DataFrame(employees), branch_codes


def generate_account_data(customer_df, branch_codes, num_accounts=5000):
    """Generate Account Data - All accounts in single branch"""
    print("Generating Account Data...")
    
    accounts = []
    customer_ids = customer_df["Customer_ID"].tolist()
    today = datetime.now()
    
    # Single branch and single bank for consistency
    branch = branch_codes[0]  # BR0001
    bank = ("ABC Bank", "ABCB")  # Single bank for the branch
    
    # Each customer gets at least one account
    for idx, cust_id in enumerate(customer_ids):
        # Get customer onboarding date
        cust_onboarding = datetime.strptime(customer_df.iloc[idx]["Customer_Onboarding_Date"], "%Y-%m-%d")
        
        # Primary account (savings or current)
        account_type = random.choices(["Savings", "Current"], weights=[80, 20])[0]
        opening_date = cust_onboarding + timedelta(days=random.randint(0, 7))
        
        balance = random.randint(5000, 5000000)
        min_balance = 10000 if account_type == "Savings" else 25000
        
        status = random.choices(["Active", "Dormant", "Frozen"], weights=[90, 8, 2])[0]
        
        accounts.append({
            "Account_Number": generate_account_number(),
            "Customer_ID": cust_id,
            "Account_Type": account_type,
            "Account_Status": status,
            "Branch_Code": branch,
            "IFSC_or_SWIFT_Code": generate_ifsc(bank[1], 1),  # Single branch IFSC
            "Opening_Date": opening_date.strftime("%Y-%m-%d"),
            "Closing_Date": "",
            "Current_Balance": balance,
            "Available_Balance": int(balance * random.uniform(0.8, 1.0)),
            "Minimum_Balance_Required": min_balance,
            "Interest_Rate": round(random.uniform(2.5, 4.0), 2) if account_type == "Savings" else 0,
            "Last_Transaction_Date": random_date(opening_date, today).strftime("%Y-%m-%d"),
            "Last_Interest_Credit_Date": random_date(opening_date, today).strftime("%Y-%m-%d"),
            "Overdraft_Limit": random.choice([0, 10000, 25000, 50000, 100000]) if account_type == "Current" else 0,
            "Nominee_Name": f"{random.choice(INDIAN_FIRST_NAMES_MALE + INDIAN_FIRST_NAMES_FEMALE)} {random.choice(INDIAN_LAST_NAMES)}",
            "Joint_Account_Flag": random.choices(["Yes", "No"], weights=[15, 85])[0],
            "SMS_Alert_Enabled": random.choices(["Yes", "No"], weights=[80, 20])[0],
            "Email_Alert_Enabled": random.choices(["Yes", "No"], weights=[65, 35])[0],
            "Debit_Card_Linked": random.choices(["Yes", "No"], weights=[90, 10])[0],
            "NetBanking_Enabled": random.choices(["Yes", "No"], weights=[75, 25])[0],
            "Mobile_Banking_Enabled": random.choices(["Yes", "No"], weights=[70, 30])[0],
            "Cheque_Book_Issued": random.choices(["Yes", "No"], weights=[60, 40])[0],
            "Statement_Frequency": random.choice(["Monthly", "Quarterly", "Half-Yearly", "Yearly"]),
            "Lien_Amount": 0,
            "Hold_Amount": random.choice([0, 0, 0, 5000, 10000])
        })
    
    # Add more accounts (FD, additional savings) to reach target
    remaining = num_accounts - len(accounts)
    for _ in range(remaining):
        cust_idx = random.randint(0, len(customer_ids) - 1)
        cust_id = customer_ids[cust_idx]
        cust_onboarding = datetime.strptime(customer_df.iloc[cust_idx]["Customer_Onboarding_Date"], "%Y-%m-%d")
        
        account_type = random.choices(["Savings", "Current", "FD"], weights=[30, 20, 50])[0]
        opening_date = random_date(cust_onboarding, today - timedelta(days=30))
        
        if account_type == "FD":
            balance = random.randint(50000, 10000000)
            interest_rate = round(random.uniform(6.0, 7.5), 2)
            min_balance = 0
        else:
            balance = random.randint(5000, 2000000)
            interest_rate = round(random.uniform(2.5, 4.0), 2) if account_type == "Savings" else 0
            min_balance = 10000 if account_type == "Savings" else 25000
        
        status = random.choices(["Active", "Dormant", "Closed"], weights=[85, 10, 5])[0]
        
        # Calculate closing date safely
        closing_date = ""
        if status == "Closed":
            min_close_date = opening_date + timedelta(days=30)
            if min_close_date < today:
                closing_date = random_date(min_close_date, today).strftime("%Y-%m-%d")
            else:
                closing_date = today.strftime("%Y-%m-%d")
        
        accounts.append({
            "Account_Number": generate_account_number(),
            "Customer_ID": cust_id,
            "Account_Type": account_type,
            "Account_Status": status,
            "Branch_Code": branch,  # Single branch
            "IFSC_or_SWIFT_Code": generate_ifsc(bank[1], 1),  # Single branch IFSC
            "Opening_Date": opening_date.strftime("%Y-%m-%d"),
            "Closing_Date": closing_date,
            "Current_Balance": balance if status != "Closed" else 0,
            "Available_Balance": int(balance * random.uniform(0.8, 1.0)) if status != "Closed" else 0,
            "Minimum_Balance_Required": min_balance,
            "Interest_Rate": interest_rate,
            "Last_Transaction_Date": random_date(opening_date, today).strftime("%Y-%m-%d"),
            "Last_Interest_Credit_Date": random_date(opening_date, today).strftime("%Y-%m-%d"),
            "Overdraft_Limit": random.choice([0, 10000, 25000, 50000]) if account_type == "Current" else 0,
            "Nominee_Name": f"{random.choice(INDIAN_FIRST_NAMES_MALE + INDIAN_FIRST_NAMES_FEMALE)} {random.choice(INDIAN_LAST_NAMES)}",
            "Joint_Account_Flag": random.choices(["Yes", "No"], weights=[10, 90])[0],
            "SMS_Alert_Enabled": random.choices(["Yes", "No"], weights=[80, 20])[0],
            "Email_Alert_Enabled": random.choices(["Yes", "No"], weights=[65, 35])[0],
            "Debit_Card_Linked": random.choices(["Yes", "No"], weights=[85, 15])[0] if account_type != "FD" else "No",
            "NetBanking_Enabled": random.choices(["Yes", "No"], weights=[75, 25])[0],
            "Mobile_Banking_Enabled": random.choices(["Yes", "No"], weights=[70, 30])[0],
            "Cheque_Book_Issued": random.choices(["Yes", "No"], weights=[55, 45])[0] if account_type != "FD" else "No",
            "Statement_Frequency": random.choice(["Monthly", "Quarterly", "Half-Yearly", "Yearly"]),
            "Lien_Amount": 0,
            "Hold_Amount": random.choice([0, 0, 0, 5000, 10000])
        })
    
    return pd.DataFrame(accounts)


def generate_transaction_data(account_df, customer_df, num_transactions=15000):
    """Generate Transaction Data"""
    print("Generating Transaction Data...")
    
    transactions = []
    account_numbers = account_df["Account_Number"].tolist()
    account_to_customer = dict(zip(account_df["Account_Number"], account_df["Customer_ID"]))
    
    today = datetime.now()
    channels = ["UPI", "NEFT", "RTGS", "ATM", "Branch", "Cheque", "IMPS"]
    channel_weights = [40, 15, 10, 15, 10, 5, 5]
    
    for i in range(1, num_transactions + 1):
        account = random.choice(account_numbers)
        customer_id = account_to_customer[account]
        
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
        else:
            amount = random.randint(500, 200000)
        
        status = random.choices(["Success", "Failed", "Reversed"], weights=[95, 4, 1])[0]
        
        # Counterparty
        counterparty_account = generate_account_number() if trans_type == "Debit" else ""
        counterparty_bank = random.choice(INDIAN_BANKS)[0] if counterparty_account else ""
        
        merchant = ""
        merchant_category = ""
        if channel == "UPI" and trans_type == "Debit":
            merchant = random.choice(MERCHANT_NAMES)
            merchant_category = random.choice(MERCHANT_CATEGORIES)
        
        # Location - primarily Mumbai area for single branch
        local_cities = ["Mumbai", "Thane", "Navi Mumbai", "Kalyan", "Dombivli", "Panvel"]
        if random.random() < 0.85:
            city = random.choice(local_cities)
            state = "Maharashtra"
        else:
            state = random.choice(INDIAN_STATES)
            city = random.choice(INDIAN_CITIES[state])
        
        transactions.append({
            "Transaction_ID": f"TXN{str(i).zfill(10)}",
            "Account_Number": account,
            "Customer_ID": customer_id,
            "Transaction_Date": trans_datetime.strftime("%Y-%m-%d"),
            "Transaction_Time": trans_datetime.strftime("%H:%M:%S"),
            "Transaction_Type": trans_type,
            "Channel": channel,
            "Amount": amount,
            "Currency": "INR",
            "Transaction_Status": status,
            "Counterparty_Account": counterparty_account,
            "Counterparty_Bank": counterparty_bank,
            "Merchant_Name": merchant,
            "Merchant_Category": merchant_category,
            "Reference_Number": ''.join(random.choices(string.ascii_uppercase + string.digits, k=12)),
            "Description": f"{trans_type} via {channel}" + (f" at {merchant}" if merchant else ""),
            "Location": f"{city}, {state}",
            "Device_ID": f"DEV{random.randint(100000, 999999)}" if channel in ["UPI", "ATM"] else "",
            "IP_Address": generate_ip() if channel in ["UPI", "NEFT", "RTGS", "IMPS"] else ""
        })
    
    return pd.DataFrame(transactions)


def generate_loan_data(customer_df, num_loans=2000):
    """Generate Loan Data"""
    print("Generating Loan Data...")
    
    loans = []
    customer_ids = customer_df["Customer_ID"].tolist()
    today = datetime.now()
    
    loan_types = ["Home", "Personal", "Auto", "Education", "Gold", "Business"]
    loan_weights = [25, 30, 20, 10, 10, 5]
    
    for i in range(1, num_loans + 1):
        cust_idx = random.randint(0, len(customer_ids) - 1)
        cust_id = customer_ids[cust_idx]
        cust_onboarding = datetime.strptime(customer_df.iloc[cust_idx]["Customer_Onboarding_Date"], "%Y-%m-%d")
        
        loan_type = random.choices(loan_types, weights=loan_weights)[0]
        
        # Loan amount based on type
        if loan_type == "Home":
            loan_amount = random.randint(2000000, 50000000)
            tenure = random.choice([120, 180, 240, 300, 360])
            interest_rate = round(random.uniform(8.0, 10.5), 2)
            collateral = "Property"
        elif loan_type == "Personal":
            loan_amount = random.randint(100000, 2500000)
            tenure = random.choice([12, 24, 36, 48, 60])
            interest_rate = round(random.uniform(10.5, 16.0), 2)
            collateral = ""
        elif loan_type == "Auto":
            loan_amount = random.randint(300000, 3000000)
            tenure = random.choice([36, 48, 60, 72, 84])
            interest_rate = round(random.uniform(7.5, 11.0), 2)
            collateral = "Vehicle"
        elif loan_type == "Education":
            loan_amount = random.randint(500000, 5000000)
            tenure = random.choice([60, 84, 120, 180])
            interest_rate = round(random.uniform(8.0, 12.0), 2)
            collateral = ""
        elif loan_type == "Gold":
            loan_amount = random.randint(50000, 1000000)
            tenure = random.choice([6, 12, 24, 36])
            interest_rate = round(random.uniform(7.0, 10.0), 2)
            collateral = "Gold"
        else:  # Business
            loan_amount = random.randint(500000, 10000000)
            tenure = random.choice([36, 60, 84, 120])
            interest_rate = round(random.uniform(9.0, 14.0), 2)
            collateral = random.choice(["Property", "Inventory", "Equipment"])
        
        # Calculate EMI
        monthly_rate = interest_rate / 12 / 100
        emi = int(loan_amount * monthly_rate * ((1 + monthly_rate) ** tenure) / (((1 + monthly_rate) ** tenure) - 1))
        
        disbursement_date = random_date(max(cust_onboarding, datetime(2018, 1, 1)), today - timedelta(days=90))
        maturity_date = disbursement_date + timedelta(days=tenure * 30)
        
        # Calculate outstanding based on time elapsed
        months_elapsed = min((today - disbursement_date).days // 30, tenure)
        principal_paid_ratio = months_elapsed / tenure
        outstanding = int(loan_amount * (1 - principal_paid_ratio * 0.8))
        
        status = "Active"
        if maturity_date < today:
            status = random.choices(["Closed", "NPA"], weights=[90, 10])[0]
            outstanding = 0 if status == "Closed" else outstanding
        elif random.random() < 0.03:
            status = "NPA"
        
        # Calculate processing fee
        if loan_type == "Home":
            processing_fee = min(loan_amount * 0.005, 50000)
        elif loan_type == "Personal":
            processing_fee = loan_amount * 0.02
        elif loan_type == "Auto":
            processing_fee = loan_amount * 0.015
        else:
            processing_fee = loan_amount * 0.01
        
        # Days past due for NPA tracking
        if status == "NPA":
            dpd = random.choice([90, 120, 180, 270, 365])
        elif status == "Active" and random.random() < 0.15:
            dpd = random.choice([0, 15, 30, 45, 60])
        else:
            dpd = 0
        
        loans.append({
            "Loan_ID": f"LN{str(i).zfill(8)}",
            "Customer_ID": cust_id,
            "Loan_Type": loan_type,
            "Loan_Amount": loan_amount,
            "Disbursed_Amount": int(loan_amount * random.uniform(0.95, 1.0)),
            "Processing_Fee": int(processing_fee),
            "Interest_Rate": interest_rate,
            "Tenure_Months": tenure,
            "EMI_Amount": emi,
            "EMI_Due_Date": random.randint(1, 28),
            "EMIs_Paid": months_elapsed,
            "EMIs_Remaining": max(0, tenure - months_elapsed),
            "Outstanding_Principal": outstanding,
            "Outstanding_Interest": int(outstanding * (interest_rate / 100) / 12),
            "Total_Outstanding": outstanding + int(outstanding * (interest_rate / 100) / 12),
            "Loan_Status": status,
            "Days_Past_Due": dpd,
            "DPD_Bucket": "0" if dpd == 0 else "1-30" if dpd <= 30 else "31-60" if dpd <= 60 else "61-90" if dpd <= 90 else "90+",
            "Disbursement_Date": disbursement_date.strftime("%Y-%m-%d"),
            "First_EMI_Date": (disbursement_date + timedelta(days=30)).strftime("%Y-%m-%d"),
            "Maturity_Date": maturity_date.strftime("%Y-%m-%d"),
            "Last_Payment_Date": random_date(disbursement_date, today).strftime("%Y-%m-%d") if status != "Closed" else "",
            "Collateral_Type": collateral,
            "Collateral_Value": int(loan_amount * random.uniform(1.1, 1.5)) if collateral else 0,
            "LTV_Ratio": round(loan_amount / (int(loan_amount * random.uniform(1.1, 1.5))) * 100, 2) if collateral else 0,
            "Guarantor_Required": "Yes" if loan_type in ["Personal", "Education", "Business"] else "No",
            "Credit_Score_at_Sanction": random.randint(650, 850),
            "Prepayment_Allowed_Flag": random.choices(["Yes", "No"], weights=[80, 20])[0],
            "Prepayment_Penalty_Percent": round(random.uniform(1, 4), 2) if random.random() > 0.3 else 0,
            "Restructured_Flag": random.choices(["No", "Yes"], weights=[95, 5])[0],
            "Moratorium_Availed": random.choices(["No", "Yes"], weights=[92, 8])[0],
            "Insurance_Linked": random.choices(["Yes", "No"], weights=[70, 30])[0] if loan_type in ["Home", "Auto"] else "No",
            "Sanction_Authority": f"EMP{str(random.randint(1, 10)).zfill(5)}",
            "Loan_Purpose": random.choice(["Purchase", "Construction", "Renovation", "Refinance", "Working Capital", "Personal Use"]) if loan_type in ["Home", "Business"] else ""
        })
    
    return pd.DataFrame(loans)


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
        
        # Get customer's account for payments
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
            "Reference_Number": ''.join(random.choices(string.ascii_uppercase + string.digits, k=12)),
            "Transaction_Status": "Success",
            "Remarks": f"Loan disbursement for {loan['Loan_Type']} loan"
        })
        transaction_counter += 1
        
        # 2. Generate EMI payment transactions
        months_elapsed = min((today - disbursement_date).days // 30, tenure)
        outstanding = loan_amount
        monthly_rate = interest_rate / 12 / 100
        
        for month in range(1, months_elapsed + 1):
            emi_date = disbursement_date + timedelta(days=30 * month)
            if emi_date > today:
                break
            
            # Calculate interest and principal components
            interest_component = int(outstanding * monthly_rate)
            principal_component = emi_amount - interest_component
            outstanding = max(0, outstanding - principal_component)
            
            # Some EMIs might be delayed or missed for NPA loans
            if loan_status == "NPA" and random.random() < 0.3:
                status = random.choice(["Failed", "Delayed"])
            else:
                status = "Success"
            
            payment_modes = ["Auto Debit", "NEFT", "UPI", "Branch", "Cheque"]
            payment_weights = [50, 20, 15, 10, 5]
            
            loan_transactions.append({
                "Loan_Transaction_ID": f"LTX{str(transaction_counter).zfill(10)}",
                "Loan_ID": loan_id,
                "Customer_ID": customer_id,
                "Linked_Account_Number": customer_account,
                "Transaction_Date": emi_date.strftime("%Y-%m-%d"),
                "Transaction_Type": "EMI Payment",
                "Amount": emi_amount,
                "Principal_Component": principal_component,
                "Interest_Component": interest_component,
                "Outstanding_After_Transaction": outstanding,
                "Payment_Mode": random.choices(payment_modes, weights=payment_weights)[0],
                "Reference_Number": ''.join(random.choices(string.ascii_uppercase + string.digits, k=12)),
                "Transaction_Status": status,
                "Remarks": f"EMI {month} of {tenure}"
            })
            transaction_counter += 1
        
        # 3. Some loans have prepayments
        if loan["Prepayment_Allowed_Flag"] == "Yes" and random.random() < 0.15 and loan_status == "Active":
            prepay_date = random_date(disbursement_date + timedelta(days=180), today)
            max_prepay = max(50000, min(500000, int(loan_amount * 0.3)))
            prepay_amount = random.randint(50000, max_prepay)
            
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
                "Reference_Number": ''.join(random.choices(string.ascii_uppercase + string.digits, k=12)),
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
                    "Transaction_Type": "Loan Closure",
                    "Amount": 0,
                    "Principal_Component": 0,
                    "Interest_Component": 0,
                    "Outstanding_After_Transaction": 0,
                    "Payment_Mode": "System",
                    "Reference_Number": ''.join(random.choices(string.ascii_uppercase + string.digits, k=12)),
                    "Transaction_Status": "Success",
                    "Remarks": "Loan fully repaid and closed"
                })
                transaction_counter += 1
    
    return pd.DataFrame(loan_transactions)


def generate_remittance_data(customer_df, account_df, num_remittances=1500):
    """Generate Remittance Data - Domestic and International transfers"""
    print("Generating Remittance Data...")
    
    remittances = []
    customer_ids = customer_df["Customer_ID"].tolist()
    today = datetime.now()
    
    # Create account lookup
    customer_accounts = {}
    for _, row in account_df.iterrows():
        cust_id = row["Customer_ID"]
        if cust_id not in customer_accounts:
            customer_accounts[cust_id] = []
        customer_accounts[cust_id].append(row["Account_Number"])
    
    # Remittance destinations
    domestic_states = ["Maharashtra", "Karnataka", "Tamil Nadu", "Gujarat", "Rajasthan", 
                       "Uttar Pradesh", "West Bengal", "Kerala", "Delhi", "Punjab"]
    
    international_countries = [
        ("United States", "USD", 83.5),
        ("United Kingdom", "GBP", 105.2),
        ("United Arab Emirates", "AED", 22.7),
        ("Singapore", "SGD", 62.1),
        ("Canada", "CAD", 61.8),
        ("Australia", "AUD", 54.3),
        ("Germany", "EUR", 90.5),
        ("Saudi Arabia", "SAR", 22.3),
        ("Qatar", "QAR", 22.9),
        ("Kuwait", "KWD", 271.5)
    ]
    
    remittance_purposes = {
        "Domestic": ["Family Maintenance", "Education Fees", "Medical Expenses", "Property Purchase",
                    "Business Payment", "Loan Repayment", "Investment", "Gift", "Rent Payment"],
        "International": ["Family Maintenance", "Education Abroad", "Medical Treatment", "Property Investment",
                         "Business Payment", "Gift/Donation", "Travel Expenses", "Immigration Fees"]
    }
    
    for i in range(1, num_remittances + 1):
        cust_idx = random.randint(0, len(customer_ids) - 1)
        cust_id = customer_ids[cust_idx]
        
        # Get sender account
        sender_account = customer_accounts.get(cust_id, ["N/A"])[0]
        
        # 70% domestic, 30% international
        is_international = random.random() < 0.30
        
        remit_datetime = random_datetime(datetime(2024, 1, 1), today)
        
        if is_international:
            country, currency, exchange_rate = random.choice(international_countries)
            amount_inr = random.randint(50000, 2000000)
            amount_foreign = round(amount_inr / exchange_rate, 2)
            remit_type = "International"
            purpose = random.choice(remittance_purposes["International"])
            channel = random.choice(["SWIFT", "Wire Transfer", "Western Union", "Branch"])
            beneficiary_bank = f"{random.choice(['Citibank', 'HSBC', 'Standard Chartered', 'Bank of America', 'Barclays'])} - {country}"
            processing_time = random.choice(["1-2 Business Days", "2-3 Business Days", "3-5 Business Days"])
            charges = random.randint(500, 2500)
        else:
            state = random.choice(domestic_states)
            currency = "INR"
            exchange_rate = 1.0
            amount_inr = random.randint(5000, 500000)
            amount_foreign = amount_inr
            remit_type = "Domestic"
            purpose = random.choice(remittance_purposes["Domestic"])
            channel = random.choice(["NEFT", "RTGS", "IMPS", "UPI"])
            beneficiary_bank = random.choice(["State Bank of India", "ICICI Bank", "HDFC Bank", "Axis Bank", 
                                              "Punjab National Bank", "Bank of Baroda", "Canara Bank", "Union Bank"])
            processing_time = "Instant" if channel in ["IMPS", "UPI"] else "Same Day" if channel == "RTGS" else "2-4 Hours"
            charges = 0 if channel == "UPI" else random.choice([0, 5, 10, 25])
            country = "India"
        
        status = random.choices(["Completed", "Pending", "Failed", "Cancelled"], weights=[85, 8, 5, 2])[0]
        
        # Beneficiary details
        beneficiary_name = f"{random.choice(INDIAN_FIRST_NAMES_MALE + INDIAN_FIRST_NAMES_FEMALE)} {random.choice(INDIAN_LAST_NAMES)}"
        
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
            "Exchange_Rate": exchange_rate,
            "Beneficiary_Name": beneficiary_name,
            "Beneficiary_Account": generate_account_number(),
            "Beneficiary_Bank": beneficiary_bank,
            "Beneficiary_Country": country,
            "Purpose": purpose,
            "Channel": channel,
            "Processing_Time": processing_time,
            "Charges": charges,
            "Status": status,
            "Reference_Number": ''.join(random.choices(string.ascii_uppercase + string.digits, k=16)),
            "Remarks": f"{remit_type} transfer to {beneficiary_name}" if status == "Completed" else f"Transfer {status.lower()}"
        })
    
    return pd.DataFrame(remittances)


def generate_cheque_data(customer_df, account_df, transaction_df, num_cheques=2000):
    """Generate Cheque Data - Cheque books, issued cheques, cleared/bounced cheques"""
    print("Generating Cheque Data...")
    
    cheques = []
    today = datetime.now()
    
    # Create account lookup with account details
    account_info = {}
    for _, row in account_df.iterrows():
        acc_num = row["Account_Number"]
        account_info[acc_num] = {
            "Customer_ID": row["Customer_ID"],
            "Account_Type": row["Account_Type"],
            "IFSC": row["IFSC_or_SWIFT_Code"],
            "Opening_Date": row["Opening_Date"]
        }
    
    # Get accounts that can have cheque books (Savings/Current only, not FD)
    eligible_accounts = [acc for acc, info in account_info.items() 
                        if info["Account_Type"] in ["Savings", "Current"]]
    
    # Filter cheque transactions from transaction_df for linking
    cheque_transactions = transaction_df[transaction_df["Channel"] == "Cheque"]["Transaction_ID"].tolist()
    
    # Bounce reasons
    bounce_reasons = [
        "Insufficient Funds",
        "Signature Mismatch", 
        "Account Closed",
        "Payment Stopped by Drawer",
        "Cheque Post-Dated",
        "Cheque Stale/Expired",
        "Amount in Words and Figures Differ",
        "Alterations on Cheque",
        "Drawer's Signature Required",
        "Account Frozen"
    ]
    
    # Payee types
    payee_types = {
        "Individual": [
            f"{random.choice(INDIAN_FIRST_NAMES_MALE + INDIAN_FIRST_NAMES_FEMALE)} {random.choice(INDIAN_LAST_NAMES)}"
            for _ in range(50)
        ],
        "Business": [
            "Reliance Industries Ltd", "Tata Motors", "Infosys Technologies", "Wipro Ltd",
            "Hindustan Unilever", "ITC Limited", "Larsen & Toubro", "Mahindra & Mahindra",
            "Bajaj Auto", "Hero MotoCorp", "Maruti Suzuki", "Asian Paints", "Nestle India",
            "Britannia Industries", "Godrej Consumer", "Dabur India", "Marico Ltd",
            "Apollo Hospitals", "Fortis Healthcare", "Max Healthcare", "DLF Ltd", "Prestige Estates"
        ],
        "Utility": [
            "MSEB - Electricity Bill", "Mahanagar Gas Ltd", "MTNL Telephone", "Tata Power",
            "BEST Undertaking", "BMC Property Tax", "Reliance Energy", "Adani Gas",
            "Airtel Broadband", "Jio Fiber", "BSNL", "Income Tax Department"
        ],
        "Education": [
            "Mumbai University", "IIT Bombay", "NMIMS University", "Symbiosis Institute",
            "St. Xavier's College", "Narsee Monjee School", "Ryan International", "DPS School"
        ],
        "Government": [
            "Income Tax Department", "GST Council", "Maharashtra State Govt", "Municipal Corporation",
            "Passport Office", "RTO Maharashtra", "Customs Department", "EPFO"
        ]
    }
    
    # Generate cheque books and cheques
    cheque_book_counter = 1
    cheque_counter = 1
    
    for i in range(1, num_cheques + 1):
        account = random.choice(eligible_accounts)
        acc_info = account_info[account]
        customer_id = acc_info["Customer_ID"]
        
        # Cheque book details
        cheque_book_series = f"CB{str(cheque_book_counter).zfill(6)}"
        if i % 25 == 1:  # New cheque book every 25 cheques
            cheque_book_counter += 1
        
        # Cheque number (6 digits, sequential within book)
        cheque_number = f"{random.randint(100000, 999999)}"
        
        # MICR Code (9 digits: City code + Bank code + Branch code)
        micr_code = f"400002{str(random.randint(100, 999))}"  # Mumbai MICR format
        
        # Issue and cheque dates
        acc_opening = datetime.strptime(acc_info["Opening_Date"], "%Y-%m-%d")
        issue_date = random_date(max(acc_opening, datetime(2023, 1, 1)), today - timedelta(days=7))
        
        # Cheque date can be same day, future dated, or past
        date_type = random.choices(["Same Day", "Future", "Past"], weights=[50, 20, 30])[0]
        if date_type == "Same Day":
            cheque_date = issue_date
        elif date_type == "Future":
            cheque_date = issue_date + timedelta(days=random.randint(1, 90))
        else:
            cheque_date = issue_date - timedelta(days=random.randint(1, 30))
        
        # Ensure cheque_date is not in the future beyond today for processing
        if cheque_date > today:
            cheque_status = "Issued"
            clearing_date = ""
            bounce_reason = ""
            linked_transaction = ""
        else:
            # Cheque can be: Cleared, Bounced, Stopped, Expired
            status_weights = [70, 15, 8, 5, 2]  # Cleared, Bounced, Stopped, Expired, Issued
            cheque_status = random.choices(["Cleared", "Bounced", "Stopped", "Expired", "Issued"], 
                                          weights=status_weights)[0]
            
            if cheque_status == "Cleared":
                clearing_date = (cheque_date + timedelta(days=random.randint(1, 3))).strftime("%Y-%m-%d")
                bounce_reason = ""
                # Link to a cheque transaction if available
                linked_transaction = random.choice(cheque_transactions) if cheque_transactions and random.random() > 0.5 else ""
            elif cheque_status == "Bounced":
                clearing_date = ""
                bounce_reason = random.choice(bounce_reasons)
                linked_transaction = ""
            elif cheque_status == "Stopped":
                clearing_date = ""
                bounce_reason = "Payment Stopped by Drawer"
                linked_transaction = ""
            elif cheque_status == "Expired":
                clearing_date = ""
                bounce_reason = "Cheque Stale/Expired (>3 months)"
                linked_transaction = ""
            else:
                clearing_date = ""
                bounce_reason = ""
                linked_transaction = ""
        
        # Cheque amount
        if acc_info["Account_Type"] == "Current":
            amount = random.randint(10000, 1000000)
        else:
            amount = random.randint(1000, 200000)
        
        # Payee selection
        payee_category = random.choices(
            ["Individual", "Business", "Utility", "Education", "Government"],
            weights=[40, 25, 20, 8, 7]
        )[0]
        if payee_category == "Individual":
            payee_name = f"{random.choice(INDIAN_FIRST_NAMES_MALE + INDIAN_FIRST_NAMES_FEMALE)} {random.choice(INDIAN_LAST_NAMES)}"
        else:
            payee_name = random.choice(payee_types[payee_category])
        
        # Presentation bank (for cleared/bounced cheques)
        presentation_banks = ["State Bank of India", "ICICI Bank", "HDFC Bank", "Axis Bank", 
                             "Punjab National Bank", "Bank of Baroda", "Kotak Mahindra Bank",
                             "Yes Bank", "IndusInd Bank", "Federal Bank", "ABC Bank"]
        presentation_bank = random.choice(presentation_banks) if cheque_status in ["Cleared", "Bounced"] else ""
        
        # Cheque type
        cheque_types = ["Bearer", "Order", "Crossed", "Account Payee"]
        cheque_type = random.choices(cheque_types, weights=[20, 25, 25, 30])[0]
        
        cheques.append({
            "Cheque_ID": f"CHQ{str(i).zfill(8)}",
            "Cheque_Number": cheque_number,
            "Cheque_Book_Series": cheque_book_series,
            "Account_Number": account,
            "Customer_ID": customer_id,
            "MICR_Code": micr_code,
            "Cheque_Type": cheque_type,
            "Issue_Date": issue_date.strftime("%Y-%m-%d"),
            "Cheque_Date": cheque_date.strftime("%Y-%m-%d"),
            "Payee_Name": payee_name,
            "Payee_Category": payee_category,
            "Amount": amount,
            "Amount_In_Words": f"Rupees {amount:,} Only",
            "Cheque_Status": cheque_status,
            "Presentation_Date": cheque_date.strftime("%Y-%m-%d") if cheque_status in ["Cleared", "Bounced"] else "",
            "Presentation_Bank": presentation_bank,
            "Clearing_Date": clearing_date,
            "Bounce_Reason": bounce_reason,
            "Linked_Transaction_ID": linked_transaction,
            "Remarks": f"Cheque {cheque_status.lower()}" + (f" - {bounce_reason}" if bounce_reason and cheque_status == "Bounced" else "")
        })
    
    return pd.DataFrame(cheques)


def generate_credit_card_data(customer_df, num_cards=2500):
    """Generate Credit Card Data"""
    print("Generating Credit Card Data...")
    
    cards = []
    customer_ids = customer_df["Customer_ID"].tolist()
    today = datetime.now()
    
    card_types = ["Platinum", "Gold", "Silver", "Titanium", "Classic", "Signature", "Infinite"]
    card_weights = [15, 25, 30, 10, 10, 5, 5]
    
    for i in range(1, num_cards + 1):
        cust_idx = random.randint(0, len(customer_ids) - 1)
        cust_id = customer_ids[cust_idx]
        
        card_type = random.choices(card_types, weights=card_weights)[0]
        
        # Credit limit based on card type
        if card_type in ["Infinite", "Signature"]:
            credit_limit = random.randint(500000, 2000000)
        elif card_type in ["Platinum", "Titanium"]:
            credit_limit = random.randint(200000, 700000)
        elif card_type == "Gold":
            credit_limit = random.randint(100000, 300000)
        else:
            credit_limit = random.randint(25000, 150000)
        
        utilization = random.uniform(0, 0.8)
        outstanding = int(credit_limit * utilization)
        available = credit_limit - outstanding
        
        status = random.choices(["Active", "Blocked", "Expired"], weights=[90, 5, 5])[0]
        
        last_payment = random_date(today - timedelta(days=60), today - timedelta(days=1))
        
        # Calculate average monthly spending (CCAvg)
        avg_monthly_spending = random.randint(5000, int(credit_limit * 0.4)) if status == "Active" else 0
        
        cards.append({
            "Card_Number": generate_card_number(),
            "Customer_ID": cust_id,
            "Card_Type": card_type,
            "Card_Status": status,
            "Credit_Limit": credit_limit,
            "Available_Limit": available if status == "Active" else 0,
            "Billing_Cycle_Date": random.randint(1, 28),
            "Due_Date": random.randint(1, 28),
            "Minimum_Due": max(int(outstanding * 0.05), 500) if outstanding > 0 else 0,
            "Outstanding_Balance": outstanding if status == "Active" else 0,
            "Last_Payment_Date": last_payment.strftime("%Y-%m-%d"),
            "Avg_Monthly_Spending": avg_monthly_spending,
            "Reward_Points": random.randint(0, 50000),
            "International_Usage_Flag": random.choices(["Enabled", "Disabled"], weights=[70, 30])[0]
        })
    
    return pd.DataFrame(cards)


def generate_risk_fraud_data(customer_df, account_df, transaction_df, num_alerts=800):
    """Generate Risk & Fraud Data"""
    print("Generating Risk & Fraud Data...")
    
    alerts = []
    customer_ids = customer_df["Customer_ID"].tolist()
    account_numbers = account_df["Account_Number"].tolist()
    transaction_ids = transaction_df["Transaction_ID"].tolist()
    today = datetime.now()
    
    alert_types = ["AML", "Fraud", "Compliance"]
    alert_weights = [40, 35, 25]
    
    rules = {
        "AML": ["Large cash transaction", "Structuring detected", "High-risk country transfer", 
                "Unusual pattern", "PEP transaction", "Sanctioned entity"],
        "Fraud": ["Unusual login location", "Multiple failed attempts", "Card not present high value",
                  "Velocity breach", "Device fingerprint mismatch", "Account takeover attempt"],
        "Compliance": ["KYC expired", "Missing documentation", "Regulatory reporting due",
                       "Risk rating change", "Dormant account activity", "Large value transaction"]
    }
    
    for i in range(1, num_alerts + 1):
        alert_type = random.choices(alert_types, weights=alert_weights)[0]
        
        alert_date = random_datetime(datetime(2024, 1, 1), today)
        status = random.choices(["Open", "Closed", "Escalated"], weights=[30, 55, 15])[0]
        
        alerts.append({
            "Alert_ID": f"ALT{str(i).zfill(7)}",
            "Customer_ID": random.choice(customer_ids),
            "Account_Number": random.choice(account_numbers),
            "Risk_Score": random.randint(50, 100),
            "Alert_Type": alert_type,
            "Triggered_Rule": random.choice(rules[alert_type]),
            "Alert_Date": alert_date.strftime("%Y-%m-%d %H:%M:%S"),
            "Alert_Status": status,
            "Investigation_Notes": f"Alert under review by compliance team" if status != "Closed" else "No suspicious activity confirmed",
            "Freeze_Flag": "Yes" if status == "Escalated" and random.random() > 0.6 else "No",
            "Freeze_Date": alert_date.strftime("%Y-%m-%d") if status == "Escalated" and random.random() > 0.6 else "",
            "Suspicious_Transaction_ID": random.choice(transaction_ids) if alert_type == "Fraud" else ""
        })
    
    return pd.DataFrame(alerts)


def generate_digital_banking_data(customer_df, num_records=3500):
    """Generate Digital Banking / Channel Data"""
    print("Generating Digital Banking Data...")
    
    digital_data = []
    customer_ids = customer_df["Customer_ID"].tolist()
    today = datetime.now()
    
    device_types = ["Android", "iOS", "Windows", "MacOS", "Linux"]
    device_weights = [45, 35, 12, 6, 2]
    
    os_versions = {
        "Android": ["Android 12", "Android 13", "Android 14"],
        "iOS": ["iOS 16", "iOS 17", "iOS 18"],
        "Windows": ["Windows 10", "Windows 11"],
        "MacOS": ["macOS Ventura", "macOS Sonoma"],
        "Linux": ["Ubuntu 22.04", "Ubuntu 24.04"]
    }
    
    app_versions = ["5.0.1", "5.1.0", "5.2.3", "5.3.0", "6.0.0", "6.1.2"]
    
    for i in range(1, num_records + 1):
        cust_id = random.choice(customer_ids)
        device_type = random.choices(device_types, weights=device_weights)[0]
        
        last_login = random_datetime(today - timedelta(days=30), today)
        
        digital_data.append({
            "Login_ID": f"USR{str(i).zfill(8)}",
            "Customer_ID": cust_id,
            "Last_Login_Date": last_login.strftime("%Y-%m-%d %H:%M:%S"),
            "Device_Type": device_type,
            "OS_Version": random.choice(os_versions[device_type]),
            "App_Version": random.choice(app_versions),
            "Failed_Login_Attempts": random.choices([0, 1, 2, 3], weights=[70, 20, 7, 3])[0],
            "Two_Factor_Enabled_Flag": random.choices(["Yes", "No"], weights=[75, 25])[0],
            "Session_Duration": random.randint(30, 1800)
        })
    
    return pd.DataFrame(digital_data)


def generate_compliance_audit_data(customer_df, account_df, transaction_df, employee_df, num_records=1500):
    """Generate Compliance & Audit Data"""
    print("Generating Compliance & Audit Data...")
    
    audit_data = []
    customer_ids = customer_df["Customer_ID"].tolist()
    account_numbers = account_df["Account_Number"].tolist()
    transaction_ids = transaction_df["Transaction_ID"].tolist()
    employee_ids = employee_df["Employee_ID"].tolist()
    today = datetime.now()
    
    entity_types = ["Customer", "Account", "Transaction"]
    actions = {
        "Customer": ["Profile Update", "KYC Update", "Risk Rating Change", "Contact Update", "Document Upload"],
        "Account": ["Status Change", "Limit Update", "Nominee Update", "Joint Holder Added", "Interest Rate Change"],
        "Transaction": ["Reversal", "Dispute Raised", "Fraud Flag", "Compliance Review", "Manual Approval"]
    }
    
    for i in range(1, num_records + 1):
        entity_type = random.choice(entity_types)
        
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
            "Old_Value": f"Previous {action.split()[0]}" if random.random() > 0.3 else "",
            "New_Value": f"Updated {action.split()[0]}",
            "Regulatory_Report_Flag": random.choices(["Yes", "No"], weights=[20, 80])[0],
            "Report_Date": action_time.strftime("%Y-%m-%d") if random.random() > 0.8 else ""
        })
    
    return pd.DataFrame(audit_data)


def generate_service_operations_data(customer_df, employee_df, num_tickets=1200):
    """Generate Service & Operations Data"""
    print("Generating Service & Operations Data...")
    
    tickets = []
    customer_ids = customer_df["Customer_ID"].tolist()
    employee_ids = employee_df["Employee_ID"].tolist()
    today = datetime.now()
    
    channels = ["Call", "Email", "Branch", "Chat", "Mobile App"]
    channel_weights = [35, 20, 15, 20, 10]
    
    priorities = ["Low", "Medium", "High", "Critical"]
    priority_weights = [30, 45, 20, 5]
    
    for i in range(1, num_tickets + 1):
        created_date = random_datetime(datetime(2024, 1, 1), today)
        priority = random.choices(priorities, weights=priority_weights)[0]
        
        # SLA based on priority
        if priority == "Critical":
            sla_hours = 4
        elif priority == "High":
            sla_hours = 24
        elif priority == "Medium":
            sla_hours = 48
        else:
            sla_hours = 72
        
        status = random.choices(["Open", "In Progress", "Resolved", "Closed"], weights=[15, 20, 25, 40])[0]
        
        if status in ["Resolved", "Closed"]:
            resolution_time = random.randint(1, sla_hours * 2)
            resolved_date = created_date + timedelta(hours=resolution_time)
            sla_breach = resolution_time > sla_hours
        else:
            resolved_date = None
            sla_breach = (today - created_date).total_seconds() / 3600 > sla_hours
        
        # Is this a complaint?
        is_complaint = random.choices(["Yes", "No"], weights=[35, 65])[0]
        complaint_categories = ["Service Delay", "Staff Behavior", "Charges Dispute", "Technical Issue", 
                                "Fraud/Unauthorized Transaction", "Product Issue", "Account Related"]
        complaint_category = random.choice(complaint_categories) if is_complaint == "Yes" else ""
        
        # Resolution satisfaction score (1-5) - only for resolved tickets
        if status in ["Resolved", "Closed"]:
            if sla_breach:
                resolution_satisfaction = random.choices([1, 2, 3, 4, 5], weights=[20, 30, 30, 15, 5])[0]
            else:
                resolution_satisfaction = random.choices([1, 2, 3, 4, 5], weights=[3, 7, 20, 40, 30])[0]
        else:
            resolution_satisfaction = ""
        
        tickets.append({
            "Ticket_ID": f"TKT{str(i).zfill(8)}",
            "Customer_ID": random.choice(customer_ids),
            "Issue_Type": random.choice(ISSUE_TYPES),
            "Channel": random.choices(channels, weights=channel_weights)[0],
            "Priority": priority,
            "Status": status,
            "Created_Date": created_date.strftime("%Y-%m-%d %H:%M:%S"),
            "Resolved_Date": resolved_date.strftime("%Y-%m-%d %H:%M:%S") if resolved_date else "",
            "Assigned_To": random.choice(employee_ids),
            "SLA_Breach_Flag": "Yes" if sla_breach else "No",
            "Is_Complaint": is_complaint,
            "Complaint_Category": complaint_category,
            "Resolution_Satisfaction_Score": resolution_satisfaction
        })
    
    return pd.DataFrame(tickets)


def generate_fd_data(customer_df, account_df, num_fds=1500):
    """Generate Fixed Deposit Data"""
    print("Generating Fixed Deposit Data...")
    
    fds = []
    customer_ids = customer_df["Customer_ID"].tolist()
    account_numbers = account_df["Account_Number"].tolist()
    today = datetime.now()
    
    fd_types = ["Regular FD", "Tax Saver FD", "Senior Citizen FD", "Flexi FD", "Recurring Deposit"]
    tenures = [30, 45, 60, 90, 120, 180, 270, 365, 545, 730, 1095, 1825]  # Days
    
    for i in range(1, num_fds + 1):
        cust_idx = random.randint(0, len(customer_ids) - 1)
        customer_id = customer_ids[cust_idx]
        
        # Get linked savings account
        linked_account = random.choice(account_numbers)
        
        fd_type = random.choices(fd_types, weights=[50, 15, 15, 10, 10])[0]
        tenure_days = random.choice(tenures)
        
        opening_date = random_date(datetime(2020, 1, 1), today - timedelta(days=30))
        maturity_date = opening_date + timedelta(days=tenure_days)
        
        principal = random.choice([25000, 50000, 100000, 200000, 500000, 1000000, 2500000, 5000000])
        
        # Interest rate based on tenure
        if tenure_days <= 90:
            interest_rate = round(random.uniform(3.5, 4.5), 2)
        elif tenure_days <= 365:
            interest_rate = round(random.uniform(5.0, 6.5), 2)
        else:
            interest_rate = round(random.uniform(6.5, 7.5), 2)
        
        # Senior citizen gets extra 0.5%
        if fd_type == "Senior Citizen FD":
            interest_rate += 0.5
        
        # Calculate maturity amount (simple interest for simplicity)
        interest_amount = round(principal * (interest_rate / 100) * (tenure_days / 365), 2)
        maturity_amount = principal + interest_amount
        
        # Status based on maturity date
        if maturity_date < today:
            status = random.choices(["Matured", "Renewed", "Closed"], weights=[40, 40, 20])[0]
        else:
            status = "Active"
        
        interest_payout = random.choice(["Monthly", "Quarterly", "At Maturity", "Reinvest"])
        
        fds.append({
            "FD_Number": f"FD{str(i).zfill(10)}",
            "Customer_ID": customer_id,
            "Linked_Account": linked_account,
            "FD_Type": fd_type,
            "Principal_Amount": principal,
            "Interest_Rate": interest_rate,
            "Tenure_Days": tenure_days,
            "Opening_Date": opening_date.strftime("%Y-%m-%d"),
            "Maturity_Date": maturity_date.strftime("%Y-%m-%d"),
            "Maturity_Amount": maturity_amount,
            "Interest_Payout_Frequency": interest_payout,
            "Auto_Renewal": random.choice(["Yes", "No"]),
            "Premature_Withdrawal": "No" if status == "Active" else random.choices(["Yes", "No"], weights=[20, 80])[0],
            "TDS_Applicable": "Yes" if interest_amount > 40000 else "No",
            "Nomination_Registered": random.choices(["Yes", "No"], weights=[75, 25])[0],
            "Status": status
        })
    
    return pd.DataFrame(fds)


def generate_debit_card_data(customer_df, account_df, num_cards=2800):
    """Generate Debit Card Data"""
    print("Generating Debit Card Data...")
    
    cards = []
    today = datetime.now()
    
    # Get savings and current accounts only
    account_data = account_df[account_df["Account_Type"].isin(["Savings", "Current"])]
    account_list = account_data.to_dict('records')
    
    card_types = ["Classic", "Gold", "Platinum", "Business", "Premium"]
    card_networks = ["Visa", "Mastercard", "RuPay"]
    
    for i in range(1, min(num_cards + 1, len(account_list) + 1)):
        account = account_list[i - 1]
        opening_date = datetime.strptime(account["Opening_Date"], "%Y-%m-%d")
        
        issue_date = opening_date + timedelta(days=random.randint(0, 7))
        expiry_date = issue_date + timedelta(days=random.randint(3*365, 5*365))
        
        card_type = random.choices(card_types, weights=[40, 30, 15, 10, 5])[0]
        
        # Daily limits based on card type
        if card_type == "Classic":
            atm_limit = random.choice([25000, 40000, 50000])
            pos_limit = random.choice([50000, 75000, 100000])
        elif card_type == "Gold":
            atm_limit = random.choice([50000, 75000, 100000])
            pos_limit = random.choice([100000, 150000, 200000])
        else:
            atm_limit = random.choice([100000, 150000, 200000])
            pos_limit = random.choice([200000, 300000, 500000])
        
        status = random.choices(["Active", "Blocked", "Expired", "Hot Listed"], weights=[85, 5, 7, 3])[0]
        
        cards.append({
            "Card_Number": generate_card_number(),
            "Account_Number": account["Account_Number"],
            "Customer_ID": account["Customer_ID"],
            "Card_Type": card_type,
            "Card_Network": random.choices(card_networks, weights=[35, 35, 30])[0],
            "Issue_Date": issue_date.strftime("%Y-%m-%d"),
            "Expiry_Date": expiry_date.strftime("%Y-%m-%d"),
            "CVV_Set": "Yes",
            "PIN_Set": random.choices(["Yes", "No"], weights=[95, 5])[0],
            "ATM_Limit_Daily": atm_limit,
            "POS_Limit_Daily": pos_limit,
            "International_Usage": random.choices(["Enabled", "Disabled"], weights=[40, 60])[0],
            "Contactless_Enabled": random.choices(["Yes", "No"], weights=[70, 30])[0],
            "Online_Transaction": random.choices(["Enabled", "Disabled"], weights=[80, 20])[0],
            "Last_Used_Date": random_date(issue_date, today).strftime("%Y-%m-%d") if status == "Active" else "",
            "Status": status,
            "Block_Reason": random.choice(["Lost", "Stolen", "Fraud Suspected", "Customer Request"]) if status in ["Blocked", "Hot Listed"] else ""
        })
    
    return pd.DataFrame(cards)


def generate_standing_instructions(customer_df, account_df, num_si=1800):
    """Generate Standing Instructions / Auto-Pay Data"""
    print("Generating Standing Instructions Data...")
    
    instructions = []
    today = datetime.now()
    
    account_data = account_df[account_df["Account_Type"].isin(["Savings", "Current"])]
    account_list = account_data.to_dict('records')
    
    si_types = ["Recurring Transfer", "Bill Payment", "EMI Deduction", "SIP Investment", "Insurance Premium", "Rent Payment", "Loan Auto-Debit", "Utility Payment"]
    frequencies = ["Daily", "Weekly", "Fortnightly", "Monthly", "Quarterly", "Half-Yearly", "Yearly"]
    
    billers = {
        "Bill Payment": ["MSEB Electricity", "Mahanagar Gas", "TATA Power", "Airtel Postpaid", "Jio Postpaid", "BSNL", "Mumbai Municipal Tax"],
        "Insurance Premium": ["LIC", "ICICI Prudential", "HDFC Life", "SBI Life", "Max Life", "Bajaj Allianz"],
        "SIP Investment": ["HDFC Mutual Fund", "SBI Mutual Fund", "ICICI Prudential MF", "Axis Mutual Fund", "Kotak MF"],
        "Utility Payment": ["BEST Bus Pass", "Metro Card Recharge", "DTH Recharge", "Broadband"]
    }
    
    for i in range(1, num_si + 1):
        account = random.choice(account_list)
        opening_date = datetime.strptime(account["Opening_Date"], "%Y-%m-%d")
        
        si_type = random.choice(si_types)
        frequency = random.choices(frequencies, weights=[1, 2, 2, 60, 15, 10, 10])[0]
        
        start_date = random_date(opening_date, today - timedelta(days=60))
        
        # End date based on type
        if si_type in ["EMI Deduction", "Loan Auto-Debit"]:
            end_date = start_date + timedelta(days=random.randint(365, 7*365))
        else:
            end_date = start_date + timedelta(days=random.randint(365, 3*365))
        
        # Amount based on type
        if si_type == "EMI Deduction":
            amount = random.choice([5000, 8000, 10000, 15000, 20000, 25000, 35000, 50000])
        elif si_type == "SIP Investment":
            amount = random.choice([500, 1000, 2000, 3000, 5000, 10000, 15000, 25000])
        elif si_type == "Insurance Premium":
            amount = random.choice([1000, 2000, 5000, 10000, 25000, 50000])
        else:
            amount = random.choice([500, 1000, 2000, 3500, 5000, 7500, 10000, 15000])
        
        status = random.choices(["Active", "Paused", "Completed", "Cancelled"], weights=[60, 10, 20, 10])[0]
        
        # Get beneficiary name
        if si_type in billers:
            beneficiary = random.choice(billers[si_type])
        else:
            beneficiary = f"{random.choice(INDIAN_FIRST_NAMES_MALE + INDIAN_FIRST_NAMES_FEMALE)} {random.choice(INDIAN_LAST_NAMES)}"
        
        # Calculate next execution date
        if status == "Active" and end_date > today:
            next_exec = random_date(today, today + timedelta(days=30))
        else:
            next_exec = None
        
        # Execution day
        if frequency == "Monthly":
            exec_day = random.choice([1, 5, 10, 15, 20, 25, 28])
        else:
            exec_day = ""
        
        instructions.append({
            "SI_ID": f"SI{str(i).zfill(10)}",
            "Account_Number": account["Account_Number"],
            "Customer_ID": account["Customer_ID"],
            "SI_Type": si_type,
            "Beneficiary_Name": beneficiary,
            "Beneficiary_Account": generate_account_number() if si_type == "Recurring Transfer" else "",
            "Amount": amount,
            "Frequency": frequency,
            "Execution_Day": exec_day,
            "Start_Date": start_date.strftime("%Y-%m-%d"),
            "End_Date": end_date.strftime("%Y-%m-%d"),
            "Next_Execution_Date": next_exec.strftime("%Y-%m-%d") if next_exec else "",
            "Last_Executed_Date": random_date(start_date, today).strftime("%Y-%m-%d") if status != "Active" or random.random() > 0.3 else "",
            "Last_Execution_Status": random.choices(["Success", "Failed", "Insufficient Funds"], weights=[85, 10, 5])[0],
            "Total_Executions": random.randint(1, 36) if status in ["Active", "Completed"] else 0,
            "Failed_Executions": random.randint(0, 3),
            "Status": status
        })
    
    return pd.DataFrame(instructions)


def generate_beneficiary_data(customer_df, num_beneficiaries=3500):
    """Generate Beneficiary Master Data"""
    print("Generating Beneficiary Master Data...")
    
    beneficiaries = []
    customer_ids = customer_df["Customer_ID"].tolist()
    today = datetime.now()
    
    transfer_types = ["NEFT", "RTGS", "IMPS", "UPI", "Within Bank"]
    
    for i in range(1, num_beneficiaries + 1):
        customer_id = random.choice(customer_ids)
        
        # Beneficiary details
        ben_first = random.choice(INDIAN_FIRST_NAMES_MALE + INDIAN_FIRST_NAMES_FEMALE)
        ben_last = random.choice(INDIAN_LAST_NAMES)
        
        transfer_type = random.choices(transfer_types, weights=[25, 10, 30, 25, 10])[0]
        
        # Get bank details
        if transfer_type == "Within Bank":
            bank = ("ABC Bank", "ABCB")
        else:
            bank = random.choice(INDIAN_BANKS)
        
        added_date = random_date(datetime(2020, 1, 1), today)
        
        # Limit based on type
        if transfer_type in ["NEFT", "IMPS"]:
            limit = random.choice([100000, 200000, 500000, 1000000, 2000000])
        elif transfer_type == "RTGS":
            limit = random.choice([200000, 500000, 1000000, 2500000, 5000000])
        else:
            limit = random.choice([50000, 100000, 200000])
        
        beneficiaries.append({
            "Beneficiary_ID": f"BEN{str(i).zfill(8)}",
            "Customer_ID": customer_id,
            "Beneficiary_Name": f"{ben_first} {ben_last}",
            "Beneficiary_Nickname": ben_first[:4].upper() + str(random.randint(1, 99)) if random.random() > 0.5 else "",
            "Bank_Name": bank[0],
            "Account_Number": generate_account_number(),
            "IFSC_Code": generate_ifsc(bank[1], random.randint(1, 500)),
            "Account_Type": random.choice(["Savings", "Current"]),
            "Transfer_Type": transfer_type,
            "UPI_ID": f"{ben_first.lower()}{random.randint(1, 999)}@{random.choice(['upi', 'paytm', 'gpay', 'phonepe'])}" if transfer_type == "UPI" else "",
            "Daily_Limit": limit,
            "Is_Verified": random.choices(["Yes", "No"], weights=[90, 10])[0],
            "Added_Date": added_date.strftime("%Y-%m-%d"),
            "Last_Transfer_Date": random_date(added_date, today).strftime("%Y-%m-%d") if random.random() > 0.2 else "",
            "Total_Transfers": random.randint(0, 50),
            "Status": random.choices(["Active", "Inactive", "Deleted"], weights=[80, 15, 5])[0]
        })
    
    return pd.DataFrame(beneficiaries)


def generate_nominee_data(customer_df, account_df, fd_df, loan_df, num_nominees=4000):
    """Generate Nominee Details Data"""
    print("Generating Nominee Details Data...")
    
    nominees = []
    today = datetime.now()
    
    relationships = ["Spouse", "Son", "Daughter", "Father", "Mother", "Brother", "Sister", "Other"]
    
    # Get all account/FD/loan numbers
    account_ids = [(row["Account_Number"], "Account", row["Customer_ID"]) for _, row in account_df.iterrows()]
    fd_ids = [(row["FD_Number"], "FD", row["Customer_ID"]) for _, row in fd_df.iterrows()]
    loan_ids = [(row["Loan_ID"], "Loan", row["Customer_ID"]) for _, row in loan_df.iterrows()]
    
    all_assets = account_ids + fd_ids + loan_ids
    
    for i in range(1, min(num_nominees + 1, len(all_assets) + 1)):
        asset = all_assets[i - 1]
        
        gender = random.choice(["Male", "Female"])
        if gender == "Male":
            nominee_name = f"{random.choice(INDIAN_FIRST_NAMES_MALE)} {random.choice(INDIAN_LAST_NAMES)}"
        else:
            nominee_name = f"{random.choice(INDIAN_FIRST_NAMES_FEMALE)} {random.choice(INDIAN_LAST_NAMES)}"
        
        dob = random_date(datetime(1960, 1, 1), datetime(2010, 12, 31))
        age = (today - dob).days // 365
        
        # If minor, add guardian
        is_minor = age < 18
        
        nominees.append({
            "Nominee_ID": f"NOM{str(i).zfill(8)}",
            "Customer_ID": asset[2],
            "Asset_Type": asset[1],
            "Asset_ID": asset[0],
            "Nominee_Name": nominee_name,
            "Relationship": random.choice(relationships),
            "Date_of_Birth": dob.strftime("%Y-%m-%d"),
            "Percentage_Share": 100 if i == 1 else random.choice([50, 33, 25, 100]),
            "Nominee_Address": generate_address(),
            "Nominee_City": random.choice(["Mumbai", "Thane", "Navi Mumbai", "Pune"]),
            "Nominee_Phone": generate_mobile(),
            "Is_Minor": "Yes" if is_minor else "No",
            "Guardian_Name": f"{random.choice(INDIAN_FIRST_NAMES_MALE)} {random.choice(INDIAN_LAST_NAMES)}" if is_minor else "",
            "Guardian_Relationship": random.choice(["Father", "Mother", "Legal Guardian"]) if is_minor else "",
            "Registration_Date": random_date(datetime(2018, 1, 1), today).strftime("%Y-%m-%d"),
            "Last_Updated": random_date(datetime(2022, 1, 1), today).strftime("%Y-%m-%d"),
            "Status": random.choices(["Active", "Superseded", "Removed"], weights=[85, 10, 5])[0]
        })
    
    return pd.DataFrame(nominees)


def generate_guarantor_data(loan_df, customer_df, num_guarantors=800):
    """Generate Guarantor Data for Loans"""
    print("Generating Guarantor Data...")
    
    guarantors = []
    today = datetime.now()
    
    # Get loans that typically need guarantors (Personal, Education, Business)
    guarantee_loans = loan_df[loan_df["Loan_Type"].isin(["Personal Loan", "Education Loan", "Business Loan"])]["Loan_ID"].tolist()
    
    for i in range(1, min(num_guarantors + 1, len(guarantee_loans) + 1)):
        loan_id = guarantee_loans[i - 1]
        
        gender = random.choice(["Male", "Female"])
        if gender == "Male":
            guarantor_name = f"{random.choice(INDIAN_FIRST_NAMES_MALE)} {random.choice(INDIAN_LAST_NAMES)}"
        else:
            guarantor_name = f"{random.choice(INDIAN_FIRST_NAMES_FEMALE)} {random.choice(INDIAN_LAST_NAMES)}"
        
        relationship = random.choice(["Spouse", "Parent", "Sibling", "Friend", "Colleague", "Business Partner"])
        
        annual_income = random.randint(400000, 3000000)
        
        guarantors.append({
            "Guarantor_ID": f"GUAR{str(i).zfill(6)}",
            "Loan_ID": loan_id,
            "Guarantor_Name": guarantor_name,
            "Relationship_With_Borrower": relationship,
            "Date_of_Birth": random_date(datetime(1965, 1, 1), datetime(1995, 12, 31)).strftime("%Y-%m-%d"),
            "PAN_Number": generate_pan(),
            "Aadhaar_Number": generate_aadhaar(),
            "Mobile_Number": generate_mobile(),
            "Email": generate_email(guarantor_name.split()[0], guarantor_name.split()[-1]),
            "Address": generate_address(),
            "City": random.choice(["Mumbai", "Thane", "Navi Mumbai", "Pune"]),
            "Occupation": random.choice(OCCUPATIONS),
            "Employer_Name": random.choice(["Tata Consultancy Services", "Infosys", "Wipro", "Reliance Industries", "HDFC Bank", "Self Employed", "Government of India"]),
            "Annual_Income": annual_income,
            "Net_Worth": random.randint(annual_income * 2, annual_income * 10),
            "Own_Property": random.choices(["Yes", "No"], weights=[60, 40])[0],
            "Guarantee_Amount": random.randint(100000, 5000000),
            "Verification_Status": random.choices(["Verified", "Pending", "Rejected"], weights=[80, 15, 5])[0],
            "Added_Date": random_date(datetime(2020, 1, 1), today).strftime("%Y-%m-%d"),
            "Status": random.choices(["Active", "Released", "Invoked"], weights=[75, 20, 5])[0]
        })
    
    return pd.DataFrame(guarantors)


def generate_interest_charges_ledger(account_df, loan_df, num_entries=5000):
    """Generate Interest & Charges Ledger"""
    print("Generating Interest & Charges Ledger...")
    
    ledger = []
    today = datetime.now()
    
    account_list = account_df.to_dict('records')
    loan_list = loan_df.to_dict('records')
    
    entry_types = {
        "Interest Credit": ["Savings Interest", "FD Interest", "RD Interest"],
        "Interest Debit": ["Loan Interest", "OD Interest", "CC Interest"],
        "Fee": ["Account Maintenance Fee", "ATM Fee", "Card Annual Fee", "Cheque Book Charges", "Statement Charges", "SMS Charges"],
        "Penalty": ["Minimum Balance Penalty", "EMI Bounce Charges", "Cheque Return Charges", "Late Payment Fee", "Prepayment Penalty"],
        "Waiver": ["Fee Waiver", "Penalty Waiver", "Interest Waiver"],
        "Tax": ["TDS on Interest", "GST on Charges"]
    }
    
    for i in range(1, num_entries + 1):
        entry_category = random.choices(list(entry_types.keys()), weights=[30, 15, 25, 15, 5, 10])[0]
        entry_type = random.choice(entry_types[entry_category])
        
        # Link to account or loan
        if entry_category in ["Interest Credit", "Fee", "Tax"] or entry_type in ["Minimum Balance Penalty", "Cheque Return Charges"]:
            account = random.choice(account_list)
            reference_type = "Account"
            reference_id = account["Account_Number"]
            customer_id = account["Customer_ID"]
        else:
            if loan_list and random.random() > 0.3:
                loan = random.choice(loan_list)
                reference_type = "Loan"
                reference_id = loan["Loan_ID"]
                customer_id = loan["Customer_ID"]
            else:
                account = random.choice(account_list)
                reference_type = "Account"
                reference_id = account["Account_Number"]
                customer_id = account["Customer_ID"]
        
        transaction_date = random_date(datetime(2023, 1, 1), today)
        
        # Amount based on type
        if entry_type == "Savings Interest":
            amount = round(random.uniform(50, 5000), 2)
        elif entry_type == "FD Interest":
            amount = round(random.uniform(500, 50000), 2)
        elif entry_type in ["Loan Interest", "OD Interest"]:
            amount = round(random.uniform(1000, 25000), 2)
        elif entry_type in ["Account Maintenance Fee", "Card Annual Fee"]:
            amount = random.choice([150, 250, 500, 750, 1000])
        elif entry_type == "SMS Charges":
            amount = random.choice([15, 20, 25])
        elif entry_type in ["Minimum Balance Penalty"]:
            amount = random.choice([150, 300, 500, 750])
        elif entry_type in ["EMI Bounce Charges", "Cheque Return Charges"]:
            amount = random.choice([350, 500, 750])
        elif entry_type == "TDS on Interest":
            amount = round(random.uniform(100, 5000), 2)
        else:
            amount = round(random.uniform(50, 2000), 2)
        
        credit_debit = "Credit" if entry_category in ["Interest Credit", "Waiver"] else "Debit"
        
        ledger.append({
            "Ledger_Entry_ID": f"LED{str(i).zfill(10)}",
            "Customer_ID": customer_id,
            "Reference_Type": reference_type,
            "Reference_ID": reference_id,
            "Entry_Category": entry_category,
            "Entry_Type": entry_type,
            "Amount": amount,
            "Credit_Debit": credit_debit,
            "Transaction_Date": transaction_date.strftime("%Y-%m-%d"),
            "Value_Date": (transaction_date + timedelta(days=random.randint(0, 2))).strftime("%Y-%m-%d"),
            "Financial_Year": f"FY{transaction_date.year}-{str(transaction_date.year + 1)[-2:]}",
            "Quarter": f"Q{(transaction_date.month - 1) // 3 + 1}",
            "Narration": f"{entry_type} for {reference_type} {reference_id}",
            "GST_Amount": round(amount * 0.18, 2) if entry_category == "Fee" else 0,
            "Net_Amount": round(amount * 1.18, 2) if entry_category == "Fee" else amount,
            "Reversed": random.choices(["No", "Yes"], weights=[95, 5])[0],
            "Reversal_Reason": "" if random.random() > 0.05 else random.choice(["Customer Request", "Bank Error", "Regulatory"])
        })
    
    return pd.DataFrame(ledger)


def generate_document_data(customer_df, loan_df, num_docs=4000):
    """Generate Document Master Data (KYC Documents)"""
    print("Generating Document Master Data...")
    
    documents = []
    today = datetime.now()
    
    customer_ids = customer_df["Customer_ID"].tolist()
    loan_ids = loan_df["Loan_ID"].tolist()
    
    doc_types = {
        "Identity Proof": ["PAN Card", "Aadhaar Card", "Passport", "Voter ID", "Driving License"],
        "Address Proof": ["Aadhaar Card", "Passport", "Utility Bill", "Rent Agreement", "Bank Statement"],
        "Income Proof": ["Salary Slip", "Form 16", "ITR", "Bank Statement", "CA Certificate"],
        "Property Documents": ["Sale Deed", "Property Tax Receipt", "NOC", "Encumbrance Certificate"],
        "Business Documents": ["GST Registration", "Business PAN", "Shop Act License", "Partnership Deed"],
        "Photographs": ["Passport Photo", "Signature Scan"]
    }
    
    for i in range(1, num_docs + 1):
        doc_category = random.choices(list(doc_types.keys()), weights=[25, 20, 20, 15, 10, 10])[0]
        doc_type = random.choice(doc_types[doc_category])
        
        # Link to customer or loan
        if doc_category in ["Property Documents", "Income Proof", "Business Documents"]:
            if loan_ids and random.random() > 0.4:
                reference_type = "Loan"
                reference_id = random.choice(loan_ids)
            else:
                reference_type = "Customer"
                reference_id = random.choice(customer_ids)
        else:
            reference_type = "Customer"
            reference_id = random.choice(customer_ids)
        
        upload_date = random_date(datetime(2020, 1, 1), today)
        
        # Expiry date for certain documents
        if doc_type in ["Passport", "Driving License"]:
            expiry_date = upload_date + timedelta(days=random.randint(365, 3650))
        elif doc_type in ["Utility Bill", "Bank Statement", "Salary Slip"]:
            expiry_date = upload_date + timedelta(days=90)
        else:
            expiry_date = None
        
        documents.append({
            "Document_ID": f"DOC{str(i).zfill(10)}",
            "Reference_Type": reference_type,
            "Reference_ID": reference_id,
            "Document_Category": doc_category,
            "Document_Type": doc_type,
            "Document_Number": f"{doc_type[:3].upper()}{random.randint(100000, 999999)}",
            "Issue_Date": random_date(datetime(2015, 1, 1), upload_date).strftime("%Y-%m-%d"),
            "Expiry_Date": expiry_date.strftime("%Y-%m-%d") if expiry_date else "",
            "Issuing_Authority": random.choice(["Government of India", "State Government", "UIDAI", "Income Tax Dept", "RTO", "Municipal Corp"]),
            "Upload_Date": upload_date.strftime("%Y-%m-%d"),
            "File_Name": f"{doc_type.replace(' ', '_')}_{reference_id}.pdf",
            "File_Size_KB": random.randint(50, 2000),
            "Verified_By": f"EMP{str(random.randint(1, 50)).zfill(5)}",
            "Verification_Date": (upload_date + timedelta(days=random.randint(1, 7))).strftime("%Y-%m-%d"),
            "Verification_Status": random.choices(["Verified", "Pending", "Rejected", "Expired"], weights=[75, 10, 5, 10])[0],
            "Rejection_Reason": "" if random.random() > 0.05 else random.choice(["Blurry Image", "Expired Document", "Mismatch", "Incomplete"]),
            "Is_Original_Collected": random.choices(["Yes", "No"], weights=[30, 70])[0],
            "Status": random.choices(["Active", "Superseded", "Archived"], weights=[80, 15, 5])[0]
        })
    
    return pd.DataFrame(documents)


def generate_locker_data(customer_df, num_lockers=300):
    """Generate Locker/Safe Deposit Box Data"""
    print("Generating Locker Data...")
    
    lockers = []
    today = datetime.now()
    
    customer_ids = customer_df["Customer_ID"].tolist()
    
    locker_sizes = ["Small", "Medium", "Large", "Extra Large"]
    size_rents = {"Small": 2000, "Medium": 4000, "Large": 7000, "Extra Large": 12000}
    
    for i in range(1, num_lockers + 1):
        size = random.choices(locker_sizes, weights=[30, 40, 20, 10])[0]
        
        allotment_date = random_date(datetime(2015, 1, 1), today - timedelta(days=365))
        
        # Use day 1-28 to avoid month boundary issues
        rent_day = min(allotment_date.day, 28)
        try:
            rent_due_date = datetime(today.year, allotment_date.month, rent_day)
            if rent_due_date < today:
                rent_due_date = datetime(today.year + 1, allotment_date.month, rent_day)
        except ValueError:
            rent_due_date = datetime(today.year + 1, allotment_date.month, 28)
        
        last_access = random_date(allotment_date, today)
        
        lockers.append({
            "Locker_Number": f"LKR-{chr(65 + (i // 100))}{str(i % 100).zfill(3)}",
            "Customer_ID": random.choice(customer_ids),
            "Locker_Size": size,
            "Annual_Rent": size_rents[size],
            "Security_Deposit": size_rents[size] * 3,
            "Allotment_Date": allotment_date.strftime("%Y-%m-%d"),
            "Rent_Due_Date": rent_due_date.strftime("%Y-%m-%d"),
            "Last_Rent_Paid_Date": random_date(allotment_date, today).strftime("%Y-%m-%d"),
            "Rent_Status": random.choices(["Paid", "Due", "Overdue"], weights=[75, 15, 10])[0],
            "Linked_Account": generate_account_number(),
            "Nomination_Registered": random.choices(["Yes", "No"], weights=[80, 20])[0],
            "Key_Holder_1": f"{random.choice(INDIAN_FIRST_NAMES_MALE + INDIAN_FIRST_NAMES_FEMALE)} {random.choice(INDIAN_LAST_NAMES)}",
            "Key_Holder_2": f"{random.choice(INDIAN_FIRST_NAMES_MALE + INDIAN_FIRST_NAMES_FEMALE)} {random.choice(INDIAN_LAST_NAMES)}" if random.random() > 0.6 else "",
            "Last_Access_Date": last_access.strftime("%Y-%m-%d"),
            "Total_Accesses": random.randint(1, 50),
            "Access_Mode": random.choice(["Dual Key", "Single Key"]),
            "Break_Open_Flag": random.choices(["No", "Yes"], weights=[98, 2])[0],
            "Status": random.choices(["Active", "Surrendered", "Broken Open"], weights=[85, 13, 2])[0]
        })
    
    return pd.DataFrame(lockers)


def generate_account_closure_data(account_df, num_closures=400):
    """Generate Account Closure Requests Data"""
    print("Generating Account Closure Requests...")
    
    closures = []
    today = datetime.now()
    
    # Get dormant or older accounts for closure
    account_list = account_df.to_dict('records')
    
    closure_reasons = ["Customer Request", "No Activity", "Duplicate Account", "Fraud", "Deceased Account Holder", 
                       "NRI Conversion", "Account Upgrade", "Bank Merger", "Court Order"]
    
    for i in range(1, min(num_closures + 1, len(account_list))):
        account = account_list[i - 1]
        opening_date = datetime.strptime(account["Opening_Date"], "%Y-%m-%d")
        
        request_date = random_date(opening_date + timedelta(days=365), today)
        
        status = random.choices(["Pending", "Approved", "Rejected", "Completed"], weights=[15, 20, 10, 55])[0]
        
        if status in ["Approved", "Completed"]:
            approval_date = request_date + timedelta(days=random.randint(1, 14))
            closure_date = approval_date + timedelta(days=random.randint(1, 7)) if status == "Completed" else None
        else:
            approval_date = None
            closure_date = None
        
        final_balance = random.randint(0, 50000)
        
        closures.append({
            "Closure_Request_ID": f"CLR{str(i).zfill(8)}",
            "Account_Number": account["Account_Number"],
            "Customer_ID": account["Customer_ID"],
            "Account_Type": account["Account_Type"],
            "Request_Date": request_date.strftime("%Y-%m-%d"),
            "Closure_Reason": random.choice(closure_reasons),
            "Final_Balance": final_balance,
            "Interest_Payable": round(final_balance * 0.03, 2),
            "Charges_Applicable": random.choice([0, 500, 1000]) if (today - opening_date).days < 365 else 0,
            "Net_Payable": final_balance + round(final_balance * 0.03, 2) - (0 if (today - opening_date).days >= 365 else random.choice([0, 500, 1000])),
            "Payment_Mode": random.choice(["Transfer to Other Account", "Demand Draft", "Cash"]),
            "Transfer_Account": generate_account_number() if random.random() > 0.3 else "",
            "Approved_By": f"EMP{str(random.randint(1, 10)).zfill(5)}" if status in ["Approved", "Completed"] else "",
            "Approval_Date": approval_date.strftime("%Y-%m-%d") if approval_date else "",
            "Closure_Date": closure_date.strftime("%Y-%m-%d") if closure_date else "",
            "Rejection_Reason": random.choice(["Outstanding Loan", "Lien Marked", "Pending Transactions", "Incomplete Documentation"]) if status == "Rejected" else "",
            "Status": status
        })
    
    return pd.DataFrame(closures)


def style_excel_sheet(ws, header_fill, border):
    """Apply styling to Excel sheet"""
    # Style header row
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF", size=11)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    
    # Auto-adjust column widths and style data cells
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
        
        adjusted_width = min(max_length + 2, 50)
        ws.column_dimensions[column_letter].width = adjusted_width
    
    # Freeze top row
    ws.freeze_panes = 'A2'


def create_excel_file(dataframes, output_path):
    """Create formatted Excel file with all data"""
    print("\nCreating Excel file...")
    
    wb = Workbook()
    
    # Define styles
    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    sheet_names = [
        ("Customer_Master", dataframes["customers"]),
        ("Account_Data", dataframes["accounts"]),
        ("Transaction_Data", dataframes["transactions"]),
        ("Loan_Data", dataframes["loans"]),
        ("Loan_Transactions", dataframes["loan_transactions"]),
        ("Fixed_Deposits", dataframes["fixed_deposits"]),
        ("Credit_Card_Data", dataframes["credit_cards"]),
        ("Debit_Card_Data", dataframes["debit_cards"]),
        ("Cheque_Data", dataframes["cheques"]),
        ("Remittance_Data", dataframes["remittances"]),
        ("Standing_Instrctns", dataframes["standing_instructions"]),
        ("Beneficiary_Master", dataframes["beneficiaries"]),
        ("Nominee_Data", dataframes["nominees"]),
        ("Guarantor_Data", dataframes["guarantors"]),
        ("Interest_Charges", dataframes["interest_charges"]),
        ("Document_Master", dataframes["documents"]),
        ("Locker_Data", dataframes["lockers"]),
        ("Account_Closures", dataframes["account_closures"]),
        ("Risk_Fraud_Data", dataframes["risk_fraud"]),
        ("Branch_Data", dataframes["branches"]),
        ("Employee_Data", dataframes["employees"]),
        ("Digital_Banking", dataframes["digital"]),
        ("Compliance_Audit", dataframes["audit"]),
        ("Service_Operations", dataframes["service"])
    ]
    
    # Remove default sheet
    if 'Sheet' in wb.sheetnames:
        del wb['Sheet']
    
    for sheet_name, df in sheet_names:
        ws = wb.create_sheet(title=sheet_name)
        
        # Write data
        for r_idx, row in enumerate(dataframe_to_rows(df, index=False, header=True), 1):
            for c_idx, value in enumerate(row, 1):
                ws.cell(row=r_idx, column=c_idx, value=value)
        
        # Apply styling
        style_excel_sheet(ws, header_fill, thin_border)
        
        print(f"  - {sheet_name}: {len(df):,} records")
    
    # Save file
    wb.save(output_path)
    print(f"\n✅ Excel file saved successfully: {output_path}")


def main():
    """Main function to generate all data"""
    print("=" * 60)
    print("   INDIAN BANKING DEMO DATA GENERATOR")
    print("   Single Branch Office - Mumbai Main Branch")
    print("   ABC Bank - IFSC: ABCB0000001")
    print("=" * 60)
    print()
    
    # Configuration for single branch
    NUM_EMPLOYEES = 50
    NUM_CUSTOMERS = 3000
    
    # Generate all datasets - Order matters for dependencies!
    # 1. First generate branch and employees
    branch_df, employee_df, branch_codes = generate_branch_employee_data(num_employees=NUM_EMPLOYEES)
    
    # 2. Generate customers (needs employee count for RM assignment)
    customer_df = generate_customer_master_data(num_customers=NUM_CUSTOMERS, num_employees=NUM_EMPLOYEES)
    
    # 3. Generate accounts (needs customers and branch)
    account_df = generate_account_data(customer_df, branch_codes, num_accounts=5000)
    
    # 4. Generate transactions (needs accounts and customers)
    transaction_df = generate_transaction_data(account_df, customer_df, num_transactions=15000)
    
    # 5. Generate loans and loan-related data
    loan_df = generate_loan_data(customer_df, num_loans=2000)
    loan_transactions_df = generate_loan_transactions(loan_df, account_df)
    
    # 6. Generate fixed deposits
    fd_df = generate_fd_data(customer_df, account_df, num_fds=1500)
    
    # 7. Generate card data
    credit_card_df = generate_credit_card_data(customer_df, num_cards=2500)
    debit_card_df = generate_debit_card_data(customer_df, account_df, num_cards=2800)
    
    # 8. Generate cheques and remittances
    cheque_df = generate_cheque_data(customer_df, account_df, transaction_df, num_cheques=2000)
    remittance_df = generate_remittance_data(customer_df, account_df, num_remittances=1500)
    
    # 9. Generate standing instructions and beneficiaries
    standing_instructions_df = generate_standing_instructions(customer_df, account_df, num_si=1800)
    beneficiary_df = generate_beneficiary_data(customer_df, num_beneficiaries=3500)
    
    # 10. Generate nominee and guarantor data
    nominee_df = generate_nominee_data(customer_df, account_df, fd_df, loan_df, num_nominees=4000)
    guarantor_df = generate_guarantor_data(loan_df, customer_df, num_guarantors=800)
    
    # 11. Generate interest/charges ledger
    interest_charges_df = generate_interest_charges_ledger(account_df, loan_df, num_entries=5000)
    
    # 12. Generate document management data
    document_df = generate_document_data(customer_df, loan_df, num_docs=4000)
    
    # 13. Generate locker data
    locker_df = generate_locker_data(customer_df, num_lockers=300)
    
    # 14. Generate account closure requests
    account_closure_df = generate_account_closure_data(account_df, num_closures=400)
    
    # 15. Generate risk, digital, audit and service data
    risk_fraud_df = generate_risk_fraud_data(customer_df, account_df, transaction_df, num_alerts=800)
    digital_df = generate_digital_banking_data(customer_df, num_records=3500)
    audit_df = generate_compliance_audit_data(customer_df, account_df, transaction_df, employee_df, num_records=1500)
    service_df = generate_service_operations_data(customer_df, employee_df, num_tickets=1200)
    
    # Compile all dataframes (24 tables)
    dataframes = {
        "customers": customer_df,
        "accounts": account_df,
        "transactions": transaction_df,
        "loans": loan_df,
        "loan_transactions": loan_transactions_df,
        "fixed_deposits": fd_df,
        "credit_cards": credit_card_df,
        "debit_cards": debit_card_df,
        "cheques": cheque_df,
        "remittances": remittance_df,
        "standing_instructions": standing_instructions_df,
        "beneficiaries": beneficiary_df,
        "nominees": nominee_df,
        "guarantors": guarantor_df,
        "interest_charges": interest_charges_df,
        "documents": document_df,
        "lockers": locker_df,
        "account_closures": account_closure_df,
        "risk_fraud": risk_fraud_df,
        "branches": branch_df,
        "employees": employee_df,
        "digital": digital_df,
        "audit": audit_df,
        "service": service_df
    }
    
    # Calculate total records
    total_records = sum(len(df) for df in dataframes.values())
    print(f"\n📊 Total records generated: {total_records:,}")
    
    # Create Excel file
    output_path = r"c:\Users\t-ronak\OneDrive - Microsoft\Desktop\fabric\Indian_Banking_Demo_Data.xlsx"
    create_excel_file(dataframes, output_path)
    
    # Create CSV files
    csv_folder = r"c:\Users\t-ronak\OneDrive - Microsoft\Desktop\fabric\csv_data"
    os.makedirs(csv_folder, exist_ok=True)
    
    csv_names = {
        "customers": "Customer_Master",
        "accounts": "Account_Data",
        "transactions": "Transaction_Data",
        "loans": "Loan_Data",
        "loan_transactions": "Loan_Transactions",
        "fixed_deposits": "Fixed_Deposits",
        "credit_cards": "Credit_Card_Data",
        "debit_cards": "Debit_Card_Data",
        "cheques": "Cheque_Data",
        "remittances": "Remittance_Data",
        "standing_instructions": "Standing_Instructions",
        "beneficiaries": "Beneficiary_Master",
        "nominees": "Nominee_Data",
        "guarantors": "Guarantor_Data",
        "interest_charges": "Interest_Charges",
        "documents": "Document_Master",
        "lockers": "Locker_Data",
        "account_closures": "Account_Closures",
        "risk_fraud": "Risk_Fraud_Data",
        "branches": "Branch_Data",
        "employees": "Employee_Data",
        "digital": "Digital_Banking",
        "audit": "Compliance_Audit",
        "service": "Service_Operations"
    }
    
    print(f"\nCreating CSV files in: {csv_folder}")
    for key, df in dataframes.items():
        csv_path = os.path.join(csv_folder, f"{csv_names[key]}.csv")
        df.to_csv(csv_path, index=False, encoding="utf-8-sig")
        print(f"  - {csv_names[key]}.csv: {len(df):,} records")
    print(f"\n✅ {len(dataframes)} CSV files saved successfully!")
    
    print("\n" + "=" * 60)
    print("   DATA GENERATION COMPLETE!")
    print("=" * 60)
    
    # Print summary
    print("\n📋 SUMMARY:")
    print("-" * 50)
    for name, df in dataframes.items():
        print(f"   {name.replace('_', ' ').title():.<35} {len(df):>6,} rows")
    print("-" * 50)
    print(f"   {'TOTAL':.<35} {total_records:>6,} rows")
    print()


if __name__ == "__main__":
    main()
