# 🏦 Indian Banking Demo Data - Single Branch

## Overview
This repository generates **realistic Indian banking demo data** for a **single branch office** with 48,000+ interconnected records across 14 data tables. All data is internally consistent and linked via foreign keys.

**Bank:** ABC Bank (IFSC: ABCB0000001)

---

## 📊 Data Schema & Relationships

### Entity Relationship Diagram

```
┌─────────────────────────────────────────────────────────────────────────────────────┐
│                              BRANCH & EMPLOYEE DATA                                  │
│  ┌─────────────────┐         ┌─────────────────┐                                    │
│  │   Branch_Data   │◄────────│  Employee_Data  │                                    │
│  │                 │         │                 │                                    │
│  │ • Branch_Code   │─────────│ • Branch_Code   │                                    │
│  │ • Branch_Name   │   (FK)  │ • Employee_ID   │                                    │
│  │ • City          │         │ • Employee_Name │                                    │
│  │ • Region        │         │ • Role          │                                    │
│  │ • Branch_Manager│─────────│ • Department    │                                    │
│  └────────┬────────┘         └────────┬────────┘                                    │
│           │                           │                                              │
│           │ (All accounts             │ (Assigned to tickets,                       │
│           │  belong to this           │  audit actions)                             │
│           │  single branch)           │                                              │
└───────────┼───────────────────────────┼──────────────────────────────────────────────┘
            │                           │
            ▼                           ▼
┌───────────────────────────────────────────────────────────────────────────────────────┐
│                              CUSTOMER MASTER DATA                                      │
│                                                                                        │
│  ┌───────────────────────────────────────────────────────────────┐                    │
│  │                      Customer_Master                          │                    │
│  │                                                               │                    │
│  │  • Customer_ID (PK) ◄─────────────────────────────────────────┼────────────────┐  │
│  │  • Full_Name, DOB, Gender, Mobile, Email                     │                │  │
│  │  • Address, City, State, Country, Postal_Code                │                │  │
│  │  • KYC_Status, KYC_Verified_Date                             │                │  │
│  │  • Customer_Type (Individual/Business)                       │                │  │
│  │  • PAN_or_Tax_ID, Occupation, Annual_Income                  │                │  │
│  │  • Risk_Profile (Low/Medium/High)                            │                │  │
│  │  • Customer_Onboarding_Date                                  │                │  │
│  │  • Relationship_Manager_ID ─────────────────────────────────►│ Employee_ID   │  │
│  └───────────────────────────────────────────────────────────────┘                │  │
│                          │                                                         │  │
└──────────────────────────┼─────────────────────────────────────────────────────────┼──┘
                           │                                                         │
       ┌───────────────────┼──────────────────────────┬──────────────────────────────┘
       │                   │                          │
       ▼                   ▼                          ▼
┌──────────────┐   ┌──────────────────┐       ┌──────────────────┐
│ Account_Data │   │   Loan_Data      │       │ Credit_Card_Data │
│              │   │                  │       │                  │
│ • Account_No │   │ • Loan_ID (PK)   │       │ • Card_Number    │
│ • Customer_ID│◄──│ • Customer_ID    │──────►│ • Customer_ID    │
│ • Branch_Code│   │ • Loan_Type      │       │ • Card_Type      │
│ • Account_   │   │ • Loan_Amount    │       │ • Credit_Limit   │
│   Type       │   │ • Interest_Rate  │       │ • Outstanding    │
│ • Balance    │   │ • EMI_Amount     │       │ • Reward_Points  │
│ • Status     │   │ • Loan_Status    │       │ • Status         │
└──────┬───────┘   └────────┬─────────┘       └──────────────────┘
       │                    │
       │                    ▼
       │           ┌──────────────────┐
       │           │Loan_Transactions │
       │           │                  │
       │           │ • Loan_Trans_ID  │
       │           │ • Loan_ID (FK)   │
       │           │ • Customer_ID    │
       │           │ • Trans_Type     │
       │           │   (EMI/Prepay)   │
       │           │ • Amount         │
       │           └──────────────────┘
       │
       │ Account_Number
       ▼
┌────────────────────────────────────────────────────────────────────────────────────────┐
│                              TRANSACTION DATA                                           │
│                                                                                         │
│  ┌─────────────────────────────────────────────────────────────┐                       │
│  │                    Transaction_Data                          │                       │
│  │                                                              │                       │
│  │  • Transaction_ID (PK)                                       │                       │
│  │  • Account_Number (FK) ───────────────────────────────────► Account_Data            │
│  │  • Customer_ID (FK) ──────────────────────────────────────► Customer_Master         │
│  │  • Transaction_Date, Transaction_Time                        │                       │
│  │  • Transaction_Type (Debit/Credit)                          │                       │
│  │  • Channel (UPI/NEFT/RTGS/ATM/Branch/Cheque/IMPS)          │                       │
│  │  • Amount, Currency (INR)                                   │                       │
│  │  • Transaction_Status (Success/Failed/Reversed)             │                       │
│  │  • Merchant_Name, Merchant_Category                         │                       │
│  │  • Location, Device_ID, IP_Address                          │                       │
│  └─────────────────────────────────────────────────────────────┘                       │
│                          │                                                              │
└──────────────────────────┬──────────────────────────────────────────────────────────────┘
                           │
       ┌───────────────────┼───────────────────┬───────────────────┐
       │                   │                   │                   │
       ▼                   ▼                   ▼                   ▼
┌──────────────────┐ ┌──────────────────┐ ┌──────────────────┐ ┌────────────────────┐
│  Cheque_Data     │ │ Remittance_Data  │ │ Risk_Fraud_Data  │ │ Compliance_Audit   │
│                  │ │                  │ │                  │ │                    │
│ • Cheque_ID      │ │ • Remittance_ID  │ │ • Alert_ID       │ │ • Audit_ID         │
│ • Account_Number │ │ • Customer_ID    │ │ • Customer_ID    │ │ • Entity_Type      │
│ • Customer_ID    │ │ • Sender_Account │ │ • Account_Number │ │ • Entity_ID        │
│ • Cheque_Number  │ │ • Amount_INR     │ │ • Risk_Score     │ │   (Customer_ID /   │
│ • Payee_Name     │ │ • Currency       │ │ • Alert_Type     │ │    Account_No /    │
│ • Amount         │ │ • Beneficiary    │ │ • Suspicious_    │ │    Transaction_ID) │
│ • Status         │ │ • Type (Dom/Int) │ │   Transaction_ID │ │ • Action_By        │──► Employee_ID
│ • Linked_Trans_ID│ │                  │ │                  │ │                    │
└──────────────────┘ └──────────────────┘ └──────────────────┘ └────────────────────┘

┌──────────────────┐               ┌────────────────────┐
│ Digital_Banking  │               │ Service_Operations │
│                  │               │                    │
│ • Login_ID       │               │ • Ticket_ID        │
│ • Customer_ID    │◄──────────────│ • Customer_ID      │
│ • Device_Type    │               │ • Issue_Type       │
│ • Last_Login     │               │ • Priority         │
│ • 2FA_Enabled    │               │ • Assigned_To ─────┼──► Employee_ID
└──────────────────┘               └────────────────────┘
```

---

## 🔗 Key Relationships (Foreign Keys)

| Table | Field | Links To | Description |
|-------|-------|----------|-------------|
| **Account_Data** | Customer_ID | Customer_Master.Customer_ID | Every account belongs to a customer |
| **Account_Data** | Branch_Code | Branch_Data.Branch_Code | All accounts in single branch |
| **Transaction_Data** | Account_Number | Account_Data.Account_Number | Transactions on specific accounts |
| **Transaction_Data** | Customer_ID | Customer_Master.Customer_ID | Who initiated the transaction |
| **Loan_Data** | Customer_ID | Customer_Master.Customer_ID | Customer who took the loan |
| **Loan_Transactions** | Loan_ID | Loan_Data.Loan_ID | EMI/Prepayment for specific loan |
| **Loan_Transactions** | Customer_ID | Customer_Master.Customer_ID | Borrower making payment |
| **Loan_Transactions** | Linked_Account_Number | Account_Data.Account_Number | Account used for payment |
| **Credit_Card_Data** | Customer_ID | Customer_Master.Customer_ID | Card holder |
| **Cheque_Data** | Account_Number | Account_Data.Account_Number | Account from which cheque drawn |
| **Cheque_Data** | Customer_ID | Customer_Master.Customer_ID | Customer who issued cheque |
| **Cheque_Data** | Linked_Transaction_ID | Transaction_Data.Transaction_ID | Related transaction (if cleared) |
| **Remittance_Data** | Customer_ID | Customer_Master.Customer_ID | Customer sending remittance |
| **Remittance_Data** | Sender_Account_Number | Account_Data.Account_Number | Source account |
| **Risk_Fraud_Data** | Customer_ID | Customer_Master.Customer_ID | Alert raised for customer |
| **Risk_Fraud_Data** | Account_Number | Account_Data.Account_Number | Account involved in alert |
| **Risk_Fraud_Data** | Suspicious_Transaction_ID | Transaction_Data.Transaction_ID | Flagged transaction |
| **Digital_Banking** | Customer_ID | Customer_Master.Customer_ID | Customer's digital profile |
| **Service_Operations** | Customer_ID | Customer_Master.Customer_ID | Customer who raised ticket |
| **Service_Operations** | Assigned_To | Employee_Data.Employee_ID | Employee handling ticket |
| **Compliance_Audit** | Entity_ID | Customer/Account/Transaction | Entity being audited |
| **Compliance_Audit** | Action_By | Employee_Data.Employee_ID | Employee who performed action |
| **Employee_Data** | Branch_Code | Branch_Data.Branch_Code | All employees in single branch |
| **Customer_Master** | Relationship_Manager_ID | Employee_Data.Employee_ID | RM assigned to customer |

---

## 📋 Table Descriptions

### 1. Customer Master Data
**Purpose:** Core customer information - Who the customer is

| Field | Type | Description |
|-------|------|-------------|
| Customer_ID | String (PK) | Unique identifier (CUST0000001) |
| Full_Name | String | Indian full name |
| Date_of_Birth | Date | DOB (1960-2003) |
| Age | Integer | Age in completed years |
| Gender | String | Male / Female |
| Mobile_Number | String | Indian mobile (+91-XXXXXXXXXX) |
| Email_ID | String | Valid email format |
| Address_Line1 | String | Indian address format |
| City | String | Indian city |
| State | String | Indian state |
| Country | String | India |
| Postal_Code | String | 6-digit Indian pincode (ZIP Code) |
| KYC_Status | String | Verified / Pending / Expired |
| KYC_Verified_Date | Date | When KYC was verified |
| Customer_Type | String | Individual / Business |
| PAN_or_Tax_ID | String | Indian PAN format (XXXXX0000X) |
| Aadhaar_Number | String | 12-digit Aadhaar number |
| Nationality | String | Indian |
| Resident_Status | String | Resident / NRI / NRO |
| Marital_Status | String | Single / Married / Divorced / Widowed |
| **Family_Size** | Integer | Family size (1-6 members) |
| **Education_Level** | Integer | 1: Undergraduate, 2: Graduate, 3: Advanced/Professional |
| **Education_Description** | String | Undergraduate / Graduate / Advanced/Professional |
| Occupation | String | Indian occupation categories |
| **Experience_Years** | Integer | Years of professional experience |
| Employer_Name | String | Employer organization name |
| Annual_Income | Integer | Income in INR (EstimatedSalary) |
| Customer_Segment | String | Mass / Mass Affluent / Affluent / HNI / Ultra HNI |
| Risk_Profile | String | Low / Medium / High |
| Customer_Onboarding_Date | Date | When customer joined |
| **Tenure_Years** | Integer | Years as bank customer |
| Relationship_Manager_ID | String | Linked to Employee_ID |
| Preferred_Language | String | English / Hindi / Marathi / etc. |
| Communication_Preference | String | Email / SMS / WhatsApp / Phone Call |
| FATCA_Declaration | String | Submitted / Pending / Not Applicable |
| PEP_Flag | String | Yes / No (Politically Exposed Person) |
| Deceased_Flag | String | Yes / No |
| **Securities_Account** | String | Yes / No - Has securities/demat account |
| **Personal_Loan_Campaign_Accepted** | String | Yes / No - Accepted loan offer in last campaign |
| **Exited** | String | Yes / No - Customer left the bank |
| **Satisfaction_Score** | Integer | Customer satisfaction (1-5) |

---

### 2. Account Data
**Purpose:** Bank accounts held by customers

| Field | Type | Description |
|-------|------|-------------|
| Account_Number | String (PK) | 12-16 digit account number |
| Customer_ID | String (FK) | Links to Customer_Master |
| Account_Type | String | Savings / Current / FD |
| Account_Status | String | Active / Dormant / Closed / Frozen |
| Branch_Code | String (FK) | BR0001 (single branch) |
| IFSC_or_SWIFT_Code | String | ABCB0000001 |
| Opening_Date | Date | Account opening date |
| Closing_Date | Date | If closed |
| Current_Balance | Integer | Balance in INR |
| Available_Balance | Integer | Available for withdrawal |
| Minimum_Balance_Required | Integer | MAB requirement |
| Interest_Rate | Float | Interest rate % |
| Last_Transaction_Date | Date | Most recent transaction |
| Overdraft_Limit | Integer | OD limit for current accounts |
| Nominee_Name | String | Nominee details |
| Joint_Account_Flag | String | Yes / No |

---

### 3. Transaction Data
**Purpose:** Every debit/credit transaction

| Field | Type | Description |
|-------|------|-------------|
| Transaction_ID | String (PK) | Unique ID (TXN0000000001) |
| Account_Number | String (FK) | Links to Account_Data |
| Customer_ID | String (FK) | Links to Customer_Master |
| Transaction_Date | Date | Date of transaction |
| Transaction_Time | Time | Time of transaction |
| Transaction_Type | String | Debit / Credit |
| Channel | String | UPI / NEFT / RTGS / ATM / Branch / Cheque / IMPS |
| Amount | Integer | Amount in INR |
| Currency | String | INR |
| Transaction_Status | String | Success / Failed / Reversed |
| Counterparty_Account | String | Other party's account |
| Counterparty_Bank | String | Other party's bank |
| Merchant_Name | String | Merchant for UPI payments |
| Merchant_Category | String | Category (Grocery, Travel, etc.) |
| Reference_Number | String | UTR/Reference number |
| Description | String | Transaction description |
| Location | String | City, State |
| Device_ID | String | Device used |
| IP_Address | String | IP address for digital transactions |

---

### 4. Loan Data
**Purpose:** Loan accounts for borrowers

| Field | Type | Description |
|-------|------|-------------|
| Loan_ID | String (PK) | Unique ID (LN00000001) |
| Customer_ID | String (FK) | Links to Customer_Master |
| Loan_Type | String | Home / Personal / Auto / Education / Gold / Business |
| Loan_Amount | Integer | Sanctioned amount |
| Disbursed_Amount | Integer | Amount disbursed |
| Interest_Rate | Float | Interest rate % |
| Tenure_Months | Integer | Loan tenure |
| EMI_Amount | Integer | Monthly EMI |
| EMI_Due_Date | Integer | Day of month (1-28) |
| Outstanding_Principal | Integer | Remaining principal |
| Loan_Status | String | Active / Closed / NPA |
| Disbursement_Date | Date | When disbursed |
| Maturity_Date | Date | Loan end date |
| Collateral_Type | String | Property / Vehicle / Gold / None |
| Collateral_Value | Integer | Collateral valuation |
| Guarantor_Name | String | Guarantor if any |
| Credit_Score | Integer | CIBIL score (650-850) |
| Prepayment_Allowed_Flag | String | Yes / No |

---

### 5. Loan Transactions Data ⭐ NEW
**Purpose:** All loan-related transactions (EMI payments, prepayments, disbursements)

| Field | Type | Description |
|-------|------|-------------|
| Loan_Transaction_ID | String (PK) | Unique ID (LTX0000000001) |
| Loan_ID | String (FK) | Links to Loan_Data |
| Customer_ID | String (FK) | Links to Customer_Master |
| Linked_Account_Number | String (FK) | Account used for payment |
| Transaction_Date | Date | Payment date |
| Transaction_Type | String | Disbursement / EMI Payment / Prepayment / Loan Closure |
| Amount | Integer | Payment amount |
| Principal_Component | Integer | Principal portion |
| Interest_Component | Integer | Interest portion |
| Outstanding_After_Transaction | Integer | Outstanding after payment |
| Payment_Mode | String | Auto Debit / NEFT / UPI / Branch / Cheque |
| Reference_Number | String | Transaction reference |
| Transaction_Status | String | Success / Failed / Delayed |
| Remarks | String | EMI number, prepayment details |

---

### 6. Credit Card Data
**Purpose:** Credit card details

| Field | Type | Description |
|-------|------|-------------|
| Card_Number | String (PK) | Masked card (XXXX-XXXX-XXXX-1234) |
| Customer_ID | String (FK) | Links to Customer_Master |
| Card_Type | String | Platinum / Gold / Silver / Titanium / Classic / Signature / Infinite |
| Card_Status | String | Active / Blocked / Expired |
| Credit_Limit | Integer | Total credit limit |
| Available_Limit | Integer | Available credit |
| Billing_Cycle_Date | Integer | Billing date (1-28) |
| Due_Date | Integer | Payment due date (1-28) |
| Minimum_Due | Integer | Minimum payment |
| Outstanding_Balance | Integer | Current outstanding |
| Last_Payment_Date | Date | Last payment made |
| **Avg_Monthly_Spending** | Integer | Average monthly credit card spending (CCAvg) |
| Reward_Points | Integer | Accumulated points (Points Earned) |
| International_Usage_Flag | String | Enabled / Disabled |

---

### 7. Cheque Data ⭐ NEW
**Purpose:** Cheque book and cheque transaction details

| Field | Type | Description |
|-------|------|-------------|
| Cheque_ID | String (PK) | Unique ID (CHQ00000001) |
| Cheque_Number | String | 6-digit cheque number |
| Cheque_Book_Series | String | Cheque book series (CB000001) |
| Account_Number | String (FK) | Links to Account_Data |
| Customer_ID | String (FK) | Links to Customer_Master |
| MICR_Code | String | 9-digit MICR code |
| Cheque_Type | String | Bearer / Order / Crossed / Account Payee |
| Issue_Date | Date | When cheque was issued |
| Cheque_Date | Date | Date written on cheque |
| Payee_Name | String | Payee (Individual/Business/Utility) |
| Payee_Category | String | Individual / Business / Utility / Education / Government |
| Amount | Integer | Cheque amount |
| Amount_In_Words | String | Amount in words |
| Cheque_Status | String | Cleared / Bounced / Stopped / Expired / Issued |
| Presentation_Date | Date | When presented at bank |
| Presentation_Bank | String | Bank where presented |
| Clearing_Date | Date | When cleared (if cleared) |
| Bounce_Reason | String | Reason for bounce (if bounced) |
| Linked_Transaction_ID | String (FK) | Links to Transaction_Data |
| Remarks | String | Additional notes |

**Bounce Reasons:** Insufficient Funds, Signature Mismatch, Account Closed, Payment Stopped, Post-Dated, Stale/Expired, Amount Mismatch, Alterations, Account Frozen

---

### 8. Remittance Data ⭐ NEW
**Purpose:** Domestic and International money transfers

| Field | Type | Description |
|-------|------|-------------|
| Remittance_ID | String (PK) | Unique ID (RMT00000001) |
| Customer_ID | String (FK) | Links to Customer_Master |
| Sender_Account_Number | String (FK) | Links to Account_Data |
| Remittance_Type | String | Domestic / International |
| Remittance_Date | Date | Date of remittance |
| Remittance_Time | Time | Time of remittance |
| Amount_INR | Integer | Amount in INR |
| Amount_Foreign_Currency | Float | Amount in foreign currency |
| Currency | String | INR / USD / GBP / EUR / AED / SGD etc. |
| Exchange_Rate | Float | Conversion rate |
| Beneficiary_Name | String | Recipient name |
| Beneficiary_Account | String | Recipient account |
| Beneficiary_Bank | String | Recipient bank |
| Beneficiary_Country | String | India / USA / UK / UAE etc. |
| Purpose | String | Family Maintenance / Education / Medical / Business |
| Channel | String | NEFT / RTGS / IMPS / UPI / SWIFT / Wire Transfer |
| Processing_Time | String | Instant / Same Day / 1-2 Days |
| Charges | Integer | Transfer charges |
| Status | String | Completed / Pending / Failed / Cancelled |
| Reference_Number | String | 16-character reference |
| Remarks | String | Transfer details |

**International Destinations:** USA (USD), UK (GBP), UAE (AED), Singapore (SGD), Canada (CAD), Australia (AUD), Germany (EUR), Saudi Arabia (SAR), Qatar (QAR), Kuwait (KWD)

---

### 9. Risk & Fraud Data
**Purpose:** AML, Fraud, and Compliance alerts

| Field | Type | Description |
|-------|------|-------------|
| Alert_ID | String (PK) | Unique ID (ALT0000001) |
| Customer_ID | String (FK) | Links to Customer_Master |
| Account_Number | String (FK) | Links to Account_Data |
| Risk_Score | Integer | Score (50-100) |
| Alert_Type | String | AML / Fraud / Compliance |
| Triggered_Rule | String | Rule that triggered alert |
| Alert_Date | DateTime | When alert was raised |
| Alert_Status | String | Open / Closed / Escalated |
| Investigation_Notes | String | Notes from investigation |
| Freeze_Flag | String | Yes / No |
| Freeze_Date | Date | When frozen |
| Suspicious_Transaction_ID | String (FK) | Links to Transaction_Data |

---

### 10. Branch Data
**Purpose:** Single branch office details

| Field | Type | Description |
|-------|------|-------------|
| Branch_Code | String (PK) | BR0001 |
| Branch_Name | String | Mumbai Main Branch |
| City | String | Mumbai |
| Region | String | West |
| Branch_Manager_ID | String (FK) | EMP00001 |

---

### 11. Employee Data
**Purpose:** Branch employees

| Field | Type | Description |
|-------|------|-------------|
| Employee_ID | String (PK) | Unique ID (EMP00001) |
| Employee_Name | String | Indian full name |
| Role | String | Branch Manager / Teller / Loan Officer / etc. |
| Department | String | Retail Banking / Loans / Operations / etc. |
| Branch_Code | String (FK) | Links to Branch_Data (single branch) |
| Joining_Date | Date | Employment start date |
| Performance_Rating | Float | Rating (2.5 - 5.0) |

---

### 12. Digital Banking Data
**Purpose:** Mobile/Internet banking usage

| Field | Type | Description |
|-------|------|-------------|
| Login_ID | String (PK) | Unique login ID (USR00000001) |
| Customer_ID | String (FK) | Links to Customer_Master |
| Last_Login_Date | DateTime | Most recent login |
| Device_Type | String | Android / iOS / Windows / MacOS |
| OS_Version | String | Operating system version |
| App_Version | String | Mobile app version |
| Failed_Login_Attempts | Integer | Failed attempts count |
| Two_Factor_Enabled_Flag | String | Yes / No |
| Session_Duration | Integer | Session length in seconds |

---

### 13. Compliance & Audit Data
**Purpose:** Audit trail and regulatory reporting

| Field | Type | Description |
|-------|------|-------------|
| Audit_ID | String (PK) | Unique ID (AUD00000001) |
| Entity_Type | String | Customer / Account / Transaction |
| Entity_ID | String (FK) | ID of the entity being audited |
| Action_Performed | String | Type of action |
| Action_By | String (FK) | Links to Employee_Data |
| Action_Timestamp | DateTime | When action was performed |
| Old_Value | String | Previous value |
| New_Value | String | Updated value |
| Regulatory_Report_Flag | String | Yes / No |
| Report_Date | Date | When reported to regulator |

---

### 14. Service & Operations Data
**Purpose:** Customer service tickets and complaints

| Field | Type | Description |
|-------|------|-------------|
| Ticket_ID | String (PK) | Unique ID (TKT00000001) |
| Customer_ID | String (FK) | Links to Customer_Master |
| Issue_Type | String | Type of issue |
| Channel | String | Call / Email / Branch / Chat / Mobile App |
| Priority | String | Low / Medium / High / Critical |
| Status | String | Open / In Progress / Resolved / Closed |
| Created_Date | DateTime | When ticket was created |
| Resolved_Date | DateTime | When resolved |
| Assigned_To | String (FK) | Links to Employee_Data |
| SLA_Breach_Flag | String | Yes / No |
| **Is_Complaint** | String | Yes / No - Is this a formal complaint |
| **Complaint_Category** | String | Service Delay / Staff Behavior / Charges Dispute / Technical Issue / Fraud / Product Issue / Account Related |
| **Resolution_Satisfaction_Score** | Integer | Customer satisfaction with resolution (1-5) |

---

## 🤖 ML/Analytics Feature Mapping

This dataset supports common banking ML use cases. Here's how the fields map:

### Customer Churn Prediction Features

| ML Feature | Dataset Field | Table | Notes |
|------------|--------------|-------|-------|
| CustomerID | Customer_ID | Customer_Master | Unique identifier |
| Surname | Full_Name | Customer_Master | Extract surname from full name |
| CreditScore | Credit_Score_at_Sanction | Loan_Data | Join by Customer_ID |
| Geography | City, State | Customer_Master | Customer location |
| Gender | Gender | Customer_Master | Male / Female |
| Age | Age | Customer_Master | Age in years |
| Tenure | Tenure_Years | Customer_Master | Years as customer |
| Balance | Current_Balance | Account_Data | Join by Customer_ID |
| NumOfProducts | - | Multiple | Count across Account, Loan, CC, FD tables |
| HasCrCard | - | Credit_Card_Data | Check if customer exists |
| IsActiveMember | Account_Status, Last_Transaction_Date | Account_Data | Active accounts with recent transactions |
| EstimatedSalary | Annual_Income | Customer_Master | Annual income in INR |
| **Exited** | Exited | Customer_Master | Target variable (Yes/No) |
| Complain | Is_Complaint | Service_Operations | Has filed complaint |
| Satisfaction Score | Satisfaction_Score | Customer_Master | 1-5 rating |
| Card Type | Card_Type | Credit_Card_Data | Platinum/Gold/Silver etc. |
| Points Earned | Reward_Points | Credit_Card_Data | Accumulated points |

### Loan Campaign Cross-Sell Features

| ML Feature | Dataset Field | Table | Notes |
|------------|--------------|-------|-------|
| ID | Customer_ID | Customer_Master | Unique identifier |
| Age | Age | Customer_Master | Age in years |
| Experience | Experience_Years | Customer_Master | Professional experience |
| Income | Annual_Income | Customer_Master | Annual income (in INR, divide by 1000 for $000) |
| ZIP Code | Postal_Code | Customer_Master | 6-digit PIN code |
| Family | Family_Size | Customer_Master | Family size (1-6) |
| CCAvg | Avg_Monthly_Spending | Credit_Card_Data | Monthly CC spending |
| Education | Education_Level | Customer_Master | 1=Undergrad, 2=Graduate, 3=Advanced |
| Mortgage | - | Loan_Data | Filter where Loan_Type = "Home" |
| **Personal Loan** | Personal_Loan_Campaign_Accepted | Customer_Master | Target variable (Yes/No) |
| Securities Account | Securities_Account | Customer_Master | Has demat account (Yes/No) |
| CD Account | - | Fixed_Deposits | Check if customer has FD |
| Online | NetBanking_Enabled | Account_Data | Uses internet banking |
| Credit Card | - | Credit_Card_Data | Has credit card (check existence) |

---

## 📈 Data Volume Summary

| Table | Target Records | Description |
|-------|----------------|-------------|
| Customer_Master | ~3,000 | Core customer base |
| Account_Data | ~5,000 | 1.7 accounts per customer |
| Transaction_Data | ~15,000 | ~3 transactions per account |
| Loan_Data | ~2,000 | ~67% customer penetration |
| **Loan_Transactions** | ~10,000+ | EMI payments, prepayments, disbursements |
| Credit_Card_Data | ~2,500 | ~83% customer penetration |
| **Cheque_Data** | ~2,000 | Issued/Cleared/Bounced cheques |
| **Remittance_Data** | ~1,500 | 70% domestic, 30% international |
| Risk_Fraud_Data | ~800 | ~27% customers flagged |
| Branch_Data | 1 | **Single branch (BR0001)** |
| Employee_Data | ~50 | Branch staff |
| Digital_Banking | ~3,500 | Digital users |
| Compliance_Audit | ~1,500 | Audit records |
| Service_Operations | ~1,200 | Support tickets |
| **TOTAL** | **~48,000+** | All interconnected |

---

## 🚀 How to Use

### Generate the Data

```bash
# Install dependencies
pip install pandas openpyxl

# Run the generator
python generate_banking_data.py
```

### Output
- `Indian_Banking_Demo_Data.xlsx` - Formatted Excel with 14 sheets (one per table)

---

## ✅ Data Quality Features

1. **Realistic Indian Data**
   - Indian names, cities, states, PIN codes
   - Valid PAN format (XXXXX0000X)
   - Indian mobile format (+91-XXXXXXXXXX)
   - ABC Bank with IFSC: ABCB0000001

2. **Temporal Consistency**
   - Customer onboarding date precedes account opening
   - Transactions occur after account opening
   - Loan disbursement after customer onboarding
   - EMI payments are sequential after disbursement
   - Cheque dates are logically consistent
   - KYC date after onboarding

3. **Financial Logic**
   - Account balances are realistic
   - EMI calculated using standard formula
   - Loan outstanding decreases with each EMI
   - Principal and interest components properly split
   - Credit utilization within limits
   - Exchange rates are realistic for remittances

4. **Referential Integrity**
   - All foreign keys reference valid records
   - Loan transactions linked to valid loans and accounts
   - Cheques linked to valid accounts and transactions
   - Remittances linked to valid customer accounts
   - Employees assigned to the single branch
   - Relationship managers exist in employee table
   - Suspicious transactions exist in transaction table

---

## 🏢 Single Branch Context

All data is generated for a **single branch office** of **ABC Bank** in **Mumbai, Maharashtra**:

| Attribute | Value |
|-----------|-------|
| **Bank Name** | ABC Bank |
| **Branch Code** | BR0001 |
| **Branch Name** | Mumbai Main Branch |
| **IFSC Code** | ABCB0000001 |
| **City** | Mumbai |
| **State** | Maharashtra |
| **Region** | West |

This ensures:
- All accounts belong to one branch
- All employees work at one branch
- 85% customers from Mumbai area
- 85% transactions from Mumbai location
- Consistent IFSC code across all accounts
- Unified reporting and analytics context

---

## 📝 License

This is demo/synthetic data for testing and demonstration purposes only. Not for production use.
