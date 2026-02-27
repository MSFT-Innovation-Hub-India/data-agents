-- ============================================================
-- ABC BANK - DATABASE SCHEMA (Microsoft Fabric Warehouse)
-- Single Branch: Mumbai Main Branch (BR0001)
-- IFSC: ABCB0000001
-- ============================================================
-- Generated for: Indian Banking Demo Data (24 Tables)
-- Platform: Microsoft Fabric Warehouse
-- ============================================================
-- NOTE: Fabric Warehouse does not support:
--   - CREATE DATABASE / USE
--   - FOREIGN KEY constraints
--   - CHECK / DEFAULT constraints
--   - Non-clustered indexes (auto-managed by Fabric)
--   - IF OBJECT_ID / GO batch separators / PRINT
-- Connect directly to your Fabric Warehouse before running.
-- ============================================================


-- ============================================================
-- DROP TABLES (in reverse dependency order)
-- ============================================================
DROP TABLE IF EXISTS dbo.Service_Operations;
DROP TABLE IF EXISTS dbo.Compliance_Audit;
DROP TABLE IF EXISTS dbo.Digital_Banking;
DROP TABLE IF EXISTS dbo.Risk_Fraud_Data;
DROP TABLE IF EXISTS dbo.Account_Closures;
DROP TABLE IF EXISTS dbo.Locker_Data;
DROP TABLE IF EXISTS dbo.Document_Master;
DROP TABLE IF EXISTS dbo.Interest_Charges;
DROP TABLE IF EXISTS dbo.Guarantor_Data;
DROP TABLE IF EXISTS dbo.Nominee_Data;
DROP TABLE IF EXISTS dbo.Beneficiary_Master;
DROP TABLE IF EXISTS dbo.Standing_Instructions;
DROP TABLE IF EXISTS dbo.Remittance_Data;
DROP TABLE IF EXISTS dbo.Cheque_Data;
DROP TABLE IF EXISTS dbo.Debit_Card_Data;
DROP TABLE IF EXISTS dbo.Credit_Card_Data;
DROP TABLE IF EXISTS dbo.Fixed_Deposits;
DROP TABLE IF EXISTS dbo.Loan_Transactions;
DROP TABLE IF EXISTS dbo.Loan_Data;
DROP TABLE IF EXISTS dbo.Transaction_Data;
DROP TABLE IF EXISTS dbo.Account_Data;
DROP TABLE IF EXISTS dbo.Customer_Master;
DROP TABLE IF EXISTS dbo.Employee_Data;
DROP TABLE IF EXISTS dbo.Branch_Data;


-- ============================================================
-- 1. BRANCH DATA
-- ============================================================
CREATE TABLE dbo.Branch_Data (
    Branch_Code             VARCHAR(6)      NOT NULL,
    Branch_Name             VARCHAR(50)     NOT NULL,
    City                    VARCHAR(50)     NOT NULL,
    Region                  VARCHAR(10)     NOT NULL,
    Branch_Manager_ID       VARCHAR(8)      NULL
);


-- ============================================================
-- 2. EMPLOYEE DATA
-- ============================================================
CREATE TABLE dbo.Employee_Data (
    Employee_ID             VARCHAR(8)      NOT NULL,
    Employee_Name           VARCHAR(100)    NOT NULL,
    Role                    VARCHAR(30)     NOT NULL,
    Department              VARCHAR(30)     NOT NULL,
    Branch_Code             VARCHAR(6)      NOT NULL,
    Joining_Date            DATE            NOT NULL,
    Performance_Rating      DECIMAL(2,1)    NULL
);


-- ============================================================
-- 3. CUSTOMER MASTER DATA
-- ============================================================
CREATE TABLE dbo.Customer_Master (
    Customer_ID                     VARCHAR(11)     NOT NULL,
    Full_Name                       VARCHAR(100)    NOT NULL,
    Date_of_Birth                   DATE            NOT NULL,
    Age                             INT             NOT NULL,
    Gender                          VARCHAR(10)     NOT NULL,
    Mobile_Number                   VARCHAR(16)     NOT NULL,
    Email_ID                        VARCHAR(100)    NULL,
    Address_Line1                   VARCHAR(200)    NULL,
    City                            VARCHAR(50)     NOT NULL,
    State                           VARCHAR(50)     NOT NULL,
    Country                         VARCHAR(10)     NOT NULL,
    Postal_Code                     VARCHAR(6)      NOT NULL,
    KYC_Status                      VARCHAR(10)     NOT NULL,
    KYC_Verified_Date               DATE            NULL,
    Customer_Type                   VARCHAR(15)     NOT NULL,
    PAN_or_Tax_ID                   VARCHAR(10)     NOT NULL,
    Aadhaar_Number                  VARCHAR(14)     NULL,
    Nationality                     VARCHAR(10)     NOT NULL,
    Resident_Status                 VARCHAR(10)     NOT NULL,
    Marital_Status                  VARCHAR(10)     NULL,
    Family_Size                     INT             NULL,
    Education_Level                 INT             NULL,
    Education_Description           VARCHAR(25)     NULL,
    Occupation                      VARCHAR(50)     NULL,
    Experience_Years                INT             NULL,
    Employer_Name                   VARCHAR(100)    NULL,
    Annual_Income                   INT             NULL,
    Customer_Segment                VARCHAR(20)     NULL,
    Risk_Profile                    VARCHAR(10)     NOT NULL,
    Customer_Onboarding_Date        DATE            NOT NULL,
    Tenure_Years                    INT             NULL,
    Relationship_Manager_ID         VARCHAR(8)      NULL,
    Preferred_Language              VARCHAR(15)     NULL,
    Communication_Preference        VARCHAR(15)     NULL,
    FATCA_Declaration               VARCHAR(15)     NULL,
    PEP_Flag                        VARCHAR(3)      NOT NULL,
    Deceased_Flag                   VARCHAR(3)      NOT NULL,
    Securities_Account              VARCHAR(3)      NULL,
    Personal_Loan_Campaign_Accepted VARCHAR(3)      NULL,
    Exited                          VARCHAR(3)      NULL,
    Satisfaction_Score              INT             NULL
);


-- ============================================================
-- 4. ACCOUNT DATA
-- ============================================================
CREATE TABLE dbo.Account_Data (
    Account_Number              VARCHAR(16)     NOT NULL,
    Customer_ID                 VARCHAR(11)     NOT NULL,
    Account_Type                VARCHAR(10)     NOT NULL,
    Account_Status              VARCHAR(10)     NOT NULL,
    Branch_Code                 VARCHAR(6)      NOT NULL,
    IFSC_or_SWIFT_Code          VARCHAR(11)     NOT NULL,
    Opening_Date                DATE            NOT NULL,
    Closing_Date                DATE            NULL,
    Current_Balance             BIGINT          NULL,
    Available_Balance           BIGINT          NULL,
    Minimum_Balance_Required    INT             NULL,
    Interest_Rate               DECIMAL(4,2)    NULL,
    Last_Transaction_Date       DATE            NULL,
    Last_Interest_Credit_Date   DATE            NULL,
    Overdraft_Limit             INT             NULL,
    Nominee_Name                VARCHAR(100)    NULL,
    Joint_Account_Flag          VARCHAR(3)      NOT NULL,
    SMS_Alert_Enabled           VARCHAR(3)      NULL,
    Email_Alert_Enabled         VARCHAR(3)      NULL,
    Debit_Card_Linked           VARCHAR(3)      NULL,
    NetBanking_Enabled          VARCHAR(3)      NULL,
    Mobile_Banking_Enabled      VARCHAR(3)      NULL,
    Cheque_Book_Issued          VARCHAR(3)      NULL,
    Statement_Frequency         VARCHAR(15)     NULL,
    Lien_Amount                 INT             NULL,
    Hold_Amount                 INT             NULL
);


-- ============================================================
-- 5. TRANSACTION DATA
-- ============================================================
CREATE TABLE dbo.Transaction_Data (
    Transaction_ID              VARCHAR(13)     NOT NULL,
    Account_Number              VARCHAR(16)     NOT NULL,
    Customer_ID                 VARCHAR(11)     NOT NULL,
    Transaction_Date            DATE            NOT NULL,
    Transaction_Time            VARCHAR(8)      NULL,
    Transaction_Type            VARCHAR(10)     NOT NULL,
    Channel                     VARCHAR(10)     NOT NULL,
    Amount                      BIGINT          NOT NULL,
    Currency                    VARCHAR(3)      NOT NULL,
    Transaction_Status          VARCHAR(10)     NOT NULL,
    Counterparty_Account        VARCHAR(16)     NULL,
    Counterparty_Bank           VARCHAR(50)     NULL,
    Merchant_Name               VARCHAR(50)     NULL,
    Merchant_Category           VARCHAR(30)     NULL,
    Reference_Number            VARCHAR(12)     NULL,
    Description                 VARCHAR(200)    NULL,
    Location                    VARCHAR(100)    NULL,
    Device_ID                   VARCHAR(9)      NULL,
    IP_Address                  VARCHAR(15)     NULL
);


-- ============================================================
-- 6. LOAN DATA
-- ============================================================
CREATE TABLE dbo.Loan_Data (
    Loan_ID                     VARCHAR(10)     NOT NULL,
    Customer_ID                 VARCHAR(11)     NOT NULL,
    Loan_Type                   VARCHAR(15)     NOT NULL,
    Loan_Amount                 BIGINT          NOT NULL,
    Disbursed_Amount            BIGINT          NULL,
    Processing_Fee              INT             NULL,
    Interest_Rate               DECIMAL(4,2)    NOT NULL,
    Tenure_Months               INT             NOT NULL,
    EMI_Amount                  INT             NOT NULL,
    EMI_Due_Date                INT             NULL,
    EMIs_Paid                   INT             NULL,
    EMIs_Remaining              INT             NULL,
    Outstanding_Principal       BIGINT          NULL,
    Outstanding_Interest        BIGINT          NULL,
    Total_Outstanding           BIGINT          NULL,
    Loan_Status                 VARCHAR(10)     NOT NULL,
    Days_Past_Due               INT             NULL,
    DPD_Bucket                  VARCHAR(5)      NULL,
    Disbursement_Date           DATE            NOT NULL,
    First_EMI_Date              DATE            NULL,
    Maturity_Date               DATE            NOT NULL,
    Last_Payment_Date           DATE            NULL,
    Collateral_Type             VARCHAR(20)     NULL,
    Collateral_Value            BIGINT          NULL,
    LTV_Ratio                   DECIMAL(5,2)    NULL,
    Guarantor_Required          VARCHAR(3)      NULL,
    Credit_Score_at_Sanction    INT             NULL,
    Prepayment_Allowed_Flag     VARCHAR(3)      NULL,
    Prepayment_Penalty_Percent  DECIMAL(3,2)    NULL,
    Restructured_Flag           VARCHAR(3)      NULL,
    Moratorium_Availed          VARCHAR(3)      NULL,
    Insurance_Linked            VARCHAR(3)      NULL,
    Sanction_Authority          VARCHAR(8)      NULL,
    Loan_Purpose                VARCHAR(30)     NULL
);


-- ============================================================
-- 7. LOAN TRANSACTIONS
-- ============================================================
CREATE TABLE dbo.Loan_Transactions (
    Loan_Transaction_ID             VARCHAR(13)     NOT NULL,
    Loan_ID                         VARCHAR(10)     NOT NULL,
    Customer_ID                     VARCHAR(11)     NOT NULL,
    Linked_Account_Number           VARCHAR(16)     NULL,
    Transaction_Date                DATE            NOT NULL,
    Transaction_Type                VARCHAR(20)     NOT NULL,
    Amount                          BIGINT          NOT NULL,
    Principal_Component             BIGINT          NULL,
    Interest_Component              BIGINT          NULL,
    Outstanding_After_Transaction   BIGINT          NULL,
    Payment_Mode                    VARCHAR(15)     NULL,
    Reference_Number                VARCHAR(12)     NULL,
    Transaction_Status              VARCHAR(10)     NOT NULL,
    Remarks                         VARCHAR(100)    NULL
);


-- ============================================================
-- 8. FIXED DEPOSITS
-- ============================================================
CREATE TABLE dbo.Fixed_Deposits (
    FD_Number                   VARCHAR(12)     NOT NULL,
    Customer_ID                 VARCHAR(11)     NOT NULL,
    Linked_Account              VARCHAR(16)     NULL,
    FD_Type                     VARCHAR(25)     NOT NULL,
    Principal_Amount            BIGINT          NOT NULL,
    Interest_Rate               DECIMAL(4,2)    NOT NULL,
    Tenure_Days                 INT             NOT NULL,
    Opening_Date                DATE            NOT NULL,
    Maturity_Date               DATE            NOT NULL,
    Maturity_Amount             DECIMAL(14,2)   NULL,
    Interest_Payout_Frequency   VARCHAR(15)     NULL,
    Auto_Renewal                VARCHAR(3)      NULL,
    Premature_Withdrawal        VARCHAR(3)      NULL,
    TDS_Applicable              VARCHAR(3)      NULL,
    Nomination_Registered       VARCHAR(3)      NULL,
    Status                      VARCHAR(10)     NOT NULL
);


-- ============================================================
-- 9. CREDIT CARD DATA
-- ============================================================
CREATE TABLE dbo.Credit_Card_Data (
    Card_Number                 VARCHAR(19)     NOT NULL,
    Customer_ID                 VARCHAR(11)     NOT NULL,
    Card_Type                   VARCHAR(15)     NOT NULL,
    Card_Status                 VARCHAR(10)     NOT NULL,
    Credit_Limit                INT             NOT NULL,
    Available_Limit             INT             NULL,
    Billing_Cycle_Date          INT             NULL,
    Due_Date                    INT             NULL,
    Minimum_Due                 INT             NULL,
    Outstanding_Balance         INT             NULL,
    Last_Payment_Date           DATE            NULL,
    Avg_Monthly_Spending        INT             NULL,
    Reward_Points               INT             NULL,
    International_Usage_Flag    VARCHAR(10)     NULL
);


-- ============================================================
-- 10. DEBIT CARD DATA
-- ============================================================
CREATE TABLE dbo.Debit_Card_Data (
    Card_Number                 VARCHAR(19)     NOT NULL,
    Account_Number              VARCHAR(16)     NOT NULL,
    Customer_ID                 VARCHAR(11)     NOT NULL,
    Card_Type                   VARCHAR(10)     NOT NULL,
    Card_Network                VARCHAR(12)     NOT NULL,
    Issue_Date                  DATE            NOT NULL,
    Expiry_Date                 DATE            NOT NULL,
    CVV_Set                     VARCHAR(3)      NULL,
    PIN_Set                     VARCHAR(3)      NULL,
    ATM_Limit_Daily             INT             NULL,
    POS_Limit_Daily             INT             NULL,
    International_Usage         VARCHAR(10)     NULL,
    Contactless_Enabled         VARCHAR(3)      NULL,
    Online_Transaction          VARCHAR(10)     NULL,
    Last_Used_Date              DATE            NULL,
    Status                      VARCHAR(15)     NOT NULL,
    Block_Reason                VARCHAR(30)     NULL
);


-- ============================================================
-- 11. CHEQUE DATA
-- ============================================================
CREATE TABLE dbo.Cheque_Data (
    Cheque_ID                   VARCHAR(11)     NOT NULL,
    Cheque_Number               VARCHAR(6)      NOT NULL,
    Cheque_Book_Series          VARCHAR(8)      NULL,
    Account_Number              VARCHAR(16)     NOT NULL,
    Customer_ID                 VARCHAR(11)     NOT NULL,
    MICR_Code                   VARCHAR(9)      NULL,
    Cheque_Type                 VARCHAR(15)     NOT NULL,
    Issue_Date                  DATE            NOT NULL,
    Cheque_Date                 DATE            NOT NULL,
    Payee_Name                  VARCHAR(100)    NOT NULL,
    Payee_Category              VARCHAR(15)     NULL,
    Amount                      BIGINT          NOT NULL,
    Amount_In_Words             VARCHAR(100)    NULL,
    Cheque_Status               VARCHAR(10)     NOT NULL,
    Presentation_Date           DATE            NULL,
    Presentation_Bank           VARCHAR(50)     NULL,
    Clearing_Date               DATE            NULL,
    Bounce_Reason               VARCHAR(50)     NULL,
    Linked_Transaction_ID       VARCHAR(13)     NULL,
    Remarks                     VARCHAR(100)    NULL
);


-- ============================================================
-- 12. REMITTANCE DATA
-- ============================================================
CREATE TABLE dbo.Remittance_Data (
    Remittance_ID               VARCHAR(11)     NOT NULL,
    Customer_ID                 VARCHAR(11)     NOT NULL,
    Sender_Account_Number       VARCHAR(16)     NOT NULL,
    Remittance_Type             VARCHAR(15)     NOT NULL,
    Remittance_Date             DATE            NOT NULL,
    Remittance_Time             VARCHAR(8)      NULL,
    Amount_INR                  BIGINT          NOT NULL,
    Amount_Foreign_Currency     DECIMAL(14,2)   NULL,
    Currency                    VARCHAR(3)      NOT NULL,
    Exchange_Rate               DECIMAL(8,2)    NULL,
    Beneficiary_Name            VARCHAR(100)    NOT NULL,
    Beneficiary_Account         VARCHAR(16)     NULL,
    Beneficiary_Bank            VARCHAR(100)    NULL,
    Beneficiary_Country         VARCHAR(30)     NULL,
    Purpose                     VARCHAR(30)     NULL,
    Channel                     VARCHAR(20)     NOT NULL,
    Processing_Time             VARCHAR(25)     NULL,
    Charges                     INT             NULL,
    Status                      VARCHAR(15)     NOT NULL,
    Reference_Number            VARCHAR(16)     NULL,
    Remarks                     VARCHAR(100)    NULL
);


-- ============================================================
-- 13. STANDING INSTRUCTIONS
-- ============================================================
CREATE TABLE dbo.Standing_Instructions (
    SI_ID                       VARCHAR(12)     NOT NULL,
    Account_Number              VARCHAR(16)     NOT NULL,
    Customer_ID                 VARCHAR(11)     NOT NULL,
    SI_Type                     VARCHAR(25)     NOT NULL,
    Beneficiary_Name            VARCHAR(100)    NULL,
    Beneficiary_Account         VARCHAR(16)     NULL,
    Amount                      INT             NOT NULL,
    Frequency                   VARCHAR(15)     NOT NULL,
    Execution_Day               INT             NULL,
    Start_Date                  DATE            NOT NULL,
    End_Date                    DATE            NULL,
    Next_Execution_Date         DATE            NULL,
    Last_Executed_Date          DATE            NULL,
    Last_Execution_Status       VARCHAR(20)     NULL,
    Total_Executions            INT             NULL,
    Failed_Executions           INT             NULL,
    Status                      VARCHAR(15)     NOT NULL
);


-- ============================================================
-- 14. BENEFICIARY MASTER
-- ============================================================
CREATE TABLE dbo.Beneficiary_Master (
    Beneficiary_ID              VARCHAR(11)     NOT NULL,
    Customer_ID                 VARCHAR(11)     NOT NULL,
    Beneficiary_Name            VARCHAR(100)    NOT NULL,
    Beneficiary_Nickname        VARCHAR(10)     NULL,
    Bank_Name                   VARCHAR(50)     NULL,
    Account_Number              VARCHAR(16)     NULL,
    IFSC_Code                   VARCHAR(11)     NULL,
    Account_Type                VARCHAR(10)     NULL,
    Transfer_Type               VARCHAR(15)     NULL,
    UPI_ID                      VARCHAR(50)     NULL,
    Daily_Limit                 INT             NULL,
    Is_Verified                 VARCHAR(3)      NULL,
    Added_Date                  DATE            NOT NULL,
    Last_Transfer_Date          DATE            NULL,
    Total_Transfers             INT             NULL,
    Status                      VARCHAR(10)     NOT NULL
);


-- ============================================================
-- 15. NOMINEE DATA
-- ============================================================
CREATE TABLE dbo.Nominee_Data (
    Nominee_ID                  VARCHAR(11)     NOT NULL,
    Customer_ID                 VARCHAR(11)     NOT NULL,
    Asset_Type                  VARCHAR(10)     NOT NULL,
    Asset_ID                    VARCHAR(16)     NOT NULL,
    Nominee_Name                VARCHAR(100)    NOT NULL,
    Relationship                VARCHAR(10)     NULL,
    Date_of_Birth               DATE            NULL,
    Percentage_Share            INT             NULL,
    Nominee_Address             VARCHAR(200)    NULL,
    Nominee_City                VARCHAR(20)     NULL,
    Nominee_Phone               VARCHAR(16)     NULL,
    Is_Minor                    VARCHAR(3)      NULL,
    Guardian_Name               VARCHAR(100)    NULL,
    Guardian_Relationship       VARCHAR(20)     NULL,
    Registration_Date           DATE            NOT NULL,
    Last_Updated                DATE            NULL,
    Status                      VARCHAR(15)     NOT NULL
);


-- ============================================================
-- 16. GUARANTOR DATA
-- ============================================================
CREATE TABLE dbo.Guarantor_Data (
    Guarantor_ID                VARCHAR(10)     NOT NULL,
    Loan_ID                     VARCHAR(10)     NOT NULL,
    Guarantor_Name              VARCHAR(100)    NOT NULL,
    Relationship_With_Borrower  VARCHAR(20)     NULL,
    Date_of_Birth               DATE            NULL,
    PAN_Number                  VARCHAR(10)     NULL,
    Aadhaar_Number              VARCHAR(14)     NULL,
    Mobile_Number               VARCHAR(16)     NULL,
    Email                       VARCHAR(100)    NULL,
    Address                     VARCHAR(200)    NULL,
    City                        VARCHAR(20)     NULL,
    Occupation                  VARCHAR(50)     NULL,
    Employer_Name               VARCHAR(100)    NULL,
    Annual_Income               INT             NULL,
    Net_Worth                   BIGINT          NULL,
    Own_Property                VARCHAR(3)      NULL,
    Guarantee_Amount            BIGINT          NULL,
    Verification_Status         VARCHAR(10)     NULL,
    Added_Date                  DATE            NOT NULL,
    Status                      VARCHAR(10)     NOT NULL
);


-- ============================================================
-- 17. INTEREST & CHARGES LEDGER
-- ============================================================
CREATE TABLE dbo.Interest_Charges (
    Ledger_Entry_ID             VARCHAR(13)     NOT NULL,
    Customer_ID                 VARCHAR(11)     NOT NULL,
    Reference_Type              VARCHAR(10)     NOT NULL,
    Reference_ID                VARCHAR(16)     NOT NULL,
    Entry_Category              VARCHAR(20)     NOT NULL,
    Entry_Type                  VARCHAR(30)     NOT NULL,
    Amount                      DECIMAL(12,2)   NOT NULL,
    Credit_Debit                VARCHAR(6)      NOT NULL,
    Transaction_Date            DATE            NOT NULL,
    Value_Date                  DATE            NULL,
    Financial_Year              VARCHAR(10)     NULL,
    Quarter                     VARCHAR(2)      NULL,
    Narration                   VARCHAR(100)    NULL,
    GST_Amount                  DECIMAL(10,2)   NULL,
    Net_Amount                  DECIMAL(12,2)   NULL,
    Reversed                    VARCHAR(3)      NULL,
    Reversal_Reason             VARCHAR(20)     NULL
);


-- ============================================================
-- 18. DOCUMENT MASTER
-- ============================================================
CREATE TABLE dbo.Document_Master (
    Document_ID                 VARCHAR(13)     NOT NULL,
    Reference_Type              VARCHAR(10)     NOT NULL,
    Reference_ID                VARCHAR(16)     NOT NULL,
    Document_Category           VARCHAR(25)     NOT NULL,
    Document_Type               VARCHAR(30)     NOT NULL,
    Document_Number             VARCHAR(10)     NULL,
    Issue_Date                  DATE            NULL,
    Expiry_Date                 DATE            NULL,
    Issuing_Authority           VARCHAR(30)     NULL,
    Upload_Date                 DATE            NOT NULL,
    File_Name                   VARCHAR(100)    NULL,
    File_Size_KB                INT             NULL,
    Verified_By                 VARCHAR(8)      NULL,
    Verification_Date           DATE            NULL,
    Verification_Status         VARCHAR(10)     NULL,
    Rejection_Reason            VARCHAR(30)     NULL,
    Is_Original_Collected       VARCHAR(3)      NULL,
    Status                      VARCHAR(15)     NOT NULL
);


-- ============================================================
-- 19. LOCKER DATA
-- ============================================================
CREATE TABLE dbo.Locker_Data (
    Locker_Number               VARCHAR(10)     NOT NULL,
    Customer_ID                 VARCHAR(11)     NOT NULL,
    Locker_Size                 VARCHAR(15)     NOT NULL,
    Annual_Rent                 INT             NOT NULL,
    Security_Deposit            INT             NULL,
    Allotment_Date              DATE            NOT NULL,
    Rent_Due_Date               DATE            NULL,
    Last_Rent_Paid_Date         DATE            NULL,
    Rent_Status                 VARCHAR(10)     NULL,
    Linked_Account              VARCHAR(16)     NULL,
    Nomination_Registered       VARCHAR(3)      NULL,
    Key_Holder_1                VARCHAR(100)    NULL,
    Key_Holder_2                VARCHAR(100)    NULL,
    Last_Access_Date            DATE            NULL,
    Total_Accesses              INT             NULL,
    Access_Mode                 VARCHAR(15)     NULL,
    Break_Open_Flag             VARCHAR(3)      NULL,
    Status                      VARCHAR(15)     NOT NULL
);


-- ============================================================
-- 20. ACCOUNT CLOSURES
-- ============================================================
CREATE TABLE dbo.Account_Closures (
    Closure_Request_ID          VARCHAR(11)     NOT NULL,
    Account_Number              VARCHAR(16)     NOT NULL,
    Customer_ID                 VARCHAR(11)     NOT NULL,
    Account_Type                VARCHAR(10)     NULL,
    Request_Date                DATE            NOT NULL,
    Closure_Reason              VARCHAR(30)     NULL,
    Final_Balance               BIGINT          NULL,
    Interest_Payable            DECIMAL(10,2)   NULL,
    Charges_Applicable          INT             NULL,
    Net_Payable                 DECIMAL(12,2)   NULL,
    Payment_Mode                VARCHAR(30)     NULL,
    Transfer_Account            VARCHAR(16)     NULL,
    Approved_By                 VARCHAR(8)      NULL,
    Approval_Date               DATE            NULL,
    Closure_Date                DATE            NULL,
    Rejection_Reason            VARCHAR(40)     NULL,
    Status                      VARCHAR(15)     NOT NULL
);


-- ============================================================
-- 21. RISK & FRAUD DATA
-- ============================================================
CREATE TABLE dbo.Risk_Fraud_Data (
    Alert_ID                    VARCHAR(10)     NOT NULL,
    Customer_ID                 VARCHAR(11)     NOT NULL,
    Account_Number              VARCHAR(16)     NOT NULL,
    Risk_Score                  INT             NOT NULL,
    Alert_Type                  VARCHAR(15)     NOT NULL,
    Triggered_Rule              VARCHAR(50)     NULL,
    Alert_Date                  DATETIME2       NOT NULL,
    Alert_Status                VARCHAR(15)     NOT NULL,
    Investigation_Notes         VARCHAR(200)    NULL,
    Freeze_Flag                 VARCHAR(3)      NULL,
    Freeze_Date                 DATE            NULL,
    Suspicious_Transaction_ID   VARCHAR(13)     NULL
);


-- ============================================================
-- 22. DIGITAL BANKING
-- ============================================================
CREATE TABLE dbo.Digital_Banking (
    Login_ID                    VARCHAR(11)     NOT NULL,
    Customer_ID                 VARCHAR(11)     NOT NULL,
    Last_Login_Date             DATETIME2       NULL,
    Device_Type                 VARCHAR(10)     NULL,
    OS_Version                  VARCHAR(20)     NULL,
    App_Version                 VARCHAR(10)     NULL,
    Failed_Login_Attempts       INT             NULL,
    Two_Factor_Enabled_Flag     VARCHAR(3)      NULL,
    Session_Duration            INT             NULL
);


-- ============================================================
-- 23. COMPLIANCE & AUDIT
-- ============================================================
CREATE TABLE dbo.Compliance_Audit (
    Audit_ID                    VARCHAR(11)     NOT NULL,
    Entity_Type                 VARCHAR(15)     NOT NULL,
    Entity_ID                   VARCHAR(16)     NOT NULL,
    Action_Performed            VARCHAR(30)     NOT NULL,
    Action_By                   VARCHAR(8)      NOT NULL,
    Action_Timestamp            DATETIME2       NOT NULL,
    Old_Value                   VARCHAR(50)     NULL,
    New_Value                   VARCHAR(50)     NULL,
    Regulatory_Report_Flag      VARCHAR(3)      NULL,
    Report_Date                 DATE            NULL
);


-- ============================================================
-- 24. SERVICE & OPERATIONS
-- ============================================================
CREATE TABLE dbo.Service_Operations (
    Ticket_ID                       VARCHAR(11)     NOT NULL,
    Customer_ID                     VARCHAR(11)     NOT NULL,
    Issue_Type                      VARCHAR(30)     NOT NULL,
    Channel                         VARCHAR(15)     NOT NULL,
    Priority                        VARCHAR(10)     NOT NULL,
    Status                          VARCHAR(15)     NOT NULL,
    Created_Date                    DATETIME2       NOT NULL,
    Resolved_Date                   DATETIME2       NULL,
    Assigned_To                     VARCHAR(8)      NOT NULL,
    SLA_Breach_Flag                 VARCHAR(3)      NULL,
    Is_Complaint                    VARCHAR(3)      NULL,
    Complaint_Category              VARCHAR(35)     NULL,
    Resolution_Satisfaction_Score   INT             NULL
);


-- ============================================================
-- LOGICAL RELATIONSHIPS REFERENCE (for JOINs)
-- ============================================================
-- Fabric Warehouse does not enforce FK constraints. Below are
-- the logical relationships to use in your JOINs and reports:
--
-- Employee_Data.Branch_Code             -> Branch_Data.Branch_Code
-- Branch_Data.Branch_Manager_ID         -> Employee_Data.Employee_ID
-- Customer_Master.Relationship_Manager_ID -> Employee_Data.Employee_ID
-- Account_Data.Customer_ID              -> Customer_Master.Customer_ID
-- Account_Data.Branch_Code              -> Branch_Data.Branch_Code
-- Transaction_Data.Account_Number       -> Account_Data.Account_Number
-- Transaction_Data.Customer_ID          -> Customer_Master.Customer_ID
-- Loan_Data.Customer_ID                 -> Customer_Master.Customer_ID
-- Loan_Transactions.Loan_ID             -> Loan_Data.Loan_ID
-- Loan_Transactions.Customer_ID         -> Customer_Master.Customer_ID
-- Loan_Transactions.Linked_Account_Number -> Account_Data.Account_Number
-- Fixed_Deposits.Customer_ID            -> Customer_Master.Customer_ID
-- Fixed_Deposits.Linked_Account         -> Account_Data.Account_Number
-- Credit_Card_Data.Customer_ID          -> Customer_Master.Customer_ID
-- Debit_Card_Data.Account_Number        -> Account_Data.Account_Number
-- Debit_Card_Data.Customer_ID           -> Customer_Master.Customer_ID
-- Cheque_Data.Account_Number            -> Account_Data.Account_Number
-- Cheque_Data.Customer_ID               -> Customer_Master.Customer_ID
-- Cheque_Data.Linked_Transaction_ID     -> Transaction_Data.Transaction_ID
-- Remittance_Data.Customer_ID           -> Customer_Master.Customer_ID
-- Remittance_Data.Sender_Account_Number -> Account_Data.Account_Number
-- Standing_Instructions.Account_Number  -> Account_Data.Account_Number
-- Standing_Instructions.Customer_ID     -> Customer_Master.Customer_ID
-- Beneficiary_Master.Customer_ID        -> Customer_Master.Customer_ID
-- Nominee_Data.Customer_ID              -> Customer_Master.Customer_ID
-- Guarantor_Data.Loan_ID                -> Loan_Data.Loan_ID
-- Interest_Charges.Customer_ID          -> Customer_Master.Customer_ID
-- Document_Master.Verified_By           -> Employee_Data.Employee_ID
-- Locker_Data.Customer_ID               -> Customer_Master.Customer_ID
-- Account_Closures.Account_Number       -> Account_Data.Account_Number
-- Account_Closures.Customer_ID          -> Customer_Master.Customer_ID
-- Account_Closures.Approved_By          -> Employee_Data.Employee_ID
-- Risk_Fraud_Data.Customer_ID           -> Customer_Master.Customer_ID
-- Risk_Fraud_Data.Account_Number        -> Account_Data.Account_Number
-- Risk_Fraud_Data.Suspicious_Transaction_ID -> Transaction_Data.Transaction_ID
-- Digital_Banking.Customer_ID           -> Customer_Master.Customer_ID
-- Compliance_Audit.Action_By            -> Employee_Data.Employee_ID
-- Service_Operations.Customer_ID        -> Customer_Master.Customer_ID
-- Service_Operations.Assigned_To        -> Employee_Data.Employee_ID
-- ============================================================
