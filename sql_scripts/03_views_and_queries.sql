-- ============================================================
-- ABC BANK - VIEWS & ANALYTICAL QUERIES (Microsoft Fabric)
-- Single Branch: Mumbai Main Branch (BR0001)
-- IFSC: ABCB0000001
-- ============================================================
-- Platform: Microsoft Fabric Warehouse
-- ============================================================
-- NOTE: Fabric Warehouse supports:
--   - CREATE VIEW / DROP VIEW IF EXISTS
--   - Most aggregate and window functions
--   - CAST, CONVERT, DATEDIFF, GETDATE, COALESCE, CASE
-- Fabric does NOT support: FORMAT(), CREATE OR ALTER VIEW
-- ============================================================


-- ============================================================
-- VIEW 1: CUSTOMER 360 - Complete Customer Profile
-- ============================================================
DROP VIEW IF EXISTS dbo.vw_Customer_360;

CREATE VIEW dbo.vw_Customer_360 AS
SELECT
    c.Customer_ID,
    c.Full_Name,
    c.Age,
    c.Gender,
    c.City,
    c.State,
    c.Occupation,
    c.Annual_Income,
    c.Customer_Segment,
    c.Risk_Profile,
    c.Customer_Onboarding_Date,
    c.Tenure_Years,
    c.Education_Description,
    c.Experience_Years,
    c.Family_Size,
    c.Exited,
    c.Satisfaction_Score,
    c.Securities_Account,
    c.Personal_Loan_Campaign_Accepted,

    -- Account Summary
    COUNT(DISTINCT a.Account_Number)        AS Total_Accounts,
    SUM(CASE WHEN a.Account_Status = 'Active' THEN 1 ELSE 0 END) AS Active_Accounts,
    COALESCE(SUM(a.Current_Balance), 0)     AS Total_Balance,
    COALESCE(AVG(a.Current_Balance), 0)     AS Avg_Account_Balance,

    -- Loan Summary
    COUNT(DISTINCT l.Loan_ID)               AS Total_Loans,
    COALESCE(SUM(l.Loan_Amount), 0)         AS Total_Loan_Amount,
    COALESCE(SUM(l.Total_Outstanding), 0)   AS Total_Loan_Outstanding,

    -- Credit Card Summary
    COUNT(DISTINCT cc.Card_Number)          AS Total_Credit_Cards,
    COALESCE(SUM(cc.Credit_Limit), 0)       AS Total_Credit_Limit,
    COALESCE(SUM(cc.Outstanding_Balance), 0) AS Total_CC_Outstanding,
    COALESCE(AVG(cc.Avg_Monthly_Spending), 0) AS Avg_CC_Monthly_Spending,

    -- Fixed Deposit Summary
    COUNT(DISTINCT fd.FD_Number)            AS Total_FDs,
    COALESCE(SUM(fd.Principal_Amount), 0)   AS Total_FD_Amount,

    -- Digital Banking
    MAX(db.Last_Login_Date)                 AS Last_Digital_Login,
    MAX(db.Device_Type)                     AS Last_Device_Type,

    -- Service Tickets
    COUNT(DISTINCT so.Ticket_ID)            AS Total_Service_Tickets,
    SUM(CASE WHEN so.Is_Complaint = 'Yes' THEN 1 ELSE 0 END) AS Total_Complaints,

    -- Locker
    COUNT(DISTINCT lk.Locker_Number)        AS Total_Lockers

FROM dbo.Customer_Master c
LEFT JOIN dbo.Account_Data a        ON c.Customer_ID = a.Customer_ID
LEFT JOIN dbo.Loan_Data l           ON c.Customer_ID = l.Customer_ID
LEFT JOIN dbo.Credit_Card_Data cc   ON c.Customer_ID = cc.Customer_ID
LEFT JOIN dbo.Fixed_Deposits fd     ON c.Customer_ID = fd.Customer_ID
LEFT JOIN dbo.Digital_Banking db    ON c.Customer_ID = db.Customer_ID
LEFT JOIN dbo.Service_Operations so ON c.Customer_ID = so.Customer_ID
LEFT JOIN dbo.Locker_Data lk       ON c.Customer_ID = lk.Customer_ID
GROUP BY
    c.Customer_ID, c.Full_Name, c.Age, c.Gender, c.City, c.State,
    c.Occupation, c.Annual_Income, c.Customer_Segment, c.Risk_Profile,
    c.Customer_Onboarding_Date, c.Tenure_Years, c.Education_Description,
    c.Experience_Years, c.Family_Size, c.Exited, c.Satisfaction_Score,
    c.Securities_Account, c.Personal_Loan_Campaign_Accepted;


-- ============================================================
-- VIEW 2: CHURN ANALYSIS - ML Feature Set
-- ============================================================
DROP VIEW IF EXISTS dbo.vw_Churn_Analysis;

CREATE VIEW dbo.vw_Churn_Analysis AS
SELECT
    c.Customer_ID,
    c.Full_Name,
    c.Age,
    c.Gender,
    c.City,
    c.Annual_Income,
    c.Customer_Segment,
    c.Tenure_Years,
    c.Education_Level,
    c.Education_Description,
    c.Family_Size,
    c.Experience_Years,
    c.Securities_Account,
    c.Exited,
    c.Satisfaction_Score,

    -- Account metrics
    COUNT(DISTINCT a.Account_Number)        AS Num_Of_Products,
    COALESCE(SUM(a.Current_Balance), 0)     AS Total_Balance,
    MAX(CASE WHEN a.NetBanking_Enabled = 'Yes' THEN 1 ELSE 0 END) AS Has_NetBanking,
    MAX(CASE WHEN a.Mobile_Banking_Enabled = 'Yes' THEN 1 ELSE 0 END) AS Has_Mobile_Banking,

    -- Credit card metrics
    COUNT(DISTINCT cc.Card_Number)          AS Num_Credit_Cards,
    COALESCE(SUM(cc.Outstanding_Balance), 0) AS CC_Outstanding,
    COALESCE(AVG(cc.Avg_Monthly_Spending), 0) AS Avg_Monthly_Spending,

    -- Transaction activity (last 365 days)
    COUNT(DISTINCT CASE
        WHEN t.Transaction_Date >= DATEADD(DAY, -365, GETDATE()) THEN t.Transaction_ID
    END) AS Transactions_Last_Year,

    -- Service complaints
    SUM(CASE WHEN so.Is_Complaint = 'Yes' THEN 1 ELSE 0 END) AS Complaint_Count,
    AVG(so.Resolution_Satisfaction_Score) AS Avg_Resolution_Score,

    -- Digital engagement
    MAX(db.Last_Login_Date) AS Last_Login,
    DATEDIFF(DAY, MAX(db.Last_Login_Date), GETDATE()) AS Days_Since_Last_Login

FROM dbo.Customer_Master c
LEFT JOIN dbo.Account_Data a        ON c.Customer_ID = a.Customer_ID
LEFT JOIN dbo.Credit_Card_Data cc   ON c.Customer_ID = cc.Customer_ID
LEFT JOIN dbo.Transaction_Data t    ON c.Customer_ID = t.Customer_ID
LEFT JOIN dbo.Service_Operations so ON c.Customer_ID = so.Customer_ID
LEFT JOIN dbo.Digital_Banking db    ON c.Customer_ID = db.Customer_ID
GROUP BY
    c.Customer_ID, c.Full_Name, c.Age, c.Gender, c.City, c.Annual_Income,
    c.Customer_Segment, c.Tenure_Years, c.Education_Level,
    c.Education_Description, c.Family_Size, c.Experience_Years,
    c.Securities_Account, c.Exited, c.Satisfaction_Score;


-- ============================================================
-- VIEW 3: LOAN CAMPAIGN CROSS-SELL - ML Feature Set
-- ============================================================
DROP VIEW IF EXISTS dbo.vw_Loan_Campaign;

CREATE VIEW dbo.vw_Loan_Campaign AS
SELECT
    c.Customer_ID,
    c.Full_Name,
    c.Age,
    c.Gender,
    c.Annual_Income,
    c.Experience_Years,
    c.Education_Level,
    c.Education_Description,
    c.Family_Size,
    c.Securities_Account,
    c.Personal_Loan_Campaign_Accepted,

    -- Account metrics
    COALESCE(AVG(a.Current_Balance), 0)     AS Avg_Balance,
    COUNT(DISTINCT a.Account_Number)        AS Num_Accounts,
    MAX(CASE WHEN a.Account_Type = 'Savings' THEN a.Current_Balance ELSE 0 END)  AS Max_Savings_Balance,

    -- Credit card utilisation
    COALESCE(AVG(cc.Avg_Monthly_Spending), 0)   AS Avg_CC_Spending,
    COALESCE(SUM(cc.Credit_Limit), 0)           AS Total_Credit_Limit,
    CASE
        WHEN COALESCE(SUM(cc.Credit_Limit), 0) > 0
        THEN CAST(COALESCE(SUM(cc.Outstanding_Balance), 0) AS DECIMAL(12,2))
             / CAST(SUM(cc.Credit_Limit) AS DECIMAL(12,2)) * 100
        ELSE 0
    END AS Credit_Utilization_Pct,

    -- Existing loan check
    COUNT(DISTINCT l.Loan_ID) AS Existing_Loans,
    COALESCE(SUM(l.Total_Outstanding), 0) AS Total_Loan_Outstanding,

    -- Fixed deposits (savings indicator)
    COALESCE(SUM(fd.Principal_Amount), 0) AS Total_FD_Amount,

    -- Digital engagement
    MAX(CASE WHEN db.Two_Factor_Enabled_Flag = 'Yes' THEN 1 ELSE 0 END) AS Is_Digitally_Active

FROM dbo.Customer_Master c
LEFT JOIN dbo.Account_Data a        ON c.Customer_ID = a.Customer_ID
LEFT JOIN dbo.Credit_Card_Data cc   ON c.Customer_ID = cc.Customer_ID
LEFT JOIN dbo.Loan_Data l           ON c.Customer_ID = l.Customer_ID
LEFT JOIN dbo.Fixed_Deposits fd     ON c.Customer_ID = fd.Customer_ID
LEFT JOIN dbo.Digital_Banking db    ON c.Customer_ID = db.Customer_ID
GROUP BY
    c.Customer_ID, c.Full_Name, c.Age, c.Gender, c.Annual_Income,
    c.Experience_Years, c.Education_Level, c.Education_Description,
    c.Family_Size, c.Securities_Account, c.Personal_Loan_Campaign_Accepted;


-- ============================================================
-- VIEW 4: LOAN PORTFOLIO OVERVIEW
-- ============================================================
DROP VIEW IF EXISTS dbo.vw_Loan_Portfolio;

CREATE VIEW dbo.vw_Loan_Portfolio AS
SELECT
    l.Loan_ID,
    c.Customer_ID,
    c.Full_Name,
    c.City,
    c.Annual_Income,
    c.Customer_Segment,
    l.Loan_Type,
    l.Loan_Amount,
    l.Disbursed_Amount,
    l.Interest_Rate,
    l.Tenure_Months,
    l.EMI_Amount,
    l.EMIs_Paid,
    l.EMIs_Remaining,
    l.Outstanding_Principal,
    l.Total_Outstanding,
    l.Loan_Status,
    l.Days_Past_Due,
    l.DPD_Bucket,
    l.Disbursement_Date,
    l.Maturity_Date,
    l.Collateral_Type,
    l.Collateral_Value,
    l.LTV_Ratio,
    l.Credit_Score_at_Sanction,
    l.Prepayment_Allowed_Flag,
    l.Restructured_Flag,
    l.Moratorium_Availed,
    l.Insurance_Linked,
    l.Loan_Purpose,

    -- Payment regularity
    CASE
        WHEN l.Days_Past_Due = 0 THEN 'Regular'
        WHEN l.Days_Past_Due BETWEEN 1 AND 30 THEN 'Minor Delay'
        WHEN l.Days_Past_Due BETWEEN 31 AND 90 THEN 'Moderate Delay'
        ELSE 'Severe Default'
    END AS Payment_Behaviour,

    -- NPA classification (RBI norms)
    CASE
        WHEN l.Days_Past_Due <= 90 THEN 'Standard'
        WHEN l.Days_Past_Due BETWEEN 91 AND 365 THEN 'Sub-Standard'
        WHEN l.Days_Past_Due BETWEEN 366 AND 1095 THEN 'Doubtful'
        ELSE 'Loss'
    END AS NPA_Classification

FROM dbo.Loan_Data l
INNER JOIN dbo.Customer_Master c ON l.Customer_ID = c.Customer_ID;


-- ============================================================
-- ANALYTICAL QUERIES
-- ============================================================

-- ============================================================
-- Q1: Customer Segment Distribution with AUM
-- ============================================================
SELECT
    c.Customer_Segment,
    COUNT(DISTINCT c.Customer_ID) AS Total_Customers,
    COALESCE(SUM(a.Current_Balance), 0) AS Total_AUM,
    COALESCE(AVG(a.Current_Balance), 0) AS Avg_Balance_Per_Customer,
    AVG(c.Age) AS Avg_Age,
    AVG(c.Annual_Income) AS Avg_Income
FROM dbo.Customer_Master c
LEFT JOIN dbo.Account_Data a ON c.Customer_ID = a.Customer_ID
GROUP BY c.Customer_Segment
ORDER BY Total_AUM DESC;


-- ============================================================
-- Q2: Monthly Transaction Trends
-- ============================================================
SELECT
    YEAR(t.Transaction_Date) AS Txn_Year,
    MONTH(t.Transaction_Date) AS Txn_Month,
    t.Channel,
    COUNT(*) AS Total_Transactions,
    SUM(t.Amount) AS Total_Amount,
    AVG(t.Amount) AS Avg_Transaction_Amount,
    SUM(CASE WHEN t.Transaction_Type = 'Credit' THEN t.Amount ELSE 0 END) AS Total_Credits,
    SUM(CASE WHEN t.Transaction_Type = 'Debit' THEN t.Amount ELSE 0 END) AS Total_Debits
FROM dbo.Transaction_Data t
GROUP BY YEAR(t.Transaction_Date), MONTH(t.Transaction_Date), t.Channel
ORDER BY Txn_Year, Txn_Month, t.Channel;


-- ============================================================
-- Q3: Loan Portfolio Quality (NPA Analysis)
-- ============================================================
SELECT
    l.Loan_Type,
    COUNT(*) AS Total_Loans,
    SUM(l.Loan_Amount) AS Total_Disbursed,
    SUM(l.Total_Outstanding) AS Total_Outstanding,
    SUM(CASE WHEN l.Days_Past_Due > 90 THEN l.Total_Outstanding ELSE 0 END) AS Gross_NPA,
    CASE
        WHEN SUM(l.Total_Outstanding) > 0
        THEN CAST(SUM(CASE WHEN l.Days_Past_Due > 90 THEN l.Total_Outstanding ELSE 0 END) AS DECIMAL(18,2))
             / CAST(SUM(l.Total_Outstanding) AS DECIMAL(18,2)) * 100
        ELSE 0
    END AS Gross_NPA_Pct,
    AVG(l.Interest_Rate) AS Avg_Interest_Rate,
    AVG(l.Credit_Score_at_Sanction) AS Avg_Credit_Score
FROM dbo.Loan_Data l
GROUP BY l.Loan_Type
ORDER BY Gross_NPA_Pct DESC;


-- ============================================================
-- Q4: DPD Bucket Distribution
-- ============================================================
SELECT
    l.DPD_Bucket,
    COUNT(*) AS Loan_Count,
    SUM(l.Total_Outstanding) AS Outstanding_Amount,
    AVG(l.EMI_Amount) AS Avg_EMI,
    AVG(l.Interest_Rate) AS Avg_Rate
FROM dbo.Loan_Data l
WHERE l.Loan_Status = 'Active'
GROUP BY l.DPD_Bucket
ORDER BY l.DPD_Bucket;


-- ============================================================
-- Q5: Credit Card Portfolio Analysis
-- ============================================================
SELECT
    cc.Card_Type,
    COUNT(*) AS Total_Cards,
    SUM(cc.Credit_Limit) AS Total_Credit_Limit,
    SUM(cc.Outstanding_Balance) AS Total_Outstanding,
    CASE
        WHEN SUM(cc.Credit_Limit) > 0
        THEN CAST(SUM(cc.Outstanding_Balance) AS DECIMAL(18,2))
             / CAST(SUM(cc.Credit_Limit) AS DECIMAL(18,2)) * 100
        ELSE 0
    END AS Utilization_Pct,
    AVG(cc.Avg_Monthly_Spending) AS Avg_Spending,
    SUM(cc.Reward_Points) AS Total_Reward_Points
FROM dbo.Credit_Card_Data cc
GROUP BY cc.Card_Type
ORDER BY Total_Cards DESC;


-- ============================================================
-- Q6: Churn Risk Summary
-- ============================================================
SELECT
    c.Exited,
    COUNT(*) AS Customer_Count,
    AVG(c.Age) AS Avg_Age,
    AVG(c.Annual_Income) AS Avg_Income,
    AVG(c.Tenure_Years) AS Avg_Tenure,
    AVG(c.Satisfaction_Score) AS Avg_Satisfaction,
    AVG(c.Family_Size) AS Avg_Family_Size
FROM dbo.Customer_Master c
GROUP BY c.Exited;


-- ============================================================
-- Q7: Risk & Fraud Alerts Summary
-- ============================================================
SELECT
    rf.Alert_Type,
    rf.Alert_Status,
    COUNT(*) AS Alert_Count,
    AVG(rf.Risk_Score) AS Avg_Risk_Score,
    MIN(rf.Alert_Date) AS Earliest_Alert,
    MAX(rf.Alert_Date) AS Latest_Alert
FROM dbo.Risk_Fraud_Data rf
GROUP BY rf.Alert_Type, rf.Alert_Status
ORDER BY Alert_Count DESC;


-- ============================================================
-- Q8: Digital Banking Adoption
-- ============================================================
SELECT
    db.Device_Type,
    COUNT(*) AS User_Count,
    AVG(db.Session_Duration) AS Avg_Session_Minutes,
    AVG(db.Failed_Login_Attempts) AS Avg_Failed_Logins,
    SUM(CASE WHEN db.Two_Factor_Enabled_Flag = 'Yes' THEN 1 ELSE 0 END) AS Two_FA_Enabled,
    CAST(SUM(CASE WHEN db.Two_Factor_Enabled_Flag = 'Yes' THEN 1 ELSE 0 END) AS DECIMAL(10,2))
        / CAST(COUNT(*) AS DECIMAL(10,2)) * 100 AS Two_FA_Adoption_Pct
FROM dbo.Digital_Banking db
GROUP BY db.Device_Type
ORDER BY User_Count DESC;


-- ============================================================
-- Q9: Service Operations & SLA Analysis
-- ============================================================
SELECT
    so.Issue_Type,
    so.Priority,
    COUNT(*) AS Total_Tickets,
    SUM(CASE WHEN so.Status = 'Resolved' THEN 1 ELSE 0 END) AS Resolved,
    SUM(CASE WHEN so.SLA_Breach_Flag = 'Yes' THEN 1 ELSE 0 END) AS SLA_Breaches,
    CASE
        WHEN COUNT(*) > 0
        THEN CAST(SUM(CASE WHEN so.SLA_Breach_Flag = 'Yes' THEN 1 ELSE 0 END) AS DECIMAL(10,2))
             / CAST(COUNT(*) AS DECIMAL(10,2)) * 100
        ELSE 0
    END AS SLA_Breach_Pct,
    SUM(CASE WHEN so.Is_Complaint = 'Yes' THEN 1 ELSE 0 END) AS Complaints,
    AVG(so.Resolution_Satisfaction_Score) AS Avg_Resolution_Score
FROM dbo.Service_Operations so
GROUP BY so.Issue_Type, so.Priority
ORDER BY Total_Tickets DESC;


-- ============================================================
-- Q10: Fixed Deposit Maturity Pipeline
-- ============================================================
SELECT
    fd.FD_Type,
    fd.Status,
    COUNT(*) AS FD_Count,
    SUM(fd.Principal_Amount) AS Total_Principal,
    AVG(fd.Interest_Rate) AS Avg_Rate,
    AVG(fd.Tenure_Days) AS Avg_Tenure_Days,
    SUM(CASE WHEN fd.Auto_Renewal = 'Yes' THEN 1 ELSE 0 END) AS Auto_Renewal_Count,
    SUM(CASE WHEN fd.Premature_Withdrawal = 'Yes' THEN 1 ELSE 0 END) AS Premature_Withdrawals
FROM dbo.Fixed_Deposits fd
GROUP BY fd.FD_Type, fd.Status
ORDER BY Total_Principal DESC;


-- ============================================================
-- Q11: Cheque Bounce Analysis
-- ============================================================
SELECT
    cd.Cheque_Status,
    COUNT(*) AS Cheque_Count,
    SUM(cd.Amount) AS Total_Amount,
    AVG(cd.Amount) AS Avg_Amount
FROM dbo.Cheque_Data cd
GROUP BY cd.Cheque_Status
ORDER BY Cheque_Count DESC;

-- Top bounce reasons
SELECT TOP 10
    cd.Bounce_Reason,
    COUNT(*) AS Bounce_Count,
    SUM(cd.Amount) AS Total_Bounce_Amount
FROM dbo.Cheque_Data cd
WHERE cd.Cheque_Status = 'Bounced'
  AND cd.Bounce_Reason IS NOT NULL
GROUP BY cd.Bounce_Reason
ORDER BY Bounce_Count DESC;


-- ============================================================
-- Q12: Top 20 Customers by Total Relationship Value
-- ============================================================
SELECT TOP 20
    c.Customer_ID,
    c.Full_Name,
    c.Customer_Segment,
    c.Annual_Income,
    COALESCE(acct.Total_Balance, 0)     AS Account_Balance,
    COALESCE(fd_agg.Total_FD, 0)        AS FD_Amount,
    COALESCE(loan_agg.Total_Loan, 0)    AS Loan_Outstanding,
    COALESCE(acct.Total_Balance, 0)
        + COALESCE(fd_agg.Total_FD, 0)
        + COALESCE(loan_agg.Total_Loan, 0) AS Total_Relationship_Value
FROM dbo.Customer_Master c
LEFT JOIN (
    SELECT Customer_ID, SUM(Current_Balance) AS Total_Balance
    FROM dbo.Account_Data
    GROUP BY Customer_ID
) acct ON c.Customer_ID = acct.Customer_ID
LEFT JOIN (
    SELECT Customer_ID, SUM(Principal_Amount) AS Total_FD
    FROM dbo.Fixed_Deposits
    GROUP BY Customer_ID
) fd_agg ON c.Customer_ID = fd_agg.Customer_ID
LEFT JOIN (
    SELECT Customer_ID, SUM(Total_Outstanding) AS Total_Loan
    FROM dbo.Loan_Data
    GROUP BY Customer_ID
) loan_agg ON c.Customer_ID = loan_agg.Customer_ID
ORDER BY Total_Relationship_Value DESC;
