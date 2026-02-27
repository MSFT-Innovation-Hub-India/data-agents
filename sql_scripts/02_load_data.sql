-- ============================================================
-- ABC BANK - DATA LOADING (Microsoft Fabric Warehouse)
-- ============================================================
-- Platform: Microsoft Fabric Warehouse
-- ============================================================
-- HOW TO LOAD DATA IN FABRIC:
--
-- Microsoft Fabric Warehouse does NOT support BULK INSERT.
-- You have 3 options to load data from the CSV files:
--
--   OPTION A: Upload CSVs to OneLake → use COPY INTO (below)
--   OPTION B: Use Fabric Data Pipeline (GUI-based, no SQL needed)
--   OPTION C: Use Fabric Notebook with PySpark (most flexible)
--
-- This script provides COPY INTO statements for Option A.
-- ============================================================

-- ============================================================
-- OPTION A: COPY INTO from OneLake / ADLS
-- ============================================================
-- PREREQUISITE: Upload all 24 CSV files to your Lakehouse Files
-- section or an Azure Data Lake Storage (ADLS) Gen2 container.
--
-- Update the @base_path below to match your actual OneLake path.
-- Typical OneLake path format:
--   https://<workspace>.dfs.fabric.microsoft.com/<lakehouse>.Lakehouse/Files/csv_data/
--
-- If using ADLS Gen2:
--   https://<storage_account>.dfs.core.windows.net/<container>/csv_data/
-- ============================================================


-- -----------------------------------------------------------
-- IMPORTANT: Replace this path with your actual OneLake path
-- where you uploaded the CSV files.
-- -----------------------------------------------------------
-- Example: https://onelake.dfs.fabric.microsoft.com/<workspace-id>/<lakehouse-id>/Files/csv_data/


-- ============================================================
-- 1. Branch_Data
-- ============================================================
COPY INTO dbo.Branch_Data
FROM 'https://<YOUR_ONELAKE_PATH>/csv_data/Branch_Data.csv'
WITH (
    FILE_TYPE = 'CSV',
    FIRSTROW = 2,
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIELDQUOTE = '"',
    ENCODING = 'UTF8'
);


-- ============================================================
-- 2. Employee_Data
-- ============================================================
COPY INTO dbo.Employee_Data
FROM 'https://<YOUR_ONELAKE_PATH>/csv_data/Employee_Data.csv'
WITH (
    FILE_TYPE = 'CSV',
    FIRSTROW = 2,
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIELDQUOTE = '"',
    ENCODING = 'UTF8'
);


-- ============================================================
-- 3. Customer_Master
-- ============================================================
COPY INTO dbo.Customer_Master
FROM 'https://<YOUR_ONELAKE_PATH>/csv_data/Customer_Master.csv'
WITH (
    FILE_TYPE = 'CSV',
    FIRSTROW = 2,
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIELDQUOTE = '"',
    ENCODING = 'UTF8'
);


-- ============================================================
-- 4. Account_Data
-- ============================================================
COPY INTO dbo.Account_Data
FROM 'https://<YOUR_ONELAKE_PATH>/csv_data/Account_Data.csv'
WITH (
    FILE_TYPE = 'CSV',
    FIRSTROW = 2,
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIELDQUOTE = '"',
    ENCODING = 'UTF8'
);


-- ============================================================
-- 5. Transaction_Data
-- ============================================================
COPY INTO dbo.Transaction_Data
FROM 'https://<YOUR_ONELAKE_PATH>/csv_data/Transaction_Data.csv'
WITH (
    FILE_TYPE = 'CSV',
    FIRSTROW = 2,
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIELDQUOTE = '"',
    ENCODING = 'UTF8'
);


-- ============================================================
-- 6. Loan_Data
-- ============================================================
COPY INTO dbo.Loan_Data
FROM 'https://<YOUR_ONELAKE_PATH>/csv_data/Loan_Data.csv'
WITH (
    FILE_TYPE = 'CSV',
    FIRSTROW = 2,
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIELDQUOTE = '"',
    ENCODING = 'UTF8'
);


-- ============================================================
-- 7. Loan_Transactions
-- ============================================================
COPY INTO dbo.Loan_Transactions
FROM 'https://<YOUR_ONELAKE_PATH>/csv_data/Loan_Transactions.csv'
WITH (
    FILE_TYPE = 'CSV',
    FIRSTROW = 2,
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIELDQUOTE = '"',
    ENCODING = 'UTF8'
);


-- ============================================================
-- 8. Fixed_Deposits
-- ============================================================
COPY INTO dbo.Fixed_Deposits
FROM 'https://<YOUR_ONELAKE_PATH>/csv_data/Fixed_Deposits.csv'
WITH (
    FILE_TYPE = 'CSV',
    FIRSTROW = 2,
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIELDQUOTE = '"',
    ENCODING = 'UTF8'
);


-- ============================================================
-- 9. Credit_Card_Data
-- ============================================================
COPY INTO dbo.Credit_Card_Data
FROM 'https://<YOUR_ONELAKE_PATH>/csv_data/Credit_Card_Data.csv'
WITH (
    FILE_TYPE = 'CSV',
    FIRSTROW = 2,
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIELDQUOTE = '"',
    ENCODING = 'UTF8'
);


-- ============================================================
-- 10. Debit_Card_Data
-- ============================================================
COPY INTO dbo.Debit_Card_Data
FROM 'https://<YOUR_ONELAKE_PATH>/csv_data/Debit_Card_Data.csv'
WITH (
    FILE_TYPE = 'CSV',
    FIRSTROW = 2,
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIELDQUOTE = '"',
    ENCODING = 'UTF8'
);


-- ============================================================
-- 11. Cheque_Data
-- ============================================================
COPY INTO dbo.Cheque_Data
FROM 'https://<YOUR_ONELAKE_PATH>/csv_data/Cheque_Data.csv'
WITH (
    FILE_TYPE = 'CSV',
    FIRSTROW = 2,
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIELDQUOTE = '"',
    ENCODING = 'UTF8'
);


-- ============================================================
-- 12. Remittance_Data
-- ============================================================
COPY INTO dbo.Remittance_Data
FROM 'https://<YOUR_ONELAKE_PATH>/csv_data/Remittance_Data.csv'
WITH (
    FILE_TYPE = 'CSV',
    FIRSTROW = 2,
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIELDQUOTE = '"',
    ENCODING = 'UTF8'
);


-- ============================================================
-- 13. Standing_Instructions
-- ============================================================
COPY INTO dbo.Standing_Instructions
FROM 'https://<YOUR_ONELAKE_PATH>/csv_data/Standing_Instructions.csv'
WITH (
    FILE_TYPE = 'CSV',
    FIRSTROW = 2,
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIELDQUOTE = '"',
    ENCODING = 'UTF8'
);


-- ============================================================
-- 14. Beneficiary_Master
-- ============================================================
COPY INTO dbo.Beneficiary_Master
FROM 'https://<YOUR_ONELAKE_PATH>/csv_data/Beneficiary_Master.csv'
WITH (
    FILE_TYPE = 'CSV',
    FIRSTROW = 2,
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIELDQUOTE = '"',
    ENCODING = 'UTF8'
);


-- ============================================================
-- 15. Nominee_Data
-- ============================================================
COPY INTO dbo.Nominee_Data
FROM 'https://<YOUR_ONELAKE_PATH>/csv_data/Nominee_Data.csv'
WITH (
    FILE_TYPE = 'CSV',
    FIRSTROW = 2,
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIELDQUOTE = '"',
    ENCODING = 'UTF8'
);


-- ============================================================
-- 16. Guarantor_Data
-- ============================================================
COPY INTO dbo.Guarantor_Data
FROM 'https://<YOUR_ONELAKE_PATH>/csv_data/Guarantor_Data.csv'
WITH (
    FILE_TYPE = 'CSV',
    FIRSTROW = 2,
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIELDQUOTE = '"',
    ENCODING = 'UTF8'
);


-- ============================================================
-- 17. Interest_Charges
-- ============================================================
COPY INTO dbo.Interest_Charges
FROM 'https://<YOUR_ONELAKE_PATH>/csv_data/Interest_Charges.csv'
WITH (
    FILE_TYPE = 'CSV',
    FIRSTROW = 2,
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIELDQUOTE = '"',
    ENCODING = 'UTF8'
);


-- ============================================================
-- 18. Document_Master
-- ============================================================
COPY INTO dbo.Document_Master
FROM 'https://<YOUR_ONELAKE_PATH>/csv_data/Document_Master.csv'
WITH (
    FILE_TYPE = 'CSV',
    FIRSTROW = 2,
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIELDQUOTE = '"',
    ENCODING = 'UTF8'
);


-- ============================================================
-- 19. Locker_Data
-- ============================================================
COPY INTO dbo.Locker_Data
FROM 'https://<YOUR_ONELAKE_PATH>/csv_data/Locker_Data.csv'
WITH (
    FILE_TYPE = 'CSV',
    FIRSTROW = 2,
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIELDQUOTE = '"',
    ENCODING = 'UTF8'
);


-- ============================================================
-- 20. Account_Closures
-- ============================================================
COPY INTO dbo.Account_Closures
FROM 'https://<YOUR_ONELAKE_PATH>/csv_data/Account_Closures.csv'
WITH (
    FILE_TYPE = 'CSV',
    FIRSTROW = 2,
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIELDQUOTE = '"',
    ENCODING = 'UTF8'
);


-- ============================================================
-- 21. Risk_Fraud_Data
-- ============================================================
COPY INTO dbo.Risk_Fraud_Data
FROM 'https://<YOUR_ONELAKE_PATH>/csv_data/Risk_Fraud_Data.csv'
WITH (
    FILE_TYPE = 'CSV',
    FIRSTROW = 2,
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIELDQUOTE = '"',
    ENCODING = 'UTF8'
);


-- ============================================================
-- 22. Digital_Banking
-- ============================================================
COPY INTO dbo.Digital_Banking
FROM 'https://<YOUR_ONELAKE_PATH>/csv_data/Digital_Banking.csv'
WITH (
    FILE_TYPE = 'CSV',
    FIRSTROW = 2,
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIELDQUOTE = '"',
    ENCODING = 'UTF8'
);


-- ============================================================
-- 23. Compliance_Audit
-- ============================================================
COPY INTO dbo.Compliance_Audit
FROM 'https://<YOUR_ONELAKE_PATH>/csv_data/Compliance_Audit.csv'
WITH (
    FILE_TYPE = 'CSV',
    FIRSTROW = 2,
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIELDQUOTE = '"',
    ENCODING = 'UTF8'
);


-- ============================================================
-- 24. Service_Operations
-- ============================================================
COPY INTO dbo.Service_Operations
FROM 'https://<YOUR_ONELAKE_PATH>/csv_data/Service_Operations.csv'
WITH (
    FILE_TYPE = 'CSV',
    FIRSTROW = 2,
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\n',
    FIELDQUOTE = '"',
    ENCODING = 'UTF8'
);


-- ============================================================
-- VERIFICATION QUERIES (run after loading)
-- ============================================================
SELECT 'Branch_Data' AS Table_Name, COUNT(*) AS Row_Count FROM dbo.Branch_Data
UNION ALL SELECT 'Employee_Data', COUNT(*) FROM dbo.Employee_Data
UNION ALL SELECT 'Customer_Master', COUNT(*) FROM dbo.Customer_Master
UNION ALL SELECT 'Account_Data', COUNT(*) FROM dbo.Account_Data
UNION ALL SELECT 'Transaction_Data', COUNT(*) FROM dbo.Transaction_Data
UNION ALL SELECT 'Loan_Data', COUNT(*) FROM dbo.Loan_Data
UNION ALL SELECT 'Loan_Transactions', COUNT(*) FROM dbo.Loan_Transactions
UNION ALL SELECT 'Fixed_Deposits', COUNT(*) FROM dbo.Fixed_Deposits
UNION ALL SELECT 'Credit_Card_Data', COUNT(*) FROM dbo.Credit_Card_Data
UNION ALL SELECT 'Debit_Card_Data', COUNT(*) FROM dbo.Debit_Card_Data
UNION ALL SELECT 'Cheque_Data', COUNT(*) FROM dbo.Cheque_Data
UNION ALL SELECT 'Remittance_Data', COUNT(*) FROM dbo.Remittance_Data
UNION ALL SELECT 'Standing_Instructions', COUNT(*) FROM dbo.Standing_Instructions
UNION ALL SELECT 'Beneficiary_Master', COUNT(*) FROM dbo.Beneficiary_Master
UNION ALL SELECT 'Nominee_Data', COUNT(*) FROM dbo.Nominee_Data
UNION ALL SELECT 'Guarantor_Data', COUNT(*) FROM dbo.Guarantor_Data
UNION ALL SELECT 'Interest_Charges', COUNT(*) FROM dbo.Interest_Charges
UNION ALL SELECT 'Document_Master', COUNT(*) FROM dbo.Document_Master
UNION ALL SELECT 'Locker_Data', COUNT(*) FROM dbo.Locker_Data
UNION ALL SELECT 'Account_Closures', COUNT(*) FROM dbo.Account_Closures
UNION ALL SELECT 'Risk_Fraud_Data', COUNT(*) FROM dbo.Risk_Fraud_Data
UNION ALL SELECT 'Digital_Banking', COUNT(*) FROM dbo.Digital_Banking
UNION ALL SELECT 'Compliance_Audit', COUNT(*) FROM dbo.Compliance_Audit
UNION ALL SELECT 'Service_Operations', COUNT(*) FROM dbo.Service_Operations
ORDER BY Table_Name;


-- ============================================================
-- OPTION B: FABRIC DATA PIPELINE (Recommended for ease of use)
-- ============================================================
-- 1. Go to your Fabric Workspace
-- 2. Create a new "Data Pipeline"
-- 3. Use "Copy Data" activity
-- 4. Source: Upload CSVs to Lakehouse Files, or use local file
-- 5. Destination: Your Warehouse tables
-- 6. Map columns automatically
-- 7. Run the pipeline
--
-- This is the simplest method if you don't want to write SQL.
-- ============================================================


-- ============================================================
-- OPTION C: FABRIC NOTEBOOK (PySpark)
-- ============================================================
-- Create a Fabric Notebook and run this PySpark code:
--
-- # Read CSV from Lakehouse
-- df = spark.read.csv("Files/csv_data/Branch_Data.csv", header=True, inferSchema=True)
--
-- # Write to Warehouse table
-- df.write \
--   .format("com.microsoft.sqlserver.jdbc.spark") \
--   .mode("overwrite") \
--   .option("url", "jdbc:sqlserver://<your-warehouse-endpoint>") \
--   .option("dbtable", "dbo.Branch_Data") \
--   .option("authentication", "ActiveDirectoryIntegrated") \
--   .save()
--
-- Repeat for all 24 tables.
-- ============================================================
