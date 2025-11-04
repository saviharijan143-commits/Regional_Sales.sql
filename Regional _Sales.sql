/* -------------------------------------------------------
Objective:
To perform an initial data exploration by retrieving all records from each table in the database,
helping understand the raw structure,content, and volume of data imported from Excel into SQL Server.

1 : Question Statement:
"What data is available across the imported tables, and how can I explore the raw records to 
understand the schema, relationships, and data quality issues before performing any transformations or joins?"
-------------------------------------------------------- */

SELECT * FROM [Regional_Sales].dbo.[Regional Sales Dataset];
SELECT * FROM [Regional_Sales].dbo.[Product];
SELECT * FROM [Regional_Sales].dbo.[Regions];
SELECT * FROM [Regional_Sales].dbo.[Customer];
SELECT * FROM [Regional_Sales].dbo.[2017_Budget];
SELECT * FROM [Regional_Sales].dbo.[State_Regions];


/* -------------------------------------------------------
 Objective:
To preview only the column names (i.e., table structure/schema) from each table without loading any row data — useful 
for understanding the schema quickly without querying large datasets.

(Question Statement):
"What are the column names and structure of each table, 
and how can I quickly inspect the schema without displaying any data rows?"
-------------------------------------------------------- */
SELECT TOP 0 * FROM [Regional_Sales].dbo.[Regional Sales Dataset];
SELECT TOP 0 * FROM [Regional_Sales].dbo.[Regions];
SELECT TOP 0 * FROM [Regional_Sales].dbo.[State_Regions];
SELECT TOP 0 * FROM [Regional_Sales].dbo.[Product];
SELECT TOP 0 * FROM [Regional_Sales].dbo.[Customer];
SELECT TOP 0 * FROM [Regional_Sales].dbo.[2017_Budget];


/* -------------------------------------------------------
Objective
To list all imported tables (from Excel or other sources) currently present in the SQL database.

3: (Question Statement):
"What are the names of all the tables imported into the database from Excel for analysis?"

    This helps confirm which tables were successfully imported and available for querying.

-------------------------------------------------------- */
SELECT Table_Name
FROM [Regional_Sales].INFORMATION_SCHEMA.TABLES
WHERE TABLE_TYPE = 'Base Table';


/* -------------------------------------------------------
Objective:
    To remove unwanted header rows that were mistakenly imported as data from the Excel file.

4: Question Statement:
    "How can I clean the dataset by removing extra header rows that were imported as data from Excel?"

This step ensures the table contains only actual data rows and improves the accuracy of analysis.

-------------------------------------------------------- */
DELETE FROM [Regional_Sales].dbo.[State_Regions]
WHERE Column1 = 'State Code';


/* -------------------------------------------------------
Objective:
    To view the column names (schema) of the State_Regions table before performing any renaming or transformation.

5:Question Statement
    "What are the current column names in the State_Regions table before applying any renaming or cleanup?"
-------------------------------------------------------- */

SELECT COLUMN_NAME
FROM [Regional_Sales].INFORMATION_SCHEMA.COLUMNS
WHERE TABLE_NAME = 'State_Regions';


/* -------------------------------------------------------
Objective
    To rename incorrectly named columns (e.g., Column1, Column2, Column3) in the State_Regions table 
    to meaningful names like State code, State, and Region.

6:(Question Statement):
    "How can I rename the default column names to meaningful identifiers in the State_Regions table 
    for better readability and analysis?"
-------------------------------------------------------- */
USE Regional_Sales;
EXEC sp_rename 'dbo.State_Regions.Column1', 'State code', 'COLUMN';
EXEC sp_rename 'dbo.State_Regions.Column2', 'State', 'COLUMN';
EXEC sp_rename 'dbo.State_Regions.Column3', 'Region', 'COLUMN';


/* -------------------------------------------------------
    7. Get Column Names from Other Tables
-------------------------------------------------------- */
SELECT COLUMN_NAME
FROM [Regional_Sales].INFORMATION_SCHEMA.COLUMNS
WHERE TABLE_NAME = 'Regional Sales Dataset';

SELECT COLUMN_NAME
FROM [Regional_Sales].INFORMATION_SCHEMA.COLUMNS
WHERE TABLE_NAME = 'Regions';

SELECT COLUMN_NAME
FROM [Regional_Sales].INFORMATION_SCHEMA.COLUMNS
WHERE TABLE_NAME = 'Product';

SELECT COLUMN_NAME
FROM [Regional_Sales].INFORMATION_SCHEMA.COLUMNS
WHERE TABLE_NAME = 'Customer';

SELECT COLUMN_NAME
FROM [Regional_Sales].INFORMATION_SCHEMA.COLUMNS
WHERE TABLE_NAME = '2017_Budget';

/* -----------------------------------------------------------
Objective:
    To check the data types (DATA_TYPE) and character limits (CHARACTER_MAXIMUM_LENGTH) of all columns in the, 
    Regional Sales Dataset table, ensuring proper understanding of the schema before performing transformations
    or joins.

8 :(Question Statement):
    "What are the data types and character limits of each column in the Regional Sales Dataset table, 
    and are they suitable for analysis or do they require any modification?"


-------------------------------------------------------------- */
select
    COLUMN_NAME, 
    DATA_TYPE, 
    CHARACTER_MAXIMUM_LENGTH 
from
    INFORMATION_SCHEMA.COLUMNS
where
    TABLE_NAME = 'Regional Sales Dataset'
    and TABLE_SCHEMA = 'dbo';

/* -------------------------------------------------------
Objective:
    To calculate the total number of orders placed by each customer using a join between the sales and customer tables.

9 : Question
    "How many orders has each customer placed, and who are the most frequent buyers?"
-------------------------------------------------------- */
SELECT 
    Rs.Customer_Name_index,
    C.Customer_Names,
    COUNT(*) AS Total_Orders
FROM [Regional_Sales].dbo.[Regional Sales Dataset] AS RS
INNER JOIN [Regional_Sales].dbo.[Customer] AS C
    ON Rs.Customer_Name_Index = C.Customer_Index
GROUP BY Rs.Customer_Name_index, C.Customer_Names
ORDER BY Total_Orders DESC;

/* -------------------------------------------------------
Objective:
    To identify the customer with the third highest total number of orders.

10: Question 
    "Which customer ranks 3rd in terms of total orders placed?"

-------------------------------------------------------- */
WITH Customer_Total_order AS (
    SELECT 
        Rs.Customer_Name_index,
        C.Customer_Names,
        COUNT(*) AS Total_Orders
    FROM [Regional_Sales].dbo.[Regional Sales Dataset] AS RS
    INNER JOIN [Regional_Sales].dbo.[Customer] AS C
        ON Rs.Customer_Name_Index = C.Customer_Index
    GROUP BY Rs.Customer_Name_index, C.Customer_Names
)
SELECT 
    Customer_Names,
    Total_Orders
FROM Customer_Total_order
WHERE Total_Orders = (
    SELECT MAX(Total_Orders)
    FROM Customer_Total_order
    WHERE Total_Orders < (
        SELECT MAX(Total_Orders)
        FROM Customer_Total_order
        WHERE Total_Orders < (
            SELECT MAX(Total_Orders)
            FROM Customer_Total_order
        )
    )
);


/* -------------------------------------------------------
Objective:
    To consolidate sales data with customer, product, and regional information using joins for a comprehensive view.

11: Question
    "How can I create a detailed table showing who bought what product in which region?"
-------------------------------------------------------- */
SELECT
    c.Customer_Names,
    rsd.Customer_Name_Index,
    r.county,
    r.state,
    r.name,
    r.population,
    p.Product_Name,
    rsd.Product_Description_Index,
    rsd.Delivery_Region_Index
FROM [Regional Sales Dataset] rsd
INNER JOIN [Regions] r ON rsd.Delivery_Region_Index = r.id 
INNER JOIN [Customer] c ON rsd.Customer_Name_Index = c.Customer_Index 
INNER JOIN [Product] p ON rsd.Product_Description_Index = p.[Index];


/* -------------------------------------------------------
Objective:
    To analyze total quantity sold for each product.

12:Question
    "Which products were sold the most based on total quantity?
-------------------------------------------------------- */
SELECT 
    P.Product_Name,
    SUM(rsd.Order_Quantity) AS Total_QTY
FROM [Regional Sales Dataset] rsd
INNER JOIN [Product] P ON rsd.Product_Description_Index = P.[Index]
GROUP BY P.Product_Name
ORDER BY Total_QTY DESC;


/* -------------------------------------------------------
Objective:
    To analyze the average order quantity per product.

13 : Question
    "On average, how much of each product is sold per order?"
-------------------------------------------------------- */
SELECT 
    P.Product_Name,
    AVG(rsd.Order_Quantity) AS Total_Avg
FROM [Regional Sales Dataset] rsd
INNER JOIN [Product] P ON rsd.Product_Description_Index = P.[Index]
GROUP BY P.Product_Name
ORDER BY Total_Avg;


/* -------------------------------------------------------
Objective:
    To find the minimum quantity ordered by each customer using a window function.

14 : Question
    "What is the smallest quantity ordered by each customer?"
-------------------------------------------------------- */
SELECT 
    Order_Quantity,
    MIN(Order_Quantity) OVER (PARTITION BY Customer_Name_Index) AS Min_Qty
FROM [Regional_Sales].dbo.[Regional Sales Dataset];


/* -------------------------------------------------------
Objective:
    To find the maximum quantity ordered by each customer using a window function.

15 : Question
    "What is the largest quantity ordered by each customer?"
-------------------------------------------------------- */
SELECT 
    Order_Quantity,
    MAX(Order_Quantity) OVER (PARTITION BY Customer_Name_Index) AS Min_Qty
FROM [Regional_Sales].dbo.[Regional Sales Dataset];


/* -------------------------------------------------------
Objective:
    To apply window functions while also joining multiple tables to understand product and customer-wise trends.

16 : Question
    "How can I analyze order quantities along with customer and product information together?"
-------------------------------------------------------- */
SELECT
    Rsd.Order_Quantity,
    P.Product_Name,
    C.Customer_Names
FROM [Regional_Sales].dbo.[Regional Sales Dataset] Rsd
INNER JOIN [Product] P ON Rsd.Product_Description_index = P.[Index]
INNER JOIN [Customer] C ON Rsd.Customer_Name_index = C.Customer_Index
ORDER BY Customer_Names;


/* -------------------------------------------------------
Objective:
    To get the total number of customers.

17 : Question
    "How many unique customers are in the database?"
-------------------------------------------------------- */
SELECT COUNT(Customer_Names) AS Total_Customer
FROM [Customer] C;


/* -------------------------------------------------------
Objective:
    To count unique combinations of product and customer relationships.

18 : question
    "How many unique customers placed orders across all products?"
-------------------------------------------------------- */
SELECT COUNT(DISTINCT Customer_Name_Index) AS Total_Count
FROM [Regional_Sales].dbo.[Regional Sales Dataset] Rsd
INNER JOIN [Product] P ON Rsd.Product_Description_Index = P.[Index]
INNER JOIN [Customer] C ON Rsd.Customer_Name_Index = Customer_Index;


/* -------------------------------------------------------
Objective:
    To rank customers based on their total order quantity.

19 : Question
    "Who are the top customers by total quantity ordered, and how do they rank?"
-------------------------------------------------------- */
SELECT 
    C.Customer_Names,
    SUM(Rsd.Order_Quantity) AS Total_Order,
    RANK() OVER (ORDER BY SUM(Rsd.Order_Quantity) DESC) AS Total_Rank
FROM [Customer] C
INNER JOIN [Regional_Sales].dbo.[Regional Sales Dataset] Rsd
    ON Rsd.Customer_Name_Index = C.Customer_Index
GROUP BY C.Customer_Names;


/* -------------------------------------------------------
Objective:
    To apply dense ranking to customers based on total order quantity (no rank gaps).

20: Question
    "How can I assign ranks to customers without skipping numbers if there's a tie?"
-------------------------------------------------------- */
SELECT 
    C.Customer_Names,
    SUM(Rsd.Order_Quantity) AS Total_Order,
    DENSE_RANK() OVER (ORDER BY SUM(Rsd.Order_Quantity) DESC) AS Total_Rank
FROM [Customer] C
INNER JOIN [Regional_Sales].dbo.[Regional Sales Dataset] Rsd
    ON Rsd.Customer_Name_Index = C.Customer_Index
GROUP BY C.Customer_Names;

/*-----------------------------------------------------------------------
Objective:
    To segment customers into performance groups (e.g., Top 10%, Top 30%) based on order quantity percentages.

21 : Question
    "How can I divide customers into performance tiers based on how much they order?"
------------------------------------------------------------------------ */

WITH Customer_Order_Total AS (
    SELECT 
        C.First_Name + ' ' + C.Last_Name AS Customer_Name,
        SUM(Rsd.Order_Quantity) AS Total_Quantity
    FROM [Regional_Sales].dbo.[Regional Sales Dataset] Rsd
    INNER JOIN [Customer] C
        ON Rsd.Customer_Name_Index = C.CustomerID
    GROUP BY C.First_Name, C.Last_Name
),

With_Perc AS (
    SELECT *,
        CAST(CAST(Total_Quantity AS FLOAT) / SUM(Total_Quantity) OVER () * 100 AS DECIMAL(5,2)) AS Order_Perc,
        PERCENT_RANK() OVER (ORDER BY Total_Quantity DESC) AS Percentile_Rank
    FROM Customer_Order_Total
)

SELECT *,
    RANK() OVER (ORDER BY Order_Perc DESC) AS Customer_Perc,
    CASE    
        WHEN Percentile_Rank <= 0.1 THEN 'Top 10%'
        WHEN Percentile_Rank <= 0.3 THEN 'Top 30%'
        WHEN Percentile_Rank <= 0.6 THEN 'Top 60%'
        ELSE 'Bottom 40%'
    END AS Rank_Category
FROM With_Perc
ORDER BY Order_Perc DESC;


/*---------------------------------------------------------------------------------------
Objective: 
    To retrieve the top 5 customers based on total order quantity.

22 : Question
    "Who are the top 5 customers in terms of quantity ordered?"
------------------------------------------------------------------------------------------*/

SELECT TOP 0 * FROM [Regional_Sales].dbo.[Regional Sales Dataset];

SELECT TOP 0 * FROM [Regional_Sales].dbo.[Customer];


WITH Top_5_Customer AS (
    SELECT 
        C.Customer_Names AS Customer_Name,
        SUM(RSD.Order_Quantity) AS Total_Quantity
    FROM [Regional Sales Dataset] RSD
    INNER JOIN Customer C
        ON RSD.Customer_Name_Index = C.Customer_Index
    GROUP BY C.Customer_Names
),
Ranked_Customer AS (
    SELECT *,
        RANK() OVER (ORDER BY Total_Quantity DESC) AS Order_Rank
    FROM Top_5_Customer
)
SELECT 
    Customer_Name, 
    Total_Quantity
FROM Ranked_Customer
WHERE Order_Rank <= 5;



/*---------------------------------------------------------------------------------------
Objective:
    To calculate and rank the top 5 customers based on order quantity across all years.

23 : Question
    S"Across all years, who are the top 5 customers by total quantity ordered?"
------------------------------------------------------------------------------------------*/


with Top_5_Customer_Year as (

   select
        C.Customer_Names as Customer_Name,
        Year(Rsd.OrderDate) as Order_year,
        Sum(Order_Quantity) as Total_Quantity
        from [Regional Sales Dataset] Rsd
        inner Join [Customer] C
        on Rsd.Customer_Name_Index =C.Customer_Index
        Group By C.Customer_Names ,YEAR(Rsd.OrderDate)

),

Customer_Summary as(
    
    select 
        Customer_Name,
        SUM(Total_Quantity) as Grand_total
        from Top_5_Customer_Year
        Group by Customer_Name
),

Rank_Customer as (
    
    select *,
        Rank() over ( order by Grand_total) as Order_Rank
        from Customer_Summary
)

select
    Customer_Name,
    Grand_Total as Total_Quantity
    from Rank_Customer
    where order_Rank <= 5;



