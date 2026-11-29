/* ============================================================================
   PROJECT: EGYPT LABOR MARKET ANALYSIS (2010 - 2025)
   DATABASE SETUP, DATA MODELING (STAR SCHEMA), DATA CLEANING & EDA QUERIES
============================================================================ */


/* ============================================================================
   SECTION 1: DATABASE INITIALIZATION & RAW DATA PREPARATION
============================================================================ */

CREATE DATABASE Labor_Force;

USE Labor_Force;

-- Rename the imported Excel sheet to a clean table name
EXEC sp_rename 'dbo.Sheet1$', 'Sheet1';

-- Preview raw staging data
SELECT * FROM dbo.Sheet1;


/* ============================================================================
   SECTION 2: STAR SCHEMA DESIGN (DIMENSION & FACT TABLES)
============================================================================ */

-- 1. Create and populate DIM_GEOGRAPHY (Location Dimension)
CREATE TABLE DIM_GEOGRAPHY (
    geo_id INT IDENTITY(1,1) PRIMARY KEY,
    region_name NVARCHAR(100),
    governorate_name NVARCHAR(100),
    urban_rural NVARCHAR(50)
);

INSERT INTO DIM_GEOGRAPHY (region_name, governorate_name, urban_rural)
SELECT DISTINCT 
    [Region], 
    [Governorate], 
    [Urban / Rural]
FROM Sheet1;


-- 2. Create and populate DIM_CLASSIFICATION (Age & Education Dimension)
CREATE TABLE DIM_CLASSIFICATION (
    classification_id INT IDENTITY(1,1) PRIMARY KEY,
    classification_name NVARCHAR(150),
    classification_type NVARCHAR(100)
);

INSERT INTO DIM_CLASSIFICATION (classification_name, classification_type)
SELECT DISTINCT 
    [Classification_Name], 
    [Classification_Type]
FROM Sheet1;


-- 3. Create FACT_LABOR_MARKET with Foreign Key constraints
CREATE TABLE FACT_LABOR_MARKET (
    [year] INT,
    geo_id INT,
    classification_id INT,
    sex NVARCHAR(50),
    unemployment FLOAT,
    employed FLOAT,
    labor_force FLOAT,
    CONSTRAINT FK_Fact_Geo FOREIGN KEY (geo_id) REFERENCES DIM_GEOGRAPHY(geo_id),
    CONSTRAINT FK_Fact_Class FOREIGN KEY (classification_id) REFERENCES DIM_CLASSIFICATION(classification_id)
);


-- 4. Populate FACT_LABOR_MARKET by mapping Dimension IDs
INSERT INTO FACT_LABOR_MARKET ([year], geo_id, classification_id, sex, unemployment, employed, labor_force)
SELECT 
    s.[Year], 
    g.geo_id, 
    c.classification_id, 
    s.[Sex], 
    s.[Unemployment], 
    s.[Employed], 
    s.[Labor Force]
FROM Sheet1 s
JOIN DIM_GEOGRAPHY g 
    ON s.[Region] = g.region_name 
    AND s.[Governorate] = g.governorate_name 
    AND s.[Urban / Rural] = g.urban_rural
JOIN DIM_CLASSIFICATION c 
    ON s.[Classification_Name] = c.classification_name 
    AND s.[Classification_Type] = c.classification_type;




    /* ============================================================================
   SECTION 3: DATA CLEANING, SCALING & STANDARDIZATION
============================================================================ */

-- Scale metrics from hundreds to exact headcount values
UPDATE FACT_LABOR_MARKET
SET 
    unemployment = unemployment * 100,
    employed = employed * 100,
    labor_force = labor_force * 100;


-- Round scaled numbers to whole integers
UPDATE FACT_LABOR_MARKET
SET 
    unemployment = ROUND(unemployment, 0),
    employed = ROUND(employed, 0),
    labor_force = ROUND(labor_force, 0);


-- Standardize and shorten Education level labels for cleaner reporting
UPDATE DIM_CLASSIFICATION
SET classification_name = CASE classification_name
    WHEN 'Above intermediate, below university' THEN 'Above Intermediate'
    WHEN 'Below intermediate qualification' THEN 'Below Intermediate'
    WHEN 'Secondary' THEN 'General Secondary'
    WHEN 'Illiterate' THEN 'Illiterate'
    WHEN 'Reads & writes (incl. literacy certificate)' THEN 'Reads & Writes'
    WHEN 'Technical intermediate qualification' THEN 'Technical'
    WHEN 'University & above-university qualification' THEN 'University+'
    ELSE classification_name
END
WHERE classification_type = 'Education';


-- Verify standardized Education labels
SELECT * FROM DIM_CLASSIFICATION
WHERE classification_type = 'Education';


/* ============================================================================
   SECTION 4: DATA QUALITY & INTEGRITY CHECKS
============================================================================ */

-- 1. Check for NULL values across all columns
SELECT 
    SUM(CASE WHEN Year IS NULL THEN 1 ELSE 0 END) AS null_year,
    SUM(CASE WHEN Governorate IS NULL THEN 1 ELSE 0 END) AS null_governorate,
    SUM(CASE WHEN Region IS NULL THEN 1 ELSE 0 END) AS null_region,
    SUM(CASE WHEN Sex IS NULL THEN 1 ELSE 0 END) AS null_sex,
    SUM(CASE WHEN [Urban / Rural] IS NULL THEN 1 ELSE 0 END) AS null_urban_rural,
    SUM(CASE WHEN Classification_Name IS NULL THEN 1 ELSE 0 END) AS null_class_name,
    SUM(CASE WHEN Classification_Type IS NULL THEN 1 ELSE 0 END) AS null_class_type,
    SUM(CASE WHEN Unemployment IS NULL THEN 1 ELSE 0 END) AS null_unemployment,
    SUM(CASE WHEN Employed IS NULL THEN 1 ELSE 0 END) AS null_employed,
    SUM(CASE WHEN [Labor Force] IS NULL THEN 1 ELSE 0 END) AS null_labor_force
FROM dbo.Sheet1;


-- 2. Check for duplicate records
SELECT 
    (SELECT COUNT(*) FROM dbo.Sheet1) AS total_rows,
    (SELECT COUNT(*) FROM (
        SELECT DISTINCT Year, Governorate, Region, Sex, [Urban / Rural], 
                        Classification_Name, Classification_Type, Unemployment, Employed, [Labor Force] 
        FROM dbo.Sheet1
    ) AS unique_rows) AS distinct_rows;


-- 3. Check for negative values in numeric metrics
SELECT 
    SUM(CASE WHEN Unemployment < 0 THEN 1 ELSE 0 END) AS negative_unemployment,
    SUM(CASE WHEN Employed < 0 THEN 1 ELSE 0 END) AS negative_employed,
    SUM(CASE WHEN [Labor Force] < 0 THEN 1 ELSE 0 END) AS negative_labor_force
FROM dbo.Sheet1;


-- 4. Dataset overview: total records, year range, and geographic coverage
SELECT 
    COUNT(*) AS total_records,
    MIN(Year) AS start_year,
    MAX(Year) AS end_year,
    COUNT(DISTINCT Governorate) AS total_governorates,
    COUNT(DISTINCT Region) AS total_regions
FROM dbo.Sheet1;


/* ============================================================================
   SECTION 5: EXPLORATORY DATA ANALYSIS (EDA) - OVERALL & TIME TRENDS
============================================================================ */

-- 1. Annual Labor Market Trend (Overall - Age Classification)
SELECT 
    f.year AS Year,
    FORMAT(ROUND(SUM(f.labor_force), 0), 'N0') AS total_labor_force,
    FORMAT(ROUND(SUM(f.employed), 0), 'N0') AS total_employed,
    FORMAT(ROUND(SUM(f.unemployment), 0), 'N0') AS total_unemployment,
    ROUND((SUM(f.unemployment) * 100.0 / NULLIF(SUM(f.labor_force), 0)), 2) AS unemployment_rate_percentage
FROM FACT_LABOR_MARKET f
JOIN DIM_CLASSIFICATION c ON f.classification_id = c.classification_id
WHERE c.classification_type = 'Age'
GROUP BY f.year
ORDER BY f.year ASC;


-- 2. Gender Comparison: Average Unemployment vs. Employment Rates
SELECT 
    f.sex AS Gender,
    ROUND(AVG(f.unemployment * 100.0 / NULLIF(f.labor_force, 0)), 2) AS Average_Unemployment_Rate,
    ROUND(AVG(f.employed * 100.0 / NULLIF(f.labor_force, 0)), 2) AS Average_Employment_Rate
FROM FACT_LABOR_MARKET f
JOIN DIM_CLASSIFICATION c ON f.classification_id = c.classification_id
WHERE c.classification_type = 'Age'
GROUP BY f.sex
ORDER BY Average_Unemployment_Rate DESC;

-- 3. Annual Labor Market Trend (Females Only)
SELECT 
    f.year AS Year,
    FORMAT(SUM(f.labor_force), 'N0') AS Female_Labor_Force,
    FORMAT(SUM(f.employed), 'N0') AS Female_Employed,
    FORMAT(ROUND(SUM(f.unemployment), 0), 'N0') AS Female_Unemployment,
    ROUND(SUM(f.employed) * 100.0 / NULLIF(SUM(f.labor_force), 0), 2) AS Female_Employment_Rate,
    ROUND(SUM(f.unemployment) * 100.0 / NULLIF(SUM(f.labor_force), 0), 2) AS Female_Unemployment_Rate
FROM FACT_LABOR_MARKET f
JOIN DIM_CLASSIFICATION c ON f.classification_id = c.classification_id
WHERE f.sex = 'Female'
  AND c.classification_type = 'Age'
GROUP BY f.year
ORDER BY f.year ASC;

-- 4. Annual Labor Market Trend (Males Only)
SELECT 
    f.year AS Year,
    FORMAT(SUM(f.labor_force), 'N0') AS Male_Labor_Force,
    FORMAT(SUM(f.employed), 'N0') AS Male_Employed,
    FORMAT(ROUND(SUM(f.unemployment), 0), 'N0') AS Male_Unemployment,
    ROUND(SUM(f.employed) * 100.0 / NULLIF(SUM(f.labor_force), 0), 2) AS Male_Employment_Rate,
    ROUND(SUM(f.unemployment) * 100.0 / NULLIF(SUM(f.labor_force), 0), 2) AS Male_Unemployment_Rate
FROM FACT_LABOR_MARKET f
JOIN DIM_CLASSIFICATION c ON f.classification_id = c.classification_id
WHERE f.sex = 'Male'
  AND c.classification_type = 'Age'
GROUP BY f.year
ORDER BY f.year ASC;

/* ============================================================================
   SECTION 6: GEOGRAPHIC ANALYSIS (BY GOVERNORATE)
============================================================================ */

-- 1- Ranking of governorates from highest to lowest unemployment rate
SELECT
    g.governorate_name,
    ROUND(100.0 * SUM(f.unemployment) / NULLIF(SUM(f.labor_force), 0), 2) AS unemployment_rate_pct
FROM FACT_LABOR_MARKET f
JOIN DIM_GEOGRAPHY g ON f.geo_id = g.geo_id
JOIN DIM_CLASSIFICATION c ON f.classification_id = c.classification_id
WHERE c.classification_type = 'Age'
GROUP BY g.governorate_name
ORDER BY unemployment_rate_pct DESC;


-- 2- The gender gap between women and men in 2025
SELECT
    g.governorate_name,
    ROUND(100.0 * SUM(CASE WHEN f.sex = 'Female' THEN f.unemployment END)
    / NULLIF(SUM(CASE WHEN f.sex = 'Female' THEN f.labor_force END), 0), 1) AS female_rate_pct,
    
    ROUND(100.0 * SUM(CASE WHEN f.sex = 'Male' THEN f.unemployment END)
    / NULLIF(SUM(CASE WHEN f.sex = 'Male' THEN f.labor_force END), 0), 1) AS male_rate_pct,
    
    ROUND(
        (100.0 * SUM(CASE WHEN f.sex = 'Female' THEN f.unemployment END)
         / NULLIF(SUM(CASE WHEN f.sex = 'Female' THEN f.labor_force END), 0))
- 
        (100.0 * SUM(CASE WHEN f.sex = 'Male' THEN f.unemployment END)
         / NULLIF(SUM(CASE WHEN f.sex = 'Male' THEN f.labor_force END), 0)), 1) AS gap_points
FROM FACT_LABOR_MARKET f
JOIN DIM_GEOGRAPHY g ON f.geo_id = g.geo_id
JOIN DIM_CLASSIFICATION c ON f.classification_id = c.classification_id
WHERE c.classification_type = 'Age' AND f.year = 2025
GROUP BY g.governorate_name
ORDER BY gap_points DESC;

-- 3. Governorate Breakdown (Females Only)
SELECT 
    g.governorate_name AS Governorate,
    FORMAT(SUM(f.labor_force), 'N0') AS Female_Labor_Force,
    FORMAT(SUM(f.employed), 'N0') AS Female_Employed,
    FORMAT(SUM(f.unemployment), 'N0') AS Female_Unemployment,
    ROUND(SUM(f.unemployment) * 100.0 / NULLIF(SUM(f.labor_force), 0), 2) AS Female_Unemployment_Rate
FROM FACT_LABOR_MARKET f
JOIN DIM_GEOGRAPHY g 
    ON f.geo_id = g.geo_id
JOIN DIM_CLASSIFICATION c 
    ON f.classification_id = c.classification_id
WHERE f.sex = 'Female'
  AND c.classification_type = 'Age'
GROUP BY g.governorate_name
ORDER BY SUM(f.unemployment) * 100.0 / NULLIF(SUM(f.labor_force), 0) DESC;

-- 4. Governorate Breakdown (Males Only)
SELECT 
    g.governorate_name AS Governorate,
    FORMAT(ROUND(SUM(f.labor_force), 0), 'N0') AS Male_Labor_Force,
    FORMAT(ROUND(SUM(f.employed), 0), 'N0') AS Male_Employed,
    FORMAT(ROUND(SUM(f.unemployment), 0), 'N0') AS Male_Unemployment,
    ROUND(SUM(f.unemployment) * 100.0 / NULLIF(SUM(f.labor_force), 0), 2) AS Male_Unemployment_Rate
FROM FACT_LABOR_MARKET f
JOIN DIM_GEOGRAPHY g ON f.geo_id = g.geo_id
WHERE f.sex = 'Male'
GROUP BY g.governorate_name
ORDER BY Male_Unemployment_Rate DESC;

/* ============================================================================
   SECTION 7: EDUCATION LEVEL ANALYSIS
============================================================================ */

/* ============================================================================
   1. UNEMPLOYMENT RATE BY EDUCATION LEVEL (POOLED 2010-2025)
============================================================================ */
SELECT 
    c.classification_name AS education_level,
    FORMAT(SUM(f.labor_force), 'N0') AS total_labor_force,
    FORMAT(SUM(f.employed), 'N0') AS total_employed,
    FORMAT(SUM(f.unemployment), 'N0') AS total_unemployment,
    ROUND(SUM(f.unemployment) * 100.0 / NULLIF(SUM(f.labor_force), 0), 2) AS unemployment_rate_percentage,
    ROUND(SUM(f.labor_force) * 100.0 / (SELECT SUM(CAST(labor_force AS FLOAT)) FROM FACT_LABOR_MARKET f2 JOIN DIM_CLASSIFICATION c2 ON f2.classification_id = c2.classification_id WHERE c2.classification_type = 'Education'), 2) AS share_of_labor_force_percentage
FROM FACT_LABOR_MARKET f
JOIN DIM_CLASSIFICATION c ON f.classification_id = c.classification_id
WHERE c.classification_type = 'Education'
GROUP BY c.classification_name
ORDER BY unemployment_rate_percentage DESC;


/* ============================================================================
   2. EDUCATION LEVEL SPLIT BY GENDER (MALE VS FEMALE) WITH GENDER GAP
============================================================================ */
SELECT 
    c.classification_name AS education_level,
    ROUND(SUM(CASE WHEN f.sex = 'Male' THEN f.unemployment ELSE 0 END) * 100.0 / NULLIF(SUM(CASE WHEN f.sex = 'Male' THEN f.labor_force ELSE 0 END), 0), 2) AS male_unemployment_rate,
    ROUND(SUM(CASE WHEN f.sex = 'Female' THEN f.unemployment ELSE 0 END) * 100.0 / NULLIF(SUM(CASE WHEN f.sex = 'Female' THEN f.labor_force ELSE 0 END), 0), 2) AS female_unemployment_rate,
    ROUND(
        (SUM(CASE WHEN f.sex = 'Female' THEN f.unemployment ELSE 0 END) * 100.0 / NULLIF(SUM(CASE WHEN f.sex = 'Female' THEN f.labor_force ELSE 0 END), 0)) -
        (SUM(CASE WHEN f.sex = 'Male' THEN f.unemployment ELSE 0 END) * 100.0 / NULLIF(SUM(CASE WHEN f.sex = 'Male' THEN f.labor_force ELSE 0 END), 0))
    , 2) AS gender_gap_points
FROM FACT_LABOR_MARKET f
JOIN DIM_CLASSIFICATION c ON f.classification_id = c.classification_id
WHERE c.classification_type = 'Education'
GROUP BY c.classification_name
ORDER BY female_unemployment_rate DESC;


/* ============================================================================
   3. GENDER X URBAN/RURAL FOR THE TWO EXTREMES (Illiterate vs. University+)
============================================================================ */
SELECT 
    c.classification_name AS education_level, 
    f.sex, 
    g.urban_rural,
    ROUND(SUM(f.unemployment) * 100.0 / NULLIF(SUM(f.labor_force), 0), 2) AS unemployment_rate_percentage,
    FORMAT(SUM(f.labor_force), 'N0') AS labor_force_sum_over_years
FROM FACT_LABOR_MARKET f
JOIN DIM_GEOGRAPHY g ON f.geo_id = g.geo_id
JOIN DIM_CLASSIFICATION c ON f.classification_id = c.classification_id
WHERE c.classification_type = 'Education'
  AND c.classification_name IN ('Illiterate', 'University+')
GROUP BY c.classification_name, f.sex, g.urban_rural
ORDER BY c.classification_name, f.sex, g.urban_rural;


/* ============================================================================
   4. YEAR BY YEAR: DOES THE PARADOX HOLD IN EVERY YEAR?
============================================================================ */
SELECT 
    f.year,
    ROUND(SUM(CASE WHEN c.classification_name = 'Illiterate' THEN f.unemployment ELSE 0 END) * 100.0 / NULLIF(SUM(CASE WHEN c.classification_name = 'Illiterate' THEN f.labor_force ELSE 0 END), 0), 2) AS illiterate_percentage,
    ROUND(SUM(CASE WHEN c.classification_name = 'University+' THEN f.unemployment ELSE 0 END) * 100.0 / NULLIF(SUM(CASE WHEN c.classification_name = 'University+' THEN f.labor_force ELSE 0 END), 0), 2) AS university_percentage,
    ROUND(SUM(f.unemployment) * 100.0 / NULLIF(SUM(f.labor_force), 0), 2) AS all_education_levels_percentage
FROM FACT_LABOR_MARKET f
JOIN DIM_CLASSIFICATION c ON f.classification_id = c.classification_id
WHERE c.classification_type = 'Education'
GROUP BY f.year
ORDER BY f.year ASC;


/* ============================================================================
   5. LATEST YEAR (2025) SNAPSHOT BY EDUCATION LEVEL
============================================================================ */
SELECT 
    c.classification_name AS education_level,
    FORMAT(SUM(f.labor_force), 'N0') AS total_labor_force,
    FORMAT(SUM(f.employed), 'N0') AS total_employed,
    FORMAT(SUM(f.unemployment), 'N0') AS total_unemployment,
    ROUND(SUM(f.unemployment) * 100.0 / NULLIF(SUM(f.labor_force), 0), 2) AS unemployment_rate_percentage
FROM FACT_LABOR_MARKET f
JOIN DIM_CLASSIFICATION c ON f.classification_id = c.classification_id
WHERE c.classification_type = 'Education' 
  AND f.year = 2025
GROUP BY c.classification_name
ORDER BY unemployment_rate_percentage DESC;


/* ============================================================================
   6. DATA QUALITY & STABILITY CHECK (LABOR FORCE BY EDUCATION IN MILLIONS)
============================================================================ */
SELECT 
    f.year,
    ROUND(SUM(CASE WHEN c.classification_name LIKE 'Illiterate%' THEN CAST(f.labor_force AS FLOAT) ELSE 0 END) / 1000000.0, 2) AS illiterate_millions,
    ROUND(SUM(CASE WHEN c.classification_name LIKE 'Reads & Writes%' THEN CAST(f.labor_force AS FLOAT) ELSE 0 END) / 1000000.0, 2) AS reads_writes_millions,
    ROUND(SUM(CASE WHEN c.classification_name LIKE 'Below Intermediate%' THEN CAST(f.labor_force AS FLOAT) ELSE 0 END) / 1000000.0, 2) AS below_intermediate_millions
FROM FACT_LABOR_MARKET f
JOIN DIM_CLASSIFICATION c ON f.classification_id = c.classification_id
WHERE c.classification_type = 'Education'
GROUP BY f.year
ORDER BY f.year ASC;


/* ============================================================================
   SECTION 8: AGE GROUP ANALYSIS
============================================================================ */

-- 1. Age Group Breakdown (Overall)
SELECT 
    c.classification_name AS Age_Group,
    FORMAT(SUM(f.labor_force), 'N0') AS Total_Labor_Force,
    FORMAT(SUM(f.employed), 'N0') AS Total_Employed,
    FORMAT(SUM(f.unemployment), 'N0') AS Total_Unemployment,
    ROUND(SUM(f.unemployment) * 100.0 / NULLIF(SUM(f.labor_force), 0), 2) AS Unemployment_Rate
FROM FACT_LABOR_MARKET f
JOIN DIM_CLASSIFICATION c ON f.classification_id = c.classification_id
WHERE c.classification_type = 'Age'
GROUP BY c.classification_name
ORDER BY Unemployment_Rate DESC;


-- 2. Age Group Breakdown (Females Only)
SELECT 
    c.classification_name AS Age_Group,
    FORMAT(ROUND(SUM(f.labor_force), 0), 'N0') AS Female_Labor_Force,
    FORMAT(ROUND(SUM(f.employed), 0), 'N0') AS Female_Employed,
    FORMAT(ROUND(SUM(f.unemployment), 0), 'N0') AS Female_Unemployment,
    ROUND(SUM(f.unemployment) * 100.0 / NULLIF(SUM(f.labor_force), 0), 2) AS Female_Unemployment_Rate
FROM FACT_LABOR_MARKET f
JOIN DIM_CLASSIFICATION c ON f.classification_id = c.classification_id
WHERE f.sex = 'Female'
  AND c.classification_type = 'Age'
  AND f.year = 2025
GROUP BY c.classification_name
ORDER BY Female_Unemployment_Rate DESC;

-- 3. Age Group Breakdown (Males Only)
SELECT 
    c.classification_name AS Age_Group,
    FORMAT(ROUND(SUM(f.labor_force), 0), 'N0') AS Male_Labor_Force,
    FORMAT(ROUND(SUM(f.employed), 0), 'N0') AS Male_Employed,
    FORMAT(ROUND(SUM(f.unemployment), 0), 'N0') AS Male_Unemployment,
    ROUND(SUM(f.unemployment) * 100.0 / NULLIF(SUM(f.labor_force), 0), 2) AS Male_Unemployment_Rate
FROM FACT_LABOR_MARKET f
JOIN DIM_CLASSIFICATION c ON f.classification_id = c.classification_id
WHERE f.sex = 'Male'
  AND c.classification_type = 'Age'
  AND f.year = 2025
GROUP BY c.classification_name
ORDER BY Male_Unemployment_Rate DESC;


-- ============================================================================
-- KPI Summary Cards (2025): Highest Employment & Unemployment Age Groups by Gender
-- ============================================================================

SELECT * FROM (
    SELECT TOP 1
        'Female - Highest Unemployment Age Group' AS Metric_Title,
        c.classification_name AS Age_Group,
        'Unemployment Rate (%)' AS Metric_Type,
        ROUND(SUM(f.unemployment) * 100.0 / NULLIF(SUM(f.labor_force), 0), 2) AS Rate_Pct
    FROM FACT_LABOR_MARKET f
    JOIN DIM_CLASSIFICATION c ON f.classification_id = c.classification_id
    WHERE f.sex = 'Female' AND c.classification_type = 'Age' AND f.year = 2025
    GROUP BY c.classification_name
    ORDER BY Rate_Pct DESC
) AS q1

UNION ALL

SELECT * FROM (
    SELECT TOP 1
        'Female - Highest Employment Age Group' AS Metric_Title,
        c.classification_name AS Age_Group,
        'Employment Rate (%)' AS Metric_Type,
        ROUND(SUM(f.employed) * 100.0 / NULLIF(SUM(f.labor_force), 0), 2) AS Rate_Pct
    FROM FACT_LABOR_MARKET f
    JOIN DIM_CLASSIFICATION c ON f.classification_id = c.classification_id
    WHERE f.sex = 'Female' AND c.classification_type = 'Age' AND f.year = 2025
    GROUP BY c.classification_name
    ORDER BY Rate_Pct DESC
) AS q2

UNION ALL

SELECT * FROM (
    SELECT TOP 1
        'Male - Highest Unemployment Age Group' AS Metric_Title,
        c.classification_name AS Age_Group,
        'Unemployment Rate (%)' AS Metric_Type,
        ROUND(SUM(f.unemployment) * 100.0 / NULLIF(SUM(f.labor_force), 0), 2) AS Rate_Pct
    FROM FACT_LABOR_MARKET f
    JOIN DIM_CLASSIFICATION c ON f.classification_id = c.classification_id
    WHERE f.sex = 'Male' AND c.classification_type = 'Age' AND f.year = 2025
    GROUP BY c.classification_name
    ORDER BY Rate_Pct DESC
) AS q3

UNION ALL

SELECT * FROM (
    SELECT TOP 1
        'Male - Highest Employment Age Group' AS Metric_Title,
        c.classification_name AS Age_Group,
        'Employment Rate (%)' AS Metric_Type,
        ROUND(SUM(f.employed) * 100.0 / NULLIF(SUM(f.labor_force), 0), 2) AS Rate_Pct
    FROM FACT_LABOR_MARKET f
    JOIN DIM_CLASSIFICATION c ON f.classification_id = c.classification_id
    WHERE f.sex = 'Male' AND c.classification_type = 'Age' AND f.year = 2025
    GROUP BY c.classification_name
    ORDER BY Rate_Pct DESC
) AS q4;



-- ============================================================================
-- KPI Summary Cards (2025): Top Governorate & Education Levels by Employment & Unemployment Rates
-- ============================================================================

SELECT * FROM (
    SELECT TOP 1
        'Highest Unemployment Governorate' AS Metric_Title,
        g.governorate_name AS Category_Value,
        'Unemployment Rate (%)' AS Metric_Type,
        ROUND(SUM(f.unemployment) * 100.0 / NULLIF(SUM(f.labor_force), 0), 2) AS Rate_Pct
    FROM FACT_LABOR_MARKET f
    JOIN DIM_GEOGRAPHY g ON f.geo_id = g.geo_id
    JOIN DIM_CLASSIFICATION c ON f.classification_id = c.classification_id
    WHERE c.classification_type = 'Age' AND f.year = 2025
    GROUP BY g.governorate_name
    ORDER BY Rate_Pct DESC
) AS g1

UNION ALL

SELECT * FROM (
    SELECT TOP 1
        'Highest Unemployment Education Level' AS Metric_Title,
        c.classification_name AS Category_Value,
        'Unemployment Rate (%)' AS Metric_Type,
        ROUND(SUM(f.unemployment) * 100.0 / NULLIF(SUM(f.labor_force), 0), 2) AS Rate_Pct
    FROM FACT_LABOR_MARKET f
    JOIN DIM_CLASSIFICATION c ON f.classification_id = c.classification_id
    WHERE c.classification_type = 'Education' AND f.year = 2025
    GROUP BY c.classification_name
    ORDER BY Rate_Pct DESC
) AS e1

UNION ALL

SELECT * FROM (
    SELECT TOP 1
        'Highest Employment Education Level' AS Metric_Title,
        c.classification_name AS Category_Value,
        'Employment Rate (%)' AS Metric_Type,
        ROUND(SUM(f.employed) * 100.0 / NULLIF(SUM(f.labor_force), 0), 2) AS Rate_Pct
    FROM FACT_LABOR_MARKET f
    JOIN DIM_CLASSIFICATION c ON f.classification_id = c.classification_id
    WHERE c.classification_type = 'Education' AND f.year = 2025
    GROUP BY c.classification_name
    ORDER BY Rate_Pct DESC
) AS e2;
