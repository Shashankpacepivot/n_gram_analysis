# N-gram Keyword Analysis for Amazon Ads

This script performs an n-gram analysis on Amazon Ads search term data, identifying keyword performance at the unigram, bigram, and trigram levels. It connects to a PostgreSQL database to retrieve campaign and search term reports, processes the data, and outputs an Excel file with detailed performance metrics and negation recommendations.

## Table of Contents

1.  [Features](#features)
2.  [Setup](#setup)
    *   [Prerequisites](#prerequisites)
    *   [Environment Variables](#environment-variables)
    *   [Installation](#installation)
3.  [Script Overview](#script-overview)
4.  [Functions Explained](#functions-explained)
    *   [`load_data_from_db`](#loaddatafromdb)
    *   [`clean_and_deduplicate_data`](#cleananddeduplicatedata)
    *   [`summarize_data_db`](#summarizedatadb)
    *   [`extract_asin`](#extractasin)
    *   [`summarize_data`](#summarizedata)
    *   [`filter_data_sk`](#filterdatask)
    *   [`update_ngram_metrics`](#updatengrammetrics)
    *   [`perform_ngram_analysis`](#performngramanalysis)
    *   [`apply_negation_logic`](#applynegationlogic)
    *   [`keep_only_leaf_negations`](#keeponlyleafnegations)
    *   [`save_ngram_analysis`](#savengramanalysis)
    *   [`main`](#main)
5.  [Usage](#usage)
6.  [Output](#output)

## Features

*   **Database Integration**: Connects to a PostgreSQL database to fetch Amazon Ads `searchtermreportdata`, `keywordtargetingdata`, and `expressiontargetingdata`.
*   **Data Cleaning and Deduplication**: Handles potential duplicate entries and cleans irrelevant columns.
*   **N-gram Analysis**: Breaks down search terms into unigrams (single words), bigrams (two words), and trigrams (three words) to analyze their performance.
*   **Performance Metrics**: Calculates Impressions, Clicks, Cost, Sales, Purchases, Units Sold, ACOS, CTR, and Conversion Rate for each n-gram and ASIN.
*   **Negation Logic**: Identifies n-grams that are performing poorly relative to their associated ASIN's overall performance and suggests negation.
*   **Leaf Negation**: Ensures that only the most specific n-gram (e.g., trigram over bigram, bigram over unigram) is marked for negation to avoid over-negating broader terms.
*   **Excel Output**: Generates an Excel file with multiple sheets:
    *   `Full_Output`: All n-gram data with comments and negation flags.
    *   `Negate_Leaf_Summary`: A filtered list of only the leaf-level n-grams recommended for negation.

## Setup

### Prerequisites

*   Python 3.x
*   PostgreSQL database with Amazon Ads report tables.

### Environment Variables

Create a `.env` file in the root directory of the project with the following variables for database connection:
dbname=your_database_name
user=your_username
password=your_password
host=your_db_host
port=your_db_port


### Installation

1.  **Clone the repository (if applicable):**
    ```bash
    git clone <repository_url>
    cd <repository_directory>
    ```

2.  **Create a virtual environment (recommended):**
    ```bash
    python -m venv venv
    source venv/bin/activate  # On Windows: `venv\Scripts\activate`
    ```

3.  **Install the required packages:**
    ```bash
    pip install pandas numpy python-dotenv scikit-learn psycopg2-binary openpyxl
    ```

## Script Overview

The script `main.py` (assuming this is your file name) orchestrates the entire workflow:

1.  Loads database connection details from `.env`.
2.  Connects to the PostgreSQL database.
3.  Defines a set of `stop_words` to be ignored during n-gram analysis.
4.  Fetches search term and targeting data for a specified `tenant` and date range (last 30 days hardcoded for '2025-07-06' to '2025-08-05' in `load_data_from_db`).
5.  Cleans and summarizes the loaded data.
6.  Extracts ASINs from campaign names.
7.  Performs detailed n-gram analysis for each ASIN.
8.  Applies a sophisticated negation logic to identify underperforming n-grams.
9.  Generates an Excel output with the analysis results and negation recommendations.
10. Closes the database connection.

## Functions Explained

### `load_data_from_db`

*   **Purpose**: Loads the last 30 days of data for a specific tenant from a given PostgreSQL table.
*   **Inputs**:
    *   `table_name` (str): The name of the database table to query (e.g., `'amazon_ads_reports_searchtermreportdata'`).
    *   `connection` (psycopg2.extensions.connection): An active database connection object.
    *   `tenant_id` (str): The unique identifier for the tenant whose data is to be fetched.
*   **Output**:
    *   `pd.DataFrame`: A Pandas DataFrame containing the loaded data. Returns an empty DataFrame if no data is found or an error occurs.
*   **Steps**:
    1.  Constructs a SQL query to select all data from the specified `table_name` for the last 30 days (hardcoded dates currently) and a given `tenant_id`.
    2.  Executes the query using `pd.read_sql`.
    3.  Prints informational messages about data loading status, including the date range of the retrieved data.
    4.  Handles potential errors during data loading.

### `clean_and_deduplicate_data`

*   **Purpose**: Cleans and deduplicates a DataFrame.
*   **Inputs**:
    *   `df` (pd.DataFrame): The input DataFrame to clean.
*   **Output**:
    *   `pd.DataFrame`: The cleaned and deduplicated DataFrame.
*   **Steps**:
    1.  If an `'updated_at'` column exists, sorts the DataFrame by this column in descending order to keep the latest entries during deduplication.
    2.  Defines a list of `dedup_columns` to identify unique rows.
    3.  Drops duplicate rows based on these columns, keeping the first occurrence (which is the latest if sorted by `updated_at`).
    4.  Drops a predefined list of `columns_to_drop` (`'id'`, `'created_at'`, `'updated_at'`, `'report_id'`) if they exist.
    5.  Resets the DataFrame index.

### `summarize_data_db`

*   **Purpose**: Summarizes data by grouping specified columns and aggregating various metric columns.
*   **Inputs**:
    *   `df` (pd.DataFrame): The input DataFrame containing raw data.
    *   `group_by_columns` (List[str]): A list of column names to group the DataFrame by.
    *   `additional_columns` (List[str]): A list of columns to include from the *latest* date's data in the summarized DataFrame.
*   **Output**:
    *   `pd.DataFrame`: A summarized DataFrame with aggregated metrics.
*   **Steps**:
    1.  Groups the DataFrame by `group_by_columns` and calculates the sum of various performance metrics (impressions, clicks, cost, sales, purchases, units sold).
    2.  Identifies the latest date in the original DataFrame.
    3.  For each `additional_column`, it takes the value from the latest record and adds it to the summarized DataFrame.

### `extract_asin`

*   **Purpose**: Extracts the ASIN (Amazon Standard Identification Number) from the `campaign_name` column.
*   **Inputs**:
    *   `data` (pd.DataFrame): The input DataFrame, expected to have a `campaign_name` column.
*   **Output**:
    *   `pd.DataFrame`: The DataFrame with an added `ASIN` column.
*   **Steps**:
    1.  Applies a lambda function to the `campaign_name` column: if the campaign name is a string, it splits the string and takes the first word as the ASIN; otherwise, it assigns `None`.

### `summarize_data`

*   **Purpose**: Summarizes data at the ASIN level and calculates derived metrics like CPC, RPC, AOV, and Conversion.
*   **Inputs**:
    *   `data` (pd.DataFrame): The input DataFrame, expected to have an `ASIN` column and various metric columns.
*   **Output**:
    *   `pd.DataFrame`: A summarized DataFrame with ASIN-level aggregated and derived metrics.
*   **Steps**:
    1.  Groups the DataFrame by `ASIN` and sums relevant metric columns.
    2.  Calculates `Units` by combining `units_sold_other_sku_7d` and `units_sold_same_sku_30d`.
    3.  Calculates `CPC` (Cost Per Click), `RPC` (Revenue Per Click), `AOV` (Average Order Value), and `Conversion` rate, handling division by zero.

### `filter_data_sk`

*   **Purpose**: Filters the DataFrame to include only rows where the `ASIN` starts with 'B0' and the `search_term` does *not* start with 'b0'.
*   **Inputs**:
    *   `data` (pd.DataFrame): The input DataFrame, expected to have `ASIN` and `search_term` columns.
*   **Output**:
    *   `pd.DataFrame`: The filtered DataFrame.
*   **Steps**:
    1.  Filters rows where the `ASIN` column starts with 'B0' (case-sensitive).
    2.  Further filters the results to exclude rows where the `search_term` starts with 'b0' (case-sensitive).

### `update_ngram_metrics`

*   **Purpose**: Extracts n-grams (unigrams, bigrams, trigrams) from a series of terms and aggregates their associated metrics.
*   **Inputs**:
    *   `terms` (pd.Series): A Pandas Series containing the text terms (e.g., search terms).
    *   `ngram_range` (tuple): A tuple specifying the range of n-gram sizes (e.g., `(1,1)` for unigrams, `(2,2)` for bigrams).
    *   `metric_data` (pd.DataFrame): A DataFrame containing the performance metrics corresponding to each term.
    *   `ngram_type` (str): A string indicating the type of n-gram (e.g., 'unigram', 'bigram', 'trigram').
    *   `asin` (str): The ASIN associated with the current group of terms.
    *   `asin_ngram_metrics` (Dict): A nested dictionary to store aggregated n-gram metrics.
    *   `metrics` (List[str]): A list of metric column names to aggregate.
*   **Output**:
    *   `None`: This function updates the `asin_ngram_metrics` dictionary in place.
*   **Steps**:
    1.  Filters out empty or whitespace-only terms.
    2.  Initializes a `CountVectorizer` with the specified `ngram_range`, no stop words (script uses its own set later), and a token pattern for words.
    3.  Fits the vectorizer to the `terms_filtered` and transforms them into a matrix of n-gram counts.
    4.  Iterates through each row of the transformed matrix and each n-gram:
        *   If an n-gram is present in a term, it multiplies the term's metric values by the n-gram's count and adds them to the `asin_ngram_metrics` dictionary for the corresponding ASIN and n-gram type.
    5.  Includes error handling for cases where `CountVectorizer` might fail.

### `perform_ngram_analysis`

*   **Purpose**: Orchestrates the n-gram analysis for all ASINs in the filtered data.
*   **Inputs**:
    *   `data_filtered` (pd.DataFrame): The filtered DataFrame containing search term data.
    *   `metrics` (List[str]): A list of metric column names to aggregate.
*   **Output**:
    *   `Dict[str, Dict[str, Dict[str, Dict[str, float]]]`: A nested dictionary containing aggregated metrics for unigrams, bigrams, and trigrams, organized by ASIN.
*   **Steps**:
    1.  Initializes `asin_ngram_metrics` as a `defaultdict` to store the results.
    2.  Groups the `data_filtered` by `ASIN`.
    3.  For each ASIN group, it calls `update_ngram_metrics` three times: once for unigrams, once for bigrams, and once for trigrams.

### `apply_negation_logic`

*   **Purpose**: Adds a `Negate_Flag` column to the DataFrame based on a defined set of conditions related to clicks and ACOS (Advertising Cost of Sale) compared to the ASIN's overall performance.
*   **Inputs**:
    *   `df` (pd.DataFrame): The DataFrame to which the negation flag will be added.
    *   `data_summary` (pd.DataFrame): A DataFrame containing summary statistics for each ASIN.
*   **Output**:
    *   `pd.DataFrame`: The DataFrame with the `Negate_Flag` column.
*   **Steps**:
    1.  Precomputes conversion rates for each ASIN from `data_summary` and calculates an average conversion rate across all ASINs to use as a fallback.
    2.  Defines a `should_negate` helper function:
        *   Checks if `clicks` are greater than twice the inverse of the ASIN's conversion rate.
        *   Checks if `ACOS_Value` indicates "no sales" or is significantly lower (at least 30% better) than the ASIN's overall ACOS.
        *   Returns "NEGATE" if both conditions are met, otherwise "KEEP".
    3.  Applies the `should_negate` function to each row of the input DataFrame to populate the `Negate_Flag` column.

### `keep_only_leaf_negations`

*   **Purpose**: Refines the `Negate_Flag` to ensure that only the most specific n-gram (leaf node) is marked for negation. This prevents negating a broad term if a more specific version of it is also marked for negation.
*   **Inputs**:
    *   `df` (pd.DataFrame): The DataFrame with the `Negate_Flag` applied.
*   **Output**:
    *   `pd.DataFrame`: The DataFrame with refined `Negate_Flag` values.
*   **Steps**:
    1.  Iterates through each unique ASIN in the DataFrame.
    2.  **Handles Trigrams**: If a trigram is marked "NEGATE", it sets the `Negate_Flag` of its parent bigram and unigram (if they exist for the same ASIN) to "KEEP".
    3.  **Handles Bigrams**: If a bigram is marked "NEGATE" and no trigram child of that bigram is also "NEGATE", it sets the `Negate_Flag` of its parent unigram to "KEEP".

### `save_ngram_analysis`

*   **Purpose**: Formats the n-gram analysis results, applies negation logic, and saves them to a multi-sheet Excel file.
*   **Inputs**:
    *   `asin_ngram_metrics` (Dict): The aggregated n-gram metrics from `perform_ngram_analysis`.
    *   `data_summary` (pd.DataFrame): ASIN-level summary metrics.
    *   `output_path` (str): The file path for the output Excel file.
    *   `bulk_data` (pd.DataFrame): Combined keyword and expression targeting data (currently unused in the provided code snippet, but part of the signature).
    *   `target_acos` (float): The target ACOS value (currently unused, but part of the signature).
*   **Output**:
    *   `None`: Saves an Excel file to the specified `output_path`.
*   **Steps**:
    1.  **Iterates and Compiles Rows**:
        *   For each ASIN, retrieves its overall performance metrics (ACOS, CTR, Conversion).
        *   Iterates through unigrams, bigrams, and trigrams associated with the ASIN.
        *   Calculates ACOS, CTR, and Conversion for each n-gram.
        *   Generates comparison comments (`compare_metric` function) indicating how the n-gram's performance compares to the ASIN's overall performance.
        *   Appends a row to a list containing ASIN, n-gram type, comments, and raw metric values.
    2.  **Creates DataFrame**: Converts the list of rows into a Pandas DataFrame (`df_out`).
    3.  **Applies Negation**: Calls `apply_negation_logic` and `keep_only_leaf_negations` to add and refine the `Negate_Flag` column.
    4.  **Saves to Excel**:
        *   Creates an Excel file at `output_path`.
        *   **Sheet 1 (`Full_Output`)**: Saves `df_out` (with some columns dropped) to this sheet.
        *   **Sheet 2 (`Negate_Leaf_Summary`)**: Filters `df_out` to include only rows marked "NEGATE" and drops duplicates before saving to this sheet.
    5.  Prints a confirmation message.

### `main`

*   **Purpose**: The main entry point of the script, orchestrating the entire data loading, processing, and saving workflow.
*   **Inputs**:
    *   `None`
*   **Output**:
    *   `None`: Executes the script's logic.
*   **Steps**:
    1.  Checks for a successful database connection.
    2.  Defines `target_acos` and `tenant`.
    3.  Loads `amazon_ads_reports_searchtermreportdata`, `amazon_ads_reports_keywordtargetingdata`, and `amazon_ads_reports_expressiontargetingdata` using `load_data_from_db`, then cleans and summarizes them.
    4.  Combines `keyword_targeting_df` and `expression_targeting_df` into `bulk_data`.
    5.  Performs ASIN extraction and overall data summarization.
    6.  Filters the data using `filter_data_sk` to prepare for n-gram analysis.
    7.  Calls `perform_ngram_analysis` to get n-gram metrics.
    8.  Calls `save_ngram_analysis` to write the results to an Excel file.
    9.  Ensures the database connection is closed in a `finally` block.

## Usage

To run the script, ensure your `.env` file is configured and all dependencies are installed. Then, simply execute the `main.py` file:

```bash
python n_gram.py