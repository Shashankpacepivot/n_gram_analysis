import pandas as pd
import os
import numpy as np
from dotenv import load_dotenv
from sklearn.feature_extraction.text import CountVectorizer
from collections import defaultdict
from typing import Dict, List
import psycopg2
import warnings
from openpyxl.utils.dataframe import dataframe_to_rows
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")
# Suppress SQLAlchemy warnings from pd.read_sql
warnings.filterwarnings("ignore", message="pandas only supports SQLAlchemy connectable")
warnings.filterwarnings("ignore", category=UserWarning, module="pandas.io.sql")


# Load environment variables
load_dotenv()

# DB connection
dbname = os.getenv("dbname")
user = os.getenv("user")
password = os.getenv("password")
host = os.getenv("host")
port = os.getenv("port")
conn = psycopg2.connect(
            dbname=dbname,
            user=user,
            password=password,
            host=host,
            port=port
        )


stop_words = {
        'i', 'me', 'my', 'myself', 'we', 'our', 'ours', 'ourselves', 'you',
    "you're", "you've", "you'll", "you'd", 'your', 'yours', 'yourself',
    'yourselves', 'he', 'him', 'his', 'himself', 'she', "she's", 'her',
    'hers', 'herself', 'it', "it's", 'its', 'itself', 'they', 'them',
    'their', 'theirs', 'themselves', 'what', 'which', 'who', 'whom',
    'this', 'that', "that'll", 'these', 'those', 'am', 'is', 'are', 'was',
    'were', 'be', 'been', 'being', 'have', 'has', 'had', 'having', 'do',
    'does', 'did', 'doing', 'a', 'an', 'the', 'and', 'but', 'if', 'or',
    'because', 'as', 'until', 'while', 'of', 'at', 'by', 'for', 'with',
    'about', 'against', 'between', 'into', 'through', 'during', 'before',
    'after', 'above', 'below', 'to', 'from', 'up', 'down', 'in', 'out',
    'on', 'off', 'over', 'under', 'again', 'further', 'then', 'once',
    'here', 'there', 'when', 'where', 'why', 'how', 'all', 'any', 'both',
    'each', 'few', 'more', 'most', 'other', 'some', 'such', 'no', 'nor',
    'not', 'only', 'own', 'same', 'so', 'than', 'too', 'very', 's', 't',
    'can', 'will', 'just', 'don', "don't", 'should', "should've", 'now',
    'd', 'll', 'm', 'o', 're', 've', 'y', 'ain', 'aren', "aren't",
    'couldn', "couldn't", 'didn', "didn't", 'doesn', "doesn't", 'hadn',
    "hadn't", 'hasn', "hasn't", 'haven', "haven't", 'isn', "isn't",
    'ma', 'mightn', "mightn't", 'mustn', "mustn't", 'needn', "needn't",
    'shan', "shan't", 'shouldn', "shouldn't", 'wasn', "wasn't", 'weren',
    "weren't", 'won', "won't", 'wouldn', "wouldn't",'aa', 'bb', 'cc', 'dd', 'ee', 'ff', 'gg', 'hh', 'ii', 'jj',
    'kk', 'll', 'mm', 'nn', 'oo', 'pp', 'qq', 'rr', 'ss', 'tt',
    'uu', 'vv', 'ww', 'xx', 'yy', 'zz','AA', 'BB', 'CC', 'DD', 'EE', 'FF', 'GG', 'HH', 'II', 'JJ',
    'KK', 'LL', 'MM', 'NN', 'OO', 'PP', 'QQ', 'RR', 'SS', 'TT', 'UU', 'VV', 'WW', 'XX', 'YY', 'ZZ'
    '1', '2', '3', '4', '5', '6', '7', '8', '9', '0'
    }


def load_data_from_db(table_name: str, connection: psycopg2.extensions.connection, tenant_id: str) -> pd.DataFrame:
    """Load the last 30 days of data for a specific tenant."""
    date_column = "date"
    # print(f"Querying last 30 days of data from table: {table_name} for tenant_id: {tenant_id}...")

    try:
        query = f"""
            SELECT *
            FROM "{table_name}"
            WHERE "{date_column}" >= %s
            AND "{date_column}" <= %s
            AND "tenant_id" = %s
        """
        params = ('2025-07-06', '2025-08-05', tenant_id)
        # Print the dates for which data is being pulled
        
        df = pd.read_sql(query, connection, params=params)
        
        if df.empty:
            print(f"WARNING: No data found for tenant '{tenant_id}' in table '{table_name}'.")
        else:
            latest_date = df[date_column].max()
            earliest_date = df[date_column].min()
            # print(f"Successfully loaded {len(df)} rows from {table_name} for tenant '{tenant_id}'.")
            print(f"Data ranges from {earliest_date.strftime('%Y-%m-%d')} to {latest_date.strftime('%Y-%m-%d')}.")
            
        return df

    except Exception as e:
        print(f"ERROR: Failed to load data for tenant '{tenant_id}' from table '{table_name}'.")
        print(f"Reason: {e}")
        print("HINT: Please check if the 'date_column' variable in the 'load_data_from_db' function is set correctly.")
        return pd.DataFrame()


def clean_and_deduplicate_data(df: pd.DataFrame) -> pd.DataFrame:
    """Clean and deduplicate the DataFrame."""
    if 'updated_at' in df.columns:
        df = df.sort_values(by='updated_at', ascending=False)
    else:
        print("WARNING: 'updated_at' column not found. Proceeding without sorting.")

    dedup_columns = [
        'date',
        'keyword',
        'campaign_name',
        'campaign_id',
        'ad_group_id',
        'ad_group_name',
        'match_type',
        'search_term'
    ]
    available_dedup_columns = [col for col in dedup_columns if col in df.columns]
    if available_dedup_columns:
        df = df.drop_duplicates(subset=available_dedup_columns, keep='first')
    else:
        print("WARNING: None of the specified deduplication columns were found.")

    columns_to_drop = ['id', 'created_at', 'updated_at', 'report_id']
    df = df.drop(columns=[col for col in columns_to_drop if col in df.columns])

    return df.reset_index(drop=True)

def summarize_data_db(df: pd.DataFrame, group_by_columns: List[str], additional_columns: List[str]) -> pd.DataFrame:
    """Summarize the data by grouping and aggregating."""
    str_df = df.groupby(group_by_columns).agg({
        "impressions": "sum",
        "clicks": "sum",
        "cost": "sum",
        "sales_7d": "sum",
        "sales_14d": "sum",
        "sales_30d": "sum",
        "purchases_14d": "sum",
        "purchases_1d": "sum",
        "purchases_30d": "sum",
        "purchases_7d": "sum",
        "purchases_same_sku_30d": "sum",
        "sales_1d": "sum",
        "sales_other_sku_7d": "sum",
        "units_sold_clicks_30d": "sum",
        "units_sold_other_sku_7d": "sum",
        "units_sold_same_sku_30d": "sum",
    }).reset_index()

    latest_date = df["date"].max()
    latest_data = df[df["date"] == latest_date]

    for column in additional_columns:
        if column in latest_data.columns:
            str_df[column] = latest_data[column].iloc[0]
    return str_df

def extract_asin(data: pd.DataFrame) -> pd.DataFrame:
    data["ASIN"] = data["campaign_name"].apply(lambda x: x.split()[0] if isinstance(x, str) else None)
    return data

def summarize_data(data: pd.DataFrame) -> pd.DataFrame:
    data_summary = data.groupby("ASIN").agg({
        "impressions": "sum",
        "clicks": "sum",
        "cost": "sum",
        "sales_30d": "sum",
        "purchases_30d": "sum",
        "units_sold_other_sku_7d": "sum",
        "units_sold_same_sku_30d": "sum"
    }).reset_index()
    
    data_summary["Units"] = data_summary["units_sold_other_sku_7d"] + data_summary["units_sold_same_sku_30d"]
    data_summary["CPC"] = data_summary["cost"] / data_summary["clicks"]
    data_summary["RPC"] = data_summary["sales_30d"] / data_summary["clicks"]
    data_summary["AOV"] = data_summary["sales_30d"] / data_summary["Units"]
    data_summary["Conversion"] = data_summary["purchases_30d"] / data_summary["clicks"]
    return data_summary
def filter_data_sk(data: pd.DataFrame) -> pd.DataFrame:
    """Filter rows based on ASIN starting with 'B0'."""
    filtered_data = data[data['ASIN'].str.startswith('B0', na=False)]
    filtered_data = filtered_data[~filtered_data['search_term'].str.startswith('b0', na=False)]
    return filtered_data
def update_ngram_metrics(
    terms: pd.Series, 
    ngram_range: tuple, 
    metric_data: pd.DataFrame, 
    ngram_type: str, 
    asin: str, 
    asin_ngram_metrics: Dict[str, Dict[str, Dict[str, Dict[str, float]]]],
    metrics: List[str]
) -> None:
    valid_mask = terms.str.strip().str.len() > 0
    if not valid_mask.any():
        print(f"Warning: No valid terms found for ASIN {asin} with {ngram_type}")
        return

    terms_filtered = terms[valid_mask]
    metric_data_filtered = metric_data[valid_mask]
    vectorizer = CountVectorizer(
        ngram_range=ngram_range,
        stop_words=None,
        token_pattern=r"(?u)\b\w+\b",
        min_df=1
    )

    try:
        X = vectorizer.fit_transform(terms_filtered)
        ngram_terms = vectorizer.get_feature_names_out()
        
        for row_idx, ngram_counts in enumerate(X):
            row_data = metric_data_filtered.iloc[row_idx]
            for idx, ngram in enumerate(ngram_terms):
                count = ngram_counts[0, idx]
                if count > 0:
                    for metric in metrics:
                        asin_ngram_metrics[asin][ngram_type][ngram][metric] += row_data[metric] * count
    except ValueError as e:
        print(f"Warning: Could not process {ngram_type} for ASIN {asin}: {str(e)}")

def perform_ngram_analysis(data_filtered: pd.DataFrame, metrics: List[str]) -> Dict[str, Dict[str, Dict[str, Dict[str, float]]]]:
    """Perform n-gram analysis on filtered data."""
    asin_ngram_metrics = defaultdict(lambda: {
        'unigram': defaultdict(lambda: {metric: 0 for metric in metrics}),
        'bigram': defaultdict(lambda: {metric: 0 for metric in metrics}),
        'trigram': defaultdict(lambda: {metric: 0 for metric in metrics}),
    })

    for asin, group in data_filtered.groupby('ASIN'):
        update_ngram_metrics(group['search_term'], (1, 1), group[metrics], 'unigram', asin, asin_ngram_metrics, metrics)
        update_ngram_metrics(group['search_term'], (2, 2), group[metrics], 'bigram', asin, asin_ngram_metrics, metrics)
        update_ngram_metrics(group['search_term'], (3, 3), group[metrics], 'trigram', asin, asin_ngram_metrics, metrics)
    
    return asin_ngram_metrics

def apply_negation_logic(df, data_summary):
    """
    Adds a Negate_Flag column based on:
    - Clicks > (2 * (1 / ASIN_Conversion))
    - AND (ACOS == no sales OR ACOS <= ASIN_ACOS - 30%)
    If ASIN conversion is 0, uses average conversion from all ASINs.
    """

    # Step 1 — Precompute ASIN conversion and average conversion
    asin_conversion_map = {}
    all_conversions = []

    for _, row in data_summary.iterrows():
        conv_val = row["purchases_30d"] / row["clicks"] if row["clicks"] > 0 else 0
        asin_conversion_map[row["ASIN"]] = conv_val
        if conv_val > 0:
            all_conversions.append(conv_val)

    avg_conversion = sum(all_conversions) / len(all_conversions) if all_conversions else 0

    # Step 2 — Negation logic
    def should_negate(asin, clicks, acos_val):
        asin_conv = asin_conversion_map.get(asin, 0)
        asin_conv = asin_conv if asin_conv > 0 else avg_conversion
        if asin_conv == 0:
            return "KEEP"  # avoid div/0

        asin_row = data_summary[data_summary["ASIN"] == asin]
        if asin_row.empty:
            return "KEEP"
        asin_acos = asin_row["cost"].values[0] / asin_row["sales_30d"].values[0] if asin_row["sales_30d"].values[0] > 0 else float('inf')

        if clicks > (2 * (1 / asin_conv)):
            if acos_val == float('inf') or acos_val <= (asin_acos * 0.7):
                return "NEGATE"
        return "KEEP"

    # Step 3 — Apply
    df["Negate_Flag"] = df.apply(
        lambda row: should_negate(row["ASIN"], row["clicks"], row["ACOS_Value"]),
        axis=1
    )

    return df


def keep_only_leaf_negations(df):
    """
    Ensures only leaf nodes are marked NEGATE.
    If a trigram is NEGATE, its parent bigram & unigram are KEEP.
    If a bigram is NEGATE (and no trigram child is), its unigram is KEEP.
    """
    df = df.copy()

    for asin in df["ASIN"].unique():
        asin_df = df[df["ASIN"] == asin]

        # 1️⃣ Handle trigrams
        trig_neg = asin_df[(asin_df["Negate_Flag"] == "NEGATE") & (asin_df["tri"].notna()) & (asin_df["tri"] != "")]["tri"]
        for tri in trig_neg:
            tri_words = tri.split()
            if len(tri_words) < 2:
                continue  # skip malformed trigrams

            bi_candidate = " ".join(tri_words[:2])
            uni_candidate = tri_words[0]

            df.loc[(df["ASIN"] == asin) & (df["bi"] == bi_candidate), "Negate_Flag"] = "KEEP"
            df.loc[(df["ASIN"] == asin) & (df["uni"] == uni_candidate), "Negate_Flag"] = "KEEP"

        # 2️⃣ Handle bigrams with no trigram child
        bi_neg = asin_df[(asin_df["Negate_Flag"] == "NEGATE") & (asin_df["bi"].notna()) & (asin_df["bi"] != "")]["bi"]
        for bi in bi_neg:
            if len(bi.split()) < 1:
                continue  # skip malformed bigrams

            tri_child_neg = asin_df[
                (asin_df["tri"].notna()) &
                (asin_df["tri"].str.startswith(bi + " ")) &
                (asin_df["Negate_Flag"] == "NEGATE")
            ]
            if tri_child_neg.empty:
                uni_candidate = bi.split()[0]
                df.loc[(df["ASIN"] == asin) & (df["uni"] == uni_candidate), "Negate_Flag"] = "KEEP"

    return df

def save_ngram_analysis(
    asin_ngram_metrics, 
    data_summary, 
    output_path, 
    bulk_data, 
    target_acos
):
    metric_cols = ["impressions", "clicks", "cost", "sales_30d", "purchases_30d", "Units"]
    rows = []

    def compare_metric(keyword_val, asin_val, is_acos=False):
        """Return comparison comment string."""
        if is_acos and keyword_val == float('inf'):
            return "no sales"
        if asin_val == 0:
            return "ASIN metric is zero"
        diff_pct = ((keyword_val - asin_val) / asin_val) * 100
        if diff_pct > 0:
            return f"+{abs(diff_pct):.1f}%"
        elif diff_pct < 0:
            return f"-{abs(diff_pct):.1f}%"
        else:
            return "same as ASIN"

    for asin, ngram_data in asin_ngram_metrics.items():
        asin_row = data_summary[data_summary["ASIN"] == asin]
        if asin_row.empty:
            continue

        # ASIN-level metrics
        asin_impr = asin_row["impressions"].values[0]
        asin_clicks = asin_row["clicks"].values[0]
        asin_cost = asin_row["cost"].values[0]
        asin_sales = asin_row["sales_30d"].values[0]
        asin_purchases = asin_row["purchases_30d"].values[0]

        asin_acos = asin_cost / asin_sales if asin_sales > 0 else float('inf')
        asin_ctr = asin_clicks / asin_impr if asin_impr > 0 else 0
        asin_conv = asin_purchases / asin_clicks if asin_clicks > 0 else 0

        visited_bi = set()
        visited_tri = set()

        # 1️⃣ Grouped by root unigrams
        for unigram, metrics in ngram_data['unigram'].items():
            if unigram.lower() in stop_words or any(ch.isdigit() for ch in unigram):
                continue

            impr = metrics["impressions"]
            clicks = metrics["clicks"]
            cost = metrics["cost"]
            sales = metrics["sales_30d"]
            purchases = metrics["purchases_30d"]

            acos = cost / sales if sales > 0 else float('inf')
            ctr = clicks / impr if impr > 0 else 0
            conv = purchases / clicks if clicks > 0 else 0

            rows.append([asin, unigram, "", "",
                         compare_metric(acos, asin_acos, is_acos=True), acos,
                         compare_metric(ctr, asin_ctr), ctr,
                         compare_metric(conv, asin_conv), conv] +
                        [metrics[m] for m in metric_cols])

            # Child bigrams
            for bigram, big_metrics in ngram_data['bigram'].items():
                if unigram in bigram.split():
                    visited_bi.add(bigram)
                    impr_b = big_metrics["impressions"]
                    clicks_b = big_metrics["clicks"]
                    cost_b = big_metrics["cost"]
                    sales_b = big_metrics["sales_30d"]
                    purchases_b = big_metrics["purchases_30d"]

                    acos_b = cost_b / sales_b if sales_b > 0 else float('inf')
                    ctr_b = clicks_b / impr_b if impr_b > 0 else 0
                    conv_b = purchases_b / clicks_b if clicks_b > 0 else 0

                    rows.append([asin, "", bigram, "",
                                 compare_metric(acos_b, asin_acos, is_acos=True), acos_b,
                                 compare_metric(ctr_b, asin_ctr), ctr_b,
                                 compare_metric(conv_b, asin_conv), conv_b] +
                                [big_metrics[m] for m in metric_cols])

                    # Child trigrams
                    for trigram, tri_metrics in ngram_data['trigram'].items():
                        if bigram in trigram:
                            visited_tri.add(trigram)
                            impr_t = tri_metrics["impressions"]
                            clicks_t = tri_metrics["clicks"]
                            cost_t = tri_metrics["cost"]
                            sales_t = tri_metrics["sales_30d"]
                            purchases_t = tri_metrics["purchases_30d"]

                            acos_t = cost_t / sales_t if sales_t > 0 else float('inf')
                            ctr_t = clicks_t / impr_t if impr_t > 0 else 0
                            conv_t = purchases_t / clicks_t if clicks_t > 0 else 0

                            rows.append([asin, "", "", trigram,
                                         compare_metric(acos_t, asin_acos, is_acos=True), acos_t,
                                         compare_metric(ctr_t, asin_ctr), ctr_t,
                                         compare_metric(conv_t, asin_conv), conv_t] +
                                        [tri_metrics[m] for m in metric_cols])

        # 2️⃣ Orphan bigrams
        for bigram, big_metrics in ngram_data['bigram'].items():
            if bigram not in visited_bi:
                if all(word.lower() in stop_words for word in bigram.split()):
                    continue
                impr_b = big_metrics["impressions"]
                clicks_b = big_metrics["clicks"]
                cost_b = big_metrics["cost"]
                sales_b = big_metrics["sales_30d"]
                purchases_b = big_metrics["purchases_30d"]

                acos_b = cost_b / sales_b if sales_b > 0 else float('inf')
                ctr_b = clicks_b / impr_b if impr_b > 0 else 0
                conv_b = purchases_b / clicks_b if clicks_b > 0 else 0

                rows.append([asin, "", bigram, "",
                             compare_metric(acos_b, asin_acos, is_acos=True), acos_b,
                             compare_metric(ctr_b, asin_ctr), ctr_b,
                             compare_metric(conv_b, asin_conv), conv_b] +
                            [big_metrics[m] for m in metric_cols])

        # 3️⃣ Orphan trigrams
        for trigram, tri_metrics in ngram_data['trigram'].items():
            if trigram not in visited_tri:
                if all(word.lower() in stop_words for word in trigram.split()):
                    continue
                impr_t = tri_metrics["impressions"]
                clicks_t = tri_metrics["clicks"]
                cost_t = tri_metrics["cost"]
                sales_t = tri_metrics["sales_30d"]
                purchases_t = tri_metrics["purchases_30d"]

                acos_t = cost_t / sales_t if sales_t > 0 else float('inf')
                ctr_t = clicks_t / impr_t if impr_t > 0 else 0
                conv_t = purchases_t / clicks_t if clicks_t > 0 else 0

                rows.append([asin, "", "", trigram,
                             compare_metric(acos_t, asin_acos, is_acos=True), acos_t,
                             compare_metric(ctr_t, asin_ctr), ctr_t,
                             compare_metric(conv_t, asin_conv), conv_t] +
                            [tri_metrics[m] for m in metric_cols])

    # Build DataFrame with comment + raw columns
    df_out = pd.DataFrame(rows, columns=[
        "ASIN", "uni", "bi", "tri",
        "ACOS_Comment", "ACOS_Value",
        "CTR_Comment", "CTR_Value",
        "Conversion_Comment", "Conversion_Value"
    ] + metric_cols)

    # Apply negation logic
    df_out = apply_negation_logic(df_out, data_summary)
    df_out = keep_only_leaf_negations(df_out)

    # Save main sheet
    df_export = df_out.drop(columns=["ACOS_Value", "CTR_Value", "Conversion_Value"])
    df_export.to_excel(output_path, index=False)
    

    # Save to Excel
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
    # Sheet 1: full output without _Value columns
        df_export = df_out.drop(columns=["ACOS_Value", "CTR_Value", "Conversion_Value"])
        df_export.to_excel(writer, sheet_name="Full_Output", index=False)

        # Sheet 2: leaf-level negations
        neg_df = df_export[df_export["Negate_Flag"] == "NEGATE"].drop_duplicates(subset=["ASIN", "uni", "bi", "tri"])
        neg_df.to_excel(writer, sheet_name="Negate_Leaf_Summary", index=False)

    print(f"Saved keyword performance comparison to {output_path} with 2 sheets")





def main():
    # MODIFIED: The main function now orchestrates loading from the database
    
    if conn is None:
        print("Exiting script due to database connection failure.")
        return

    try:
        # 1. Define constants
        target_acos = 0.2

        tenant = "58628e55-27c4-4517-b674-ceb90aec5b67"
        
        # 2. Load data from database tables
        data = load_data_from_db('amazon_ads_reports_searchtermreportdata', conn, tenant)
        data = clean_and_deduplicate_data(data)
        data = summarize_data_db(data, ["campaign_id", "ad_group_id", "campaign_name", "ad_group_name", "keyword", "keyword_id", "match_type", "search_term"], [
        "report_id", "tenant_id", "campaign_budget_amount", "campaign_budget_currency_code", "campaign_budget_type", "campaign_status", "portfolio_id"
        ])
        
        keyword_targeting_df = load_data_from_db('amazon_ads_reports_keywordtargetingdata', conn, tenant)
        keyword_targeting_df = clean_and_deduplicate_data(keyword_targeting_df)
        keyword_targeting_df = summarize_data_db(keyword_targeting_df, ["campaign_id", "ad_group_id", "campaign_name", "ad_group_name", "keyword", "keyword_id", "match_type"], [
        "report_id", "tenant_id", "campaign_budget_amount", "campaign_budget_currency_code", "campaign_budget_type", "campaign_status", "portfolio_id"
        ])
        expression_targeting_df = load_data_from_db('amazon_ads_reports_expressiontargetingdata', conn, tenant)
        expression_targeting_df = clean_and_deduplicate_data(expression_targeting_df)
        expression_targeting_df = summarize_data_db(expression_targeting_df, ["campaign_id", "ad_group_id", "campaign_name", "ad_group_name", "keyword", "keyword_id", "match_type", "targeting"], [
        "report_id", "tenant_id", "campaign_budget_amount", "campaign_budget_currency_code", "campaign_budget_type", "campaign_status", "portfolio_id"
        ])

        # Check if data loading was successful
        if data is None or keyword_targeting_df is None or expression_targeting_df is None:
            print("One or more tables failed to load. Aborting analysis.")
            return

        data["Units"] = data["units_sold_other_sku_7d"] + data["units_sold_same_sku_30d"]


        # NEW: Combine the two targeting tables into one "bulk_data" DataFrame
        # This replaces loading from the 'Sponsored Products Campaigns' sheet
        bulk_data = pd.concat([keyword_targeting_df, expression_targeting_df], ignore_index=True)

        # 3. Preprocess and summarize data (no changes here)
        data = extract_asin(data)
        data_summary = summarize_data(data)

        # 4. Filter data and define metrics (no changes here)
        filtered_data_sk = filter_data_sk(data)
        metrics = ['impressions', 'clicks', 'cost', 'sales_30d', 'purchases_30d', 'Units']
        
        # 5. Perform n-gram analysis (no changes here)
        asin_ngram_metrics_sk = perform_ngram_analysis(filtered_data_sk, metrics)
        
        # 6. Save results (no changes here, just using the new bulk_data)
        output_path_sk = 'ngram_analysis.xlsx'

        save_ngram_analysis(asin_ngram_metrics_sk, data_summary, output_path_sk, bulk_data, target_acos)
        
        print(f"N-gram analysis by ASIN completed. Results saved to '{output_path_sk}'.")

    finally:
        # Ensure the database connection is closed
        if conn:
            conn.close()
            print("Database connection closed.")


# Execute the script
if __name__ == "__main__":
    main()
