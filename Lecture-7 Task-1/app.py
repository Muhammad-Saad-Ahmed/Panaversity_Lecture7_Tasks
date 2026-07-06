import pandas as pd
import numpy as np
import os

# =========================================================================
# CONFIGURATION
# =========================================================================
INPUT_FILE_PATH = "D:/hackthaon/PANAVERSITY/PO-101/Task-7/Lecture-7 Task-1/Wallet.xlsx"
OUTPUT_HTML_PATH = "D:/hackthaon/PANAVERSITY/PO-101/Task-7/Lecture-7 Task-1/Wallet_Analysis_Report.html"
# =========================================================================

def generate_html_dashboard(file_path, output_path):
    print(f"Reading data from {file_path}...")
    if not os.path.exists(file_path):
        print(f"Error: {file_path} not found.")
        return
        
    try:
        df = pd.read_excel(file_path, sheet_name=0)
    except Exception as e:
        print(f"Error reading Excel: {e}")
        return

    # Standardize column headers
    df.columns = [col.strip().lower() for col in df.columns]
    col_mapping = {'date': 'date', 'description': 'description', 'amount': 'amount'}
    df = df.rename(columns=col_mapping)
    
    df['date'] = pd.to_datetime(df['date'], errors='coerce')
    df['amount'] = pd.to_numeric(df['amount'], errors='coerce')
    df = df.dropna(subset=['date', 'amount']).sort_values(by='date')

    # Financial Metrics Calculations
    total_raw = df['amount'].sum()
    is_duplicate = df.duplicated(subset=['date', 'description', 'amount'], keep='first')
    
    df_duplicates = df[is_duplicate].copy()
    df_cleaned = df[~is_duplicate].copy()
    
    total_cleaned = df_cleaned['amount'].sum()
    total_leakage = df_duplicates['amount'].sum()

    # Aggregations for Charts
    df['month'] = df['date'].dt.to_period('M').astype(str)
    df_cleaned['month'] = df_cleaned['date'].dt.to_period('M').astype(str)
    
    # Month-wise analysis
    month_raw = df.groupby('month')['amount'].sum().to_dict()
    month_clean = df_cleaned.groupby('month')['amount'].sum().to_dict()
    months = sorted(list(set(df['month'])))
    
    raw_month_values = [month_raw.get(m, 0) for m in months]
    clean_month_values = [month_clean.get(m, 0) for m in months]

    # Category Breakdown (Cleaned)
    cat_breakdown = df_cleaned.groupby('description')['amount'].sum().sort_values(ascending=False).to_dict()
    cat_labels = list(cat_breakdown.keys())
    cat_values = list(cat_breakdown.values())

    # Build HTML rows for tables
    table_rows_clean = ""
    for _, row in df_cleaned.iterrows():
        table_rows_clean += f"""
        <tr class="border-b hover:bg-gray-50 text-gray-700">
            <td class="px-6 py-4">{row['date'].strftime('%Y-%m-%d')}</td>
            <td class="px-6 py-4 font-medium text-gray-900">{row['description']}</td>
            <td class="px-6 py-4 text-right font-semibold text-green-600">${row['amount']:,.2f}</td>
        </tr>
        """

    table_rows_dup = ""
    for _, row in df_duplicates.iterrows():
        table_rows_dup += f"""
        <tr class="bg-red-50 border-b hover:bg-red-100 text-red-900">
            <td class="px-6 py-4 font-medium">{row['date'].strftime('%Y-%m-%d')}</td>
            <td class="px-6 py-4 font-bold">{row['description']}</td>
            <td class="px-6 py-4 text-right font-black text-red-600">${row['amount']:,.2f}</td>
            <td class="px-6 py-4 text-center"><span class="px-2 py-1 text-xs font-semibold bg-red-200 text-red-800 rounded-full">Duplicate</span></td>
        </tr>
        """

    # HTML & CSS Blueprint Generation
    html_content = f"""<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Wallet Expense Analytics Dashboard</title>
    <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
    <script src="https://cdn.tailwindcss.com"></script>
</head>
<body class="bg-gray-100 font-sans antialiased pb-12">

    <!-- Navbar -->
    <nav class="bg-indigo-900 shadow-lg text-white px-8 py-4 mb-8 flex justify-between items-center">
        <div>
            <h1 class="text-2xl font-black tracking-wider">WALLET ANALYTICS</h1>
            <p class="text-xs text-indigo-200">Automated Audit & Expense Framework</p>
        </div>
        <span class="bg-indigo-700 px-4 py-2 rounded-lg font-mono text-sm">Target File: {file_path}</span>
    </nav>

    <div class="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8">

        <!-- KPI Metrics Grid -->
        <div class="grid grid-cols-1 md:grid-cols-3 gap-6 mb-8">
            <div class="bg-white p-6 rounded-xl shadow-sm border border-gray-200 flex flex-col justify-between">
                <span class="text-gray-500 font-bold uppercase tracking-wider text-sm">Total Raw Expenses</span>
                <span class="text-3xl font-black text-gray-900 mt-2">${total_raw:,.2f}</span>
                <span class="text-xs text-gray-400 mt-2">Unfiltered transactions count</span>
            </div>
            <div class="bg-white p-6 rounded-xl shadow-sm border border-gray-200 flex flex-col justify-between">
                <span class="text-emerald-600 font-bold uppercase tracking-wider text-sm">Clean Financial Base</span>
                <span class="text-3xl font-black text-emerald-600 mt-2">${total_cleaned:,.2f}</span>
                <span class="text-xs text-emerald-500 mt-2">Actual spend after duplicate removal</span>
            </div>
            <div class="bg-white p-6 rounded-xl shadow-sm border-2 border-red-300 bg-red-50/50 flex flex-col justify-between">
                <span class="text-red-600 font-bold uppercase tracking-wider text-sm">Financial Leakage</span>
                <span class="text-3xl font-black text-red-600 mt-2">${total_leakage:,.2f}</span>
                <span class="text-xs text-red-500 font-semibold mt-2">⚠️ High risk double-billing instances</span>
            </div>
        </div>

        <!-- Charts Row -->
        <div class="grid grid-cols-1 lg:grid-cols-2 gap-8 mb-8">
            <!-- Month-on-Month Trends -->
            <div class="bg-white p-6 rounded-xl shadow-sm border border-gray-200">
                <h3 class="text-lg font-bold text-gray-800 mb-4">Month-Wise Audit (Raw vs Clean)</h3>
                <div class="relative h-64">
                    <canvas id="trendChart"></canvas>
                </div>
            </div>
            <!-- Category Clean Allocation -->
            <div class="bg-white p-6 rounded-xl shadow-sm border border-gray-200">
                <h3 class="text-lg font-bold text-gray-800 mb-4">Clean Expense Breakdown (Where Money Went)</h3>
                <div class="relative h-64 flex justify-center">
                    <canvas id="categoryChart"></canvas>
                </div>
            </div>
        </div>

        <!-- Section: Duplicates Alert Tables -->
        {" " if total_leakage == 0 else f'''
        <div class="bg-white rounded-xl shadow-sm border border-red-200 overflow-hidden mb-8">
            <div class="bg-red-600 px-6 py-4 text-white flex justify-between items-center">
                <h3 class="text-lg font-extrabold tracking-wide">🚨 ACTION REQUIRED: Flagged Duplicates</h3>
                <span class="bg-red-800 text-xs px-3 py-1 font-mono rounded-full">Leakage Value: ${total_leakage:,.2f}</span>
            </div>
            <div class="overflow-x-auto">
                <table class="w-full text-left border-collapse">
                    <thead class="bg-red-100 text-red-900 text-xs uppercase font-bold tracking-wider">
                        <tr>
                            <th class="px-6 py-3">Transaction Date</th>
                            <th class="px-6 py-3">Description</th>
                            <th class="px-6 py-3 text-right">Duplicate Amount</th>
                            <th class="px-6 py-3 text-center">Status Flag</th>
                        </tr>
                    </thead>
                    <tbody>
                        {table_rows_dup}
                    </tbody>
                </table>
            </div>
        </div>
        '''}

        <!-- Section: Cleaned Financial Ledger Ledger -->
        <div class="bg-white rounded-xl shadow-sm border border-gray-200 overflow-hidden">
            <div class="px-6 py-4 bg-gray-50 border-b border-gray-200 flex justify-between items-center">
                <h3 class="text-lg font-bold text-gray-800">Cleaned Transaction Database</h3>
                <span class="text-xs text-gray-500 font-medium">Showing valid non-repetitive records</span>
            </div>
            <div class="overflow-x-auto max-h-[500px] overflow-y-auto">
                <table class="w-full text-left border-collapse">
                    <thead class="bg-gray-100 text-gray-600 text-xs uppercase font-bold tracking-wider sticky top-0 bg-white shadow-xs">
                        <tr>
                            <th class="px-6 py-3">Date</th>
                            <th class="px-6 py-3">Description / Merchant</th>
                            <th class="px-6 py-3 text-right">Amount</th>
                        </tr>
                    </thead>
                    <tbody>
                        {table_rows_clean}
                    </tbody>
                </table>
            </div>
        </div>

    </div>

    <!-- Inject Chart Scripts -->
    <script>
        // 1. Trend Chart Configuration
        const ctxTrend = document.getElementById('trendChart').getContext('2d');
        new Chart(ctxTrend, {{
            type: 'bar',
            data: {{
                labels: {months},
                datasets: [
                    {{
                        label: 'Raw Ledger Total',
                        data: {raw_month_values},
                        backgroundColor: 'rgba(239, 68, 68, 0.3)',
                        borderColor: 'rgb(239, 68, 68)',
                        borderWidth: 1.5
                    }},
                    {{
                        label: 'Cleaned Target Total',
                        data: {clean_month_values},
                        backgroundColor: 'rgba(16, 185, 129, 0.8)',
                        borderColor: 'rgb(16, 185, 129)',
                        borderWidth: 1.5
                    }}
                ]
            }},
            options: {{
                responsive: true,
                maintainAspectRatio: false,
                scales: {{
                    y: {{ beginAtZero: true }}
                }}
            }}
        }});

        // 2. Category Pie Chart Configuration
        const ctxCat = document.getElementById('categoryChart').getContext('2d');
        new Chart(ctxCat, {{
            type: 'doughnut',
            data: {{
                labels: {cat_labels},
                datasets: [{{
                    data: {cat_values},
                    backgroundColor: [
                        '#312e81', '#3730a3', '#4338ca', '#4f46e5', '#6366f1',
                        '#818cf8', '#a5b4fc', '#c7d2fe', '#e0e7ff', '#f3f4f6',
                        '#475569', '#64748b', '#94a3b8', '#cbd5e1', '#e2e8f0'
                    ]
                }}]
            }},
            options: {{
                responsive: true,
                maintainAspectRatio: false,
                plugins: {{
                    legend: {{ display: false }}
                }}
            }}
        }});
    </script>
</body>
</html>
"""

    try:
        with open(output_path, 'w', encoding='utf-8') as f:
            f.write(html_content)
        print(f"[Success] Interactive HTML Dashboard generated successfully: '{output_path}'")
    except Exception as e:
        print(f"Error saving HTML dashboard file: {e}")

if __name__ == "__main__":
    generate_html_dashboard(INPUT_FILE_PATH, OUTPUT_HTML_PATH)