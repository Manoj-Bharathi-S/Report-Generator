# Excel Report Generator

This project is a simple analytics dashboard that allows you to load a CSV file, perform some basic analysis, and export the results to an Excel file, including a chart of the analysis.

## Prerequisites

- Python 3.x
- `pip` for installing packages

## Setup and Execution

1.  **Clone the repository and navigate to the project directory.**

2.  **Create a virtual environment:**

    ```bash
    python -m venv .venv
    ```

3.  **Activate the virtual environment:**

    -   On Windows:
        ```bash
        .\.venv\Scripts\activate
        ```
    -   On macOS/Linux:
        ```bash
        source .venv/bin/activate
        ```

4.  **Install the required dependencies:**

    The application uses `pandas` for data manipulation, `matplotlib` for plotting, and `openpyxl` for Excel file generation.

    ```bash
    pip install pandas matplotlib openpyxl
    ```

5.  **Generate the sample CSV data:**

    Run the `csv_gen.py` script to create a `sales_data.csv` file in the project directory.

    ```bash
    python csv_gen.py
    ```

6.  **Run the application:**

    Execute the `report_generator.py` script to launch the Excel Analytics Dashboard.

    ```bash
    python report_generator.py
    ```

## How to Use the Dashboard

1.  **Load CSV:** Click the "**📂 1. Load CSV**" button and select the `sales_data.csv` file you generated.
2.  **Configure Analysis:**
    -   Choose a column to "**Group By**" (e.g., 'Region').
    -   Select a column for the "**Calculate Value**" (e.g., 'Net Sales').
    -   Pick an "**Operation**" (e.g., 'Sum').
3.  **Generate Chart:** Click the "**GENERATE CHART**" button to see the analysis results.
4.  **Export to Excel:** Click the "**💾 3. Export Excel**" button to save the report. The report will include the data pivot table and the generated chart.
