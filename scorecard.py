import pyodbc
import pandas as pd
from pathlib import Path
from datetime import datetime
import logging
import os
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email import encoders
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# Create logs folder if it doesn't exist
os.makedirs('logs', exist_ok=True)
os.makedirs('reports', exist_ok=True)

# Set up logging
logging.basicConfig(
    filename='logs/scorecard_log.txt',
    level=logging.INFO,
    format='%(asctime)s — %(levelname)s — %(message)s'
)

# Database connection
def get_connection():
    conn = pyodbc.connect(
        'Driver={ODBC Driver 17 for SQL Server};'
        'Server=<server_name>;'
        'Database=<database_name>;'
        'UID=<username>;'
        'PWD=<password>;'
    )
    return conn
# Load SQL query from file
def load_query(filename):
    query = Path(f'queries/{filename}').read_text()
    return query

# Pull data from database into pandas DataFrame
def get_productivity_data(conn):
    query = load_query('provider_productivity.sql')
    df = pd.read_sql_query(query, conn)
    return df
# Calculate metrics
def calculate_metrics(df):
    
    # Add wRVU target per provider (example target - would come from a reference table)
    wrvu_target = 150
    
    # Calculate attainment percentage
    df['attainment_pct'] = (
        df['total_wrvus'] / wrvu_target * 100
    ).round(1)
    
    # Calculate month over month change
    df['mom_change'] = df['total_wrvus'].diff()
    
    # Flag providers below 80% attainment
    df['status'] = df['attainment_pct'].apply(
        lambda x: 'Below Target' if x < 80 
        else 'On Track' if x < 95 
        else 'Above Target'
    )
    
    return df
# Build formatted Excel output
def build_excel(df):
    
    # Create workbook
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Provider Productivity"
    
    # Define headers
    headers = [
        'Provider', 
        'Clinic', 
        'Year',
        'Month',
        'Visit Count', 
        'Total wRVUs', 
        'Attainment %',
        'MoM Change',
        'Status'
    ]
    
    # Define colors
    HEADER_COLOR = "2E5090"    # Dark blue
    BELOW_TARGET = "FFCCCC"   # Light red
    ON_TRACK = "FFFF99"       # Light yellow
    ABOVE_TARGET = "CCFFCC"   # Light green
    
    # Write headers
    for col_num, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_num, value=header)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(
            fill_type="solid", 
            fgColor=HEADER_COLOR
        )
        cell.alignment = Alignment(horizontal='center')
    
    # Write data rows
    for row_num, row in df.iterrows():
        values = [
            row['PROV_NAME'],
            row['clinic_name'],
            row['visit_year'],
            row['visit_month'],
            row['visit_count'],
            row['total_wrvus'],
            row['attainment_pct'],
            row['mom_change'],
            row['status']
        ]
        
        # Determine row color based on status
        if row['status'] == 'Below Target':
            row_color = BELOW_TARGET
        elif row['status'] == 'On Track':
            row_color = ON_TRACK
        else:
            row_color = ABOVE_TARGET
            
        # Write each cell with color
        for col_num, value in enumerate(values, 1):
            cell = ws.cell(
                row=row_num + 2, 
                column=col_num, 
                value=value
            )
            cell.fill = PatternFill(
                fill_type="solid", 
                fgColor=row_color
            )
    
    # Auto fit column widths
    for col in ws.columns:
        max_length = max(
            len(str(cell.value or "")) 
            for cell in col
        )
        ws.column_dimensions[
            get_column_letter(col[0].column)
        ].width = max_length + 4
    
    # Save file with month year in filename
    report_month = datetime.now().strftime("%Y_%m")
    output_path = f"reports/Monthly_Scorecard_{report_month}.xlsx"
    wb.save(output_path)
    
    logging.info(f"Excel file saved: {output_path}")
    
    return output_path
# Send email with report attached
def send_email(output_path):
    
    # Distribution list
    DISTRIBUTION_LIST = [
        '<recipient1@email.com>',
        '<recipient2@email.com>'
    ]
    
    # Email details
    report_month = datetime.now().strftime("%B %Y")
    subject = f"Monthly Operational Scorecard — {report_month}"
    body = f"""Team,

Please find attached the Monthly Operational Scorecard for {report_month}.

This report covers:
- Provider Productivity (wRVU attainment vs. target)
- Access to Care (wait times and no-show rates)
- Referral Completion Rate
- Telehealth Utilization

Providers highlighted in red are below 80% wRVU attainment.
Providers highlighted in yellow are between 80-95% attainment.
Providers highlighted in green are above 95% attainment.

Questions or discrepancies — please reply to this email.

Analytics Team
"""

    # Build email
    msg = MIMEMultipart()
    msg['From'] = '<sender@email.com>'
    msg['To'] = ', '.join(DISTRIBUTION_LIST)
    msg['Subject'] = subject
    msg.attach(MIMEText(body, 'plain'))

    # Attach Excel file
    with open(output_path, 'rb') as f:
        part = MIMEBase('application', 'octet-stream')
        part.set_payload(f.read())
        encoders.encode_base64(part)
        part.add_header(
            'Content-Disposition',
            f'attachment; filename="{output_path}"'
        )
        msg.attach(part)

    # Send via SMTP
    with smtplib.SMTP('<smtp_server>') as server:
        server.sendmail(
            msg['From'],
            DISTRIBUTION_LIST,
            msg.as_string()
        )
    
    logging.info(f"Scorecard emailed to {len(DISTRIBUTION_LIST)} recipients")
# Main function - runs the full pipeline
def main():
    try:
        logging.info("Starting monthly scorecard generation")
        
        # Step 1 - Connect to database
        logging.info("Connecting to database")
        conn = get_connection()
        
        # Step 2 - Pull data
        logging.info("Pulling provider productivity data")
        df = get_productivity_data(conn)
        
        # Validate data - check if DataFrame is empty
        if df.empty:
            logging.error("Query returned no data - check database connection and filters")
            return
        
        logging.info(f"Data pulled successfully - {len(df)} rows returned")
        
        # Step 3 - Calculate metrics
        logging.info("Calculating metrics")
        df = calculate_metrics(df)
        
        # Step 4 - Build Excel output
        logging.info("Building Excel output")
        output_path = build_excel(df)
        
        # Step 5 - Send email
        logging.info("Sending email")
        send_email(output_path)
        
        logging.info("Scorecard completed successfully")
        
    except Exception as e:
        logging.error(f"Scorecard generation failed: {str(e)}")
        print(f"Error: {str(e)}")

# Run the script
if __name__ == "__main__":
    main()
