from logging import root
import sqlite3
import pandas as pd
from tkinter import Tk, filedialog
import os
from datetime import datetime
import getpass
from openpyxl import load_workbook
from openpyxl.styles import Protection, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation




DB_NAME = "Resuredb 1.db"

def connect():
    print("DEBUG: Opening DB at:", os.path.abspath(DB_NAME))
    return sqlite3.connect(DB_NAME)

def debug_list_tables():
    conn = connect()
    cursor = conn.cursor()
    cursor.execute("SELECT name FROM sqlite_master WHERE type='table'")
    tables = cursor.fetchall()
    conn.close()
    print("DEBUG: Tables in DB:", tables)


def add_batch():
    batchid = input("Enter batch ID: ")
    batchname = input("Enter Batch Name: ")
    batch_description = input("Enter Treaty Type (Proportional/Non-Proportional): ")
    retention = float(input("Enter Retention %: "))
    commission = float(input("Enter Commission %: "))

    conn = connect()
    cursor = conn.cursor()
    cursor.execute("INSERT INTO BATCHSTREAM (name, lob, treaty_type, retention, commission) VALUES (?, ?, ?, ?, ?)",
                   (name, lob, treaty_type, retention, commission))
    conn.commit()
    conn.close()
    print("✔ Treaty added successfully!")

def view_treaties():
    conn = connect()
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM BATCHSTREAM")
    rows = cursor.fetchall()
    conn.close()

    if not rows:
        print("⚠ No treaties found.")
        return

    for row in rows:
        print(row)

def update_treaty():
    view_treaties()
    treaty_id = int(input("Enter ID of treaty to update: "))
    new_name = input("Enter new treaty name: ")

    conn = connect()
    cursor = conn.cursor()
    cursor.execute("UPDATE BATCHSTREAM SET name = ? WHERE id = ?", (new_name, treaty_id))
    conn.commit()
    conn.close()
    print("✔ Treaty updated successfully!")

def delete_treaty():
    view_treaties()
    treaty_id = int(input("Enter ID of treaty to delete: "))

    conn = connect()
    cursor = conn.cursor()
    cursor.execute("DELETE FROM treaties WHERE id = ?", (treaty_id,))
    conn.commit()
    conn.close()
    print("✔ Treaty deleted successfully!")

def upload_primary_to_master_table():


    # -------------------------
    # Select Excel file
    # -------------------------
    root = Tk()
    root.withdraw()
    root.attributes('-topmost', True)

    file_path = filedialog.askopenfilename(
        title="Select PRIMARY Excel File",
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )
    root.destroy()

    if not file_path:
        print("❌ No file selected.")
        return

    try:
        # -------------------------
        # Read PRIMARY sheet
        # -------------------------
        df = pd.read_excel(
            file_path,
            sheet_name="PRIMARY",
            usecols="B:C",
            skiprows=1,
            header=None
        )

        df.columns = ["column_name", "value"]
        df = df.dropna(subset=["column_name"])

        # Convert to dictionary
        data = dict(zip(df["column_name"], df["value"]))

        if "Treaty Code" not in data:
            print("❌ Treaty Code not found in PRIMARY sheet.")
            return

        treaty_code = data["Treaty Code"]

        conn = connect()
        cursor = conn.cursor()

        # -------------------------
        # Check if Treaty Code exists
        # -------------------------
        cursor.execute(
            'SELECT COUNT(*) FROM "Master Table" WHERE "Treaty Code" = ?',
            (treaty_code,)
        )
        exists = cursor.fetchone()[0] > 0

        if exists:
            print(f"⚠ Treaty Code '{treaty_code}' already exists.")
            choice = input("Type R to Replace, C to Cancel: ").strip().upper()

            if choice == "C":
                print("❌ Upload cancelled. Master Table unchanged.")
                conn.close()
                return

            elif choice == "R":
                cursor.execute(
                    'DELETE FROM "Master Table" WHERE "Treaty Code" = ?',
                    (treaty_code,)
                )
                print("🔁 Existing treaty removed. Replacing...")

            else:
                print("❌ Invalid choice. Process cancelled.")
                conn.close()
                return

        # -------------------------
        # Insert new row
        # -------------------------
        columns = ', '.join(f'"{c}"' for c in data.keys())
        placeholders = ', '.join(['?'] * len(data))
        values = list(data.values())

        sql = f'''
            INSERT INTO "Master Table" ({columns})
            VALUES ({placeholders})
        '''

        cursor.execute(sql, values)
        conn.commit()
        conn.close()

        print("✔ PRIMARY sheet uploaded successfully to Master Table.")

    except Exception as e:
        print("❌ Upload failed:", e)


def upload_capacity_to_db():
    import pandas as pd
    from tkinter import Tk, filedialog

    # -------------------------
    # Select Excel file
    # -------------------------
    root = Tk()
    root.withdraw()
    root.attributes("-topmost", True)

    file_path = filedialog.askopenfilename(
        title="Select CAPACITY Excel File",
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )
    root.destroy()

    if not file_path:
        print("❌ No file selected.")
        return

    try:
        # -------------------------
        # Read PRIMARY sheet values
        # C4 -> Treaty Code
        # C5 -> Treaty Type
        # C6 -> Start Date
        # C7 -> End Date
        # -------------------------
        primary_df = pd.read_excel(
            file_path,
            sheet_name="PRIMARY",
            usecols="C",
            nrows=7,
            header=None
        )

        treaty_code = primary_df.iloc[3, 0]
        treaty_type = primary_df.iloc[4, 0]
        start_date  = primary_df.iloc[5, 0]
        end_date    = primary_df.iloc[6, 0]

        if pd.isna(treaty_code):
            print("❌ Treaty Code not found in PRIMARY!C4")
            return

        # -------------------------
        # Convert dates to SQLite-safe strings
        # -------------------------
        start_date = start_date.strftime("%Y-%m-%d") if pd.notna(start_date) else None
        end_date   = end_date.strftime("%Y-%m-%d") if pd.notna(end_date) else None

        # -------------------------
        # Read CAPACITY sheet (C:L, headers in row 2)
        # -------------------------
        df = pd.read_excel(
            file_path,
            sheet_name="CAPACITY",
            usecols="C:L",
            header=1
        )

        df = df.dropna(how="all")

        if df.empty:
            print("❌ No capacity data found.")
            return

        # -------------------------
        # Fix code-type columns (force TEXT)
        # -------------------------
        if "Product Code" in df.columns:
            df["Product Code"] = (
                df["Product Code"]
                .astype(str)
                .str.replace(".0", "", regex=False)
                .str.strip()
            )

        if "Risk Category" in df.columns:
            df["Risk Category"] = (
                df["Risk Category"]
                .astype(str)
                .str.replace(".0", "", regex=False)
                .str.strip()
            )

        # -------------------------
        # Add fixed columns
        # -------------------------
        df.insert(0, "Treaty Code", treaty_code)
        df["Treaty Type"] = treaty_type
        df["Start Date"] = start_date
        df["End Date"] = end_date

        conn = connect()
        cursor = conn.cursor()

        # -------------------------
        # Check if Treaty Code exists
        # -------------------------
        cursor.execute(
            'SELECT COUNT(*) FROM "Capacity Table" WHERE "Treaty Code" = ?',
            (treaty_code,)
        )

        exists = cursor.fetchone()[0] > 0

        if exists:
            print(f"⚠ Capacity already exists for Treaty Code: {treaty_code}")
            choice = input("Type R to Replace, C to Cancel: ").strip().upper()

            if choice == "C":
                print("❌ Operation cancelled. Capacity Table unchanged.")
                conn.close()
                return

            elif choice == "R":
                cursor.execute(
                    'DELETE FROM "Capacity Table" WHERE "Treaty Code" = ?',
                    (treaty_code,)
                )
                print("🔁 Existing capacity data removed.")

            else:
                print("❌ Invalid choice. Operation cancelled.")
                conn.close()
                return

        # -------------------------
        # Insert rows
        # -------------------------
        columns = ', '.join(f'"{c}"' for c in df.columns)
        placeholders = ', '.join(['?'] * len(df.columns))

        sql = f'''
            INSERT INTO "Capacity Table" ({columns})
            VALUES ({placeholders})
        '''

        for _, row in df.iterrows():
            cursor.execute(sql, tuple(row))

        conn.commit()
        conn.close()

        print("✔ Capacity data uploaded successfully.")

    except Exception as e:
        print("❌ Upload failed:", e)





def upload_panel_to_db():
    
    # -------------------------
    # Select Excel file
    # -------------------------
    root = Tk()
    root.withdraw()
    root.attributes("-topmost", True)

    file_path = filedialog.askopenfilename(
        title="Select PANEL Excel File",
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )
    root.destroy()

    if not file_path:
        print("❌ No file selected.")
        return

    try:
        conn = connect()
        cursor = conn.cursor()

        # -------------------------
        # Read Treaty Code from PRIMARY!C4
        # -------------------------
        primary_df = pd.read_excel(
            file_path,
            sheet_name="PRIMARY",
            usecols="C",
            nrows=4,
            header=None
        )

        treaty_code = primary_df.iloc[3, 0]

        if pd.isna(treaty_code):
            print("❌ Treaty Code not found in PRIMARY!C4")
            conn.close()
            return

                # -------------------------
        # Read PANEL sheet (ignore column B)
        # -------------------------
        df = pd.read_excel(
            file_path,
            sheet_name="PANEL",
            header=1
        )

        # Drop column A & B (A usually empty, B = Sr No)
        df = df.iloc[:, 2:]

        # -------------------------
        # Stop at first fully empty row (END OF DATA)
        # -------------------------
        rows = []

        for _, row in df.iterrows():
            if row.isna().all():
                break   # END OF DATA
            rows.append(row)

        df = pd.DataFrame(rows, columns=df.columns)

        if df.empty:
            print("❌ No PANEL data found.")
            conn.close()
            return


        # Add Treaty Code
        df.insert(0, "Treaty Code", treaty_code)

        # -------------------------
        # Check Treaty Code existence
        # -------------------------
        cursor.execute(
            'SELECT COUNT(*) FROM "Reinsurance Panel" WHERE "Treaty Code" = ?',
            (treaty_code,)
        )

        exists = cursor.fetchone()[0] > 0

        if exists:
            print(f"⚠ Data already exists for Treaty Code: {treaty_code}")
            choice = input("Type R to Replace, C to Cancel: ").strip().upper()

            if choice == "C":
                print("❌ Upload cancelled. Reinsurance Panel unchanged.")
                conn.close()
                return

            elif choice == "R":
                cursor.execute(
                    'DELETE FROM "Reinsurance Panel" WHERE "Treaty Code" = ?',
                    (treaty_code,)
                )
                print("🔁 Existing panel data removed.")

            else:
                print("❌ Invalid choice. Upload cancelled.")
                conn.close()
                return

        # -------------------------
        # Load reference data
        # -------------------------
        reinsurers = {
            r[0] for r in cursor.execute(
                'SELECT "REINSURERID" FROM "ReinsurersList"'
            ).fetchall()
        }

        brokers = {
            b[0] for b in cursor.execute(
                'SELECT "BROKERID" FROM "BrokersList"'
            ).fetchall()
        }

        # -------------------------
        # Row-level validations
        # -------------------------
        for idx, row in df.iterrows():

            reins_code = str(row.get("REINSURANCE CODE")).strip()
            raw_broker = row.get("BROKER CODE")

            broker_code = (
    "" if pd.isna(raw_broker)
    else str(raw_broker).strip().upper()
)
            submission_to = str(row.get("Submission Of Treaty Accounts to")).strip().upper()

            # Reinsurer must exist
            if reins_code not in reinsurers:
                raise Exception(
                    f"Reinsurer '{reins_code}' not present in ReinsurersList "
                    f"(Row {idx + 3})"
                )

            # Broker logic
            if submission_to == "REINSURER":
                if broker_code in ("", "NA", "NAN"):
                    continue
                if broker_code not in brokers:
                    raise Exception(
                        f"Broker '{broker_code}' not present in BrokersList "
                        f"(Row {idx + 3})"
                    )

            elif submission_to == "BROKER":
                if broker_code in ("", "NA", "NAN"):
                    raise Exception(
                        f"Broker Code required but missing "
                        f"(Row {idx + 3})"
                    )
                if broker_code not in brokers:
                    raise Exception(
                        f"Broker '{broker_code}' not present in BrokersList "
                        f"(Row {idx + 3})"
                    )

            else:
                raise Exception(
                    f"Invalid 'Submission Of Treaty Accounts to' value "
                    f"(Row {idx + 3})"
                )

        # -------------------------
        # Insert data
        # -------------------------
        columns = ', '.join(f'"{c}"' for c in df.columns)
        placeholders = ', '.join(['?'] * len(df.columns))

        sql = f'''
            INSERT INTO "Reinsurance Panel" ({columns})
            VALUES ({placeholders})
        '''

        for _, row in df.iterrows():
            cursor.execute(sql, tuple(row))

        conn.commit()
        conn.close()

        print("✔ Reinsurance Panel uploaded successfully.")

    except Exception as e:
        conn.rollback()
        conn.close()
        print("❌ Upload failed:", e)


def upload_premium_to_db():

    MODULE_NAME = "Premium Upload"
    user_name = getpass.getuser()

    ERROR_FOLDER = r"E:\Resure\Working V3\Error Files"
    SUMMARY_FOLDER = r"E:\Resure\Working V3\Upload Summary"

    # -------------------------
    # Select Excel file
    # -------------------------
    root = Tk()
    root.withdraw()
    root.attributes("-topmost", True)

    file_path = filedialog.askopenfilename(
        title="Select PREMIUM Excel File",
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )
    root.destroy()

    if not file_path:
        print("❌ No file selected.")
        return

    try:
        # =========================================================
        # READ PRIMARY (Data Start / End Date)
        # =========================================================
        primary_df = pd.read_excel(
            file_path,
            sheet_name="PRIMARY",
            usecols="C",
            nrows=4,
            header=None
        )

        data_start_date = primary_df.iloc[2, 0]
        data_end_date   = primary_df.iloc[3, 0]

        # =========================================================
        # READ PREMIUM SHEET
        # =========================================================
        df = pd.read_excel(
            file_path,
            sheet_name="PREMIUM",
            header=1
        )

        df = df.dropna(how="all")
        df = df.loc[:, ~df.columns.str.startswith("Unnamed")]

        if df.empty:
            print("❌ No PREMIUM data found.")
            return

        # Add system-controlled dates
        df["Data Start Date"] = data_start_date
        df["Data End Date"] = data_end_date

        # =========================================================
        # VALIDATIONS
        # =========================================================
        errors = []

        # ---------- Risk-level aggregation (NO mutation of df) ----------
        risk_premium_check = (
            df.groupby(["POLICY NUMBER", "RISK CATEGORY"], dropna=False)
              .agg({
                  "GROSS PREMIUM": "sum",
                  "FACULTATIVE OUTWARD PREMIUM": "sum"
              })
              .reset_index()
        )

        errored_risks = set()

        for idx, row in df.iterrows():

            excel_row = idx + 3  # derived, NOT stored in df

            def add_error(col, msg):
                errors.append({
                    "Excel Row": excel_row,
                    "Column": col,
                    "Value": row.get(col),
                    "Error": msg
                })

            mandatory_cols = [
                "PRODUCT CODE",
                "POLICY NUMBER",
                "LOCATION OF RISK",
                "LOCATION CODE",
                "SOURCE OF BUSINESS",
                "RISK CATEGORY",
                "ISSUE DATE",
                "Data Start Date",
                "Data End Date",
                "BatchCode Premium",
                "LOB"
            ]

            for col in mandatory_cols:
                if pd.isna(row.get(col)):
                    add_error(col, "Mandatory field is empty")

            if not pd.isna(row.get("PERIOD FROM")) and not pd.isna(row.get("PERIOD TO")):
                if row["PERIOD FROM"] > row["PERIOD TO"]:
                    add_error("PERIOD FROM", "PERIOD FROM is greater than PERIOD TO")

            if not pd.isna(row.get("ISSUE DATE")):
                if not (row["Data Start Date"] <= row["ISSUE DATE"] <= row["Data End Date"]):
                    add_error("ISSUE DATE", "ISSUE DATE outside Data Start / End Date range")

            if not pd.isna(row.get("NET RISK PREMIUM")) and not pd.isna(row.get("GROSS PREMIUM")):
                if row["NET RISK PREMIUM"] > row["GROSS PREMIUM"]:
                    add_error("NET RISK PREMIUM", "NET RISK PREMIUM greater than GROSS PREMIUM")

        # ---------- Risk-level FAC validation ----------
        for _, r in risk_premium_check.iterrows():
            if (
                not pd.isna(r["FACULTATIVE OUTWARD PREMIUM"])
                and not pd.isna(r["GROSS PREMIUM"])
                and r["GROSS PREMIUM"] >= 0
                and r["FACULTATIVE OUTWARD PREMIUM"] > r["GROSS PREMIUM"]
            ):
                errored_risks.add((r["POLICY NUMBER"], r["RISK CATEGORY"]))
                errors.append({
                    "Excel Row": "MULTIPLE",
                    "Column": "FACULTATIVE OUTWARD PREMIUM",
                    "Value": f'Policy={r["POLICY NUMBER"]}, Risk={r["RISK CATEGORY"]}',
                    "Error": "Total FACULTATIVE OUTWARD PREMIUM greater than total GROSS PREMIUM for risk"
                })

        # =========================================================
        # IF ERRORS → STOP, LOG, EXCEL ERROR FILE
        # =========================================================
        if errors:
            error_df = pd.DataFrame(errors)

            # ---- Row-level errored Excel rows ----
            errored_rows = set(
                error_df.loc[
                    error_df["Excel Row"] != "MULTIPLE", "Excel Row"
                ].astype(int)
            )

            # ---- Build Details DF (COPY, NOT df itself) ----
            details_mask = (
                df.index.map(lambda i: (i + 3) in errored_rows)
                |
                df[["POLICY NUMBER", "RISK CATEGORY"]]
                  .apply(tuple, axis=1)
                  .isin(errored_risks)
            )

            details_df = df.loc[details_mask].copy()

            # ---- Excel Row added ONLY here ----
            details_df.insert(0, "Excel Row", details_df.index + 3)

            # ---- Add combined error text per row ----
            error_map = (
                error_df
                .groupby("Excel Row")["Error"]
                .apply(lambda x: " | ".join(x.astype(str)))
                .to_dict()
            )

            details_df["Error"] = details_df["Excel Row"].map(error_map)

            error_file = os.path.join(
                ERROR_FOLDER,
                f"Premium_Upload_Errors_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            )

            with pd.ExcelWriter(error_file, engine="openpyxl") as writer:
                error_df.to_excel(writer, sheet_name="Summary", index=False)
                details_df.to_excel(writer, sheet_name="Details", index=False)

            conn = connect()
            cursor = conn.cursor()

            cursor.execute("""
                INSERT INTO "Error_Log"
                ("Run Timestamp", "Module Name", "User Name",
                 "Source File Name", "Error File Path",
                 "Error Count", "Status")
                VALUES (?, ?, ?, ?, ?, ?, ?)
            """, (
                datetime.now(),
                MODULE_NAME,
                user_name,
                os.path.basename(file_path),
                error_file,
                len(errors),
                "FAILED"
            ))

            conn.commit()
            conn.close()

            print("❌ Upload stopped due to validation errors.")
            print("📄 Error file created at:")
            print(error_file)
            return

        # =========================================================
        # SUCCESS PATH → SQL UPLOAD (CLEAN df ONLY)
        # =========================================================
        conn = connect()
        cursor = conn.cursor()

        cursor.execute('DELETE FROM "Premium Register Raw"')

        df["Data Upload Date"] = datetime.now()

        df = df.applymap(
            lambda x: x.isoformat() if isinstance(x, (pd.Timestamp, datetime)) else x
        )

        columns = ', '.join(f'"{c}"' for c in df.columns)
        placeholders = ', '.join(['?'] * len(df.columns))

        sql = f'''
            INSERT INTO "Premium Register Raw" ({columns})
            VALUES ({placeholders})
        '''

        for _, row in df.iterrows():
            cursor.execute(sql, tuple(row.tolist()))

        conn.commit()
        conn.close()

        # =========================================================
        # SUMMARY FILE (BY LOB)
        # =========================================================
        summary_df = (
            df.groupby("LOB", as_index=False)
              .agg({
                  "GROSS PREMIUM": "sum",
                  "NET RISK PREMIUM": "sum",
                  "FACULTATIVE OUTWARD PREMIUM": "sum"
              })
        )

        summary_file = os.path.join(
            SUMMARY_FOLDER,
            f"Premium_Upload_Summary_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        )

        summary_df.to_excel(summary_file, index=False)

        print("✔ Premium data uploaded successfully.")
        print("📊 Summary file created at:")
        print(summary_file)

    except Exception as e:
        print("❌ Upload failed:", e)



def compile_premium_data():

    MODULE_NAME = "Premium Compilation"
    user_name = getpass.getuser()

    BACKUP_FOLDER = r"E:\Resure\Working V3\Backups"

    try:
        conn = connect()
        cursor = conn.cursor()

        cursor.execute(
            'SELECT DISTINCT "BatchCode Premium" FROM "Premium Register Raw"'
        )
        batches = [r[0] for r in cursor.fetchall() if r[0] is not None]

        if not batches:
            conn.close()
            return

        if len(batches) > 1:
            conn.close()
            return

        batch_code = batches[0]

        cursor.execute(
            'SELECT COUNT(*) FROM "Premium Register Compiled" '
            'WHERE "BatchCode Premium" = ?',
            (batch_code,)
        )

        exists = cursor.fetchone()[0] > 0
        action = "NEW"
        backup_file_path = None

        if exists:
            choice = input("Type R to Replace, C to Cancel: ").strip().upper()

            if choice == "C":
                conn.close()
                return

            elif choice == "R":
                backup_df = pd.read_sql_query(
                    'SELECT * FROM "Premium Register Compiled" '
                    'WHERE "BatchCode Premium" = ?',
                    conn,
                    params=(batch_code,)
                )

                backup_file_path = os.path.join(
                    BACKUP_FOLDER,
                    f"Premium_Compiled_Backup_{batch_code}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
                )

                backup_df.to_excel(backup_file_path, index=False)

                cursor.execute(
                    'DELETE FROM "Premium Register Compiled" '
                    'WHERE "BatchCode Premium" = ?',
                    (batch_code,)
                )

                action = "REPLACE"

            else:
                conn.close()
                return

        compiled_time = datetime.now().isoformat()

        cursor.execute(
            '''
            INSERT INTO "Premium Register Compiled"
            SELECT
                *,
                ?
            FROM "Premium Register Raw"
            WHERE "BatchCode Premium" = ?
            ''',
            (compiled_time, batch_code)
        )

        cursor.execute(
            '''
            INSERT INTO "Compiled_Log"
            ("Run Timestamp", "BatchCode", "User Name",
             "Action", "Backup File Path", "Status")
            VALUES (?, ?, ?, ?, ?, ?)
            ''',
            (
                datetime.now(),
                batch_code,
                user_name,
                action,
                backup_file_path,
                "SUCCESS"
            )
        )

        conn.commit()
        conn.close()

    except Exception as e:
        try:
            cursor.execute(
                '''
                INSERT INTO "Compiled_Log"
                ("Run Timestamp", "BatchCode", "User Name",
                 "Action", "Backup File Path", "Status")
                VALUES (?, ?, ?, ?, ?, ?)
                ''',
                (
                    datetime.now(),
                    batch_code if 'batch_code' in locals() else None,
                    user_name,
                    "FAILED",
                    None,
                    "FAILED"
                )
            )
            conn.commit()
        except:
            pass

        conn.close()

        
        
        
def upload_paid_to_db():

    MODULE_NAME = "Paid Upload"
    user_name = getpass.getuser()

    ERROR_FOLDER   = r"E:\Resure\Working V3\Error Files"
    SUMMARY_FOLDER = r"E:\Resure\Working V3\Upload Summary"

    # -------------------------
    # Select Excel file
    # -------------------------
    root = Tk()
    root.withdraw()
    root.attributes("-topmost", True)

    file_path = filedialog.askopenfilename(
        title="Select PAID Excel File",
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )
    root.destroy()

    if not file_path:
        print("❌ No file selected.")
        return

    try:
        # =================================================
        # READ PRIMARY (Data Start / End Date)
        # =================================================
        primary_df = pd.read_excel(
            file_path,
            sheet_name="PRIMARY",
            usecols="C",
            nrows=4,
            header=None
        )

        data_start_date = primary_df.iloc[2, 0]
        data_end_date   = primary_df.iloc[3, 0]

        # =================================================
        # READ PAID SHEET
        # =================================================
        df = pd.read_excel(
            file_path,
            sheet_name="PAID",
            header=1
        )

        df = df.dropna(how="all")
        df = df.loc[:, ~df.columns.str.startswith("Unnamed")]

        if df.empty:
            print("❌ No PAID data found.")
            return

        # =================================================
        # MANDATORY COLUMNS (JUST NOT EMPTY – NO EXTRA LOGIC)
        # =================================================
        mandatory_cols = [
            "POLICY NUMBER",
            "RISK CATEGORY",
            "Claim Number",
            "Gross Paid Amount",
            "Loss Cause",
            "Loss Date",
            "Paid Date",
            "BatchCode Paid",
            "LOB"
        ]

        errors = []

        for idx, row in df.iterrows():
            excel_row = idx + 3

            for col in mandatory_cols:
                if col not in df.columns or pd.isna(row.get(col)):
                    errors.append({
                        "Excel Row": excel_row,
                        "Column": col,
                        "Value": row.get(col),
                        "Error": "Mandatory field is empty"
                    })

        # =================================================
        # IF ERRORS → STOP UPLOAD
        # =================================================
        if errors:
            error_df = pd.DataFrame(errors)

            error_file = os.path.join(
                ERROR_FOLDER,
                f"Paid_Upload_Errors_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            )

            error_df.to_excel(error_file, index=False)

            print("❌ Paid upload stopped due to mandatory field errors.")
            print("📄 Error file created at:")
            print(error_file)
            return

        # =================================================
        # SYSTEM CONTROLLED FIELDS
        # =================================================
        df["Data Start Date"] = data_start_date
        df["Data End Date"]   = data_end_date

        uploaded_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        df["Uploaded At"] = uploaded_at

        # =================================================
        # SQLITE SAFE CONVERSION
        # =================================================
        df = df.applymap(
            lambda x: x.isoformat() if isinstance(x, (pd.Timestamp, datetime)) else x
        )

        # =================================================
        # INSERT INTO DB (CLEAN & CLOSED PROPERLY)
        # =================================================
        conn = connect()
        cursor = conn.cursor()

        cursor.execute('DELETE FROM "Paid Register Raw"')

        columns = ', '.join(f'"{c}"' for c in df.columns)
        placeholders = ', '.join(['?'] * len(df.columns))

        sql = f'''
            INSERT INTO "Paid Register Raw" ({columns})
            VALUES ({placeholders})
        '''

        for _, row in df.iterrows():
            cursor.execute(sql, tuple(row.tolist()))

        conn.commit()
        conn.close()

        # =================================================
        # SUMMARY FILE (BY LOB – LIKE PREMIUM)
        # =================================================
        summary_df = (
            df.groupby("LOB", as_index=False)
              .agg({
                  "Gross Paid Amount": "sum"
              })
        )

        summary_file = os.path.join(
            SUMMARY_FOLDER,
            f"Paid_Upload_Summary_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        )

        summary_df.to_excel(summary_file, index=False)

        print("✔ Paid data uploaded successfully.")
        print("📊 Summary file created at:")
        print(summary_file)

    except Exception as e:
        try:
            conn.rollback()
            conn.close()
        except:
            pass

        print("❌ Paid upload failed:", e)


        

def compile_paid_data():

    user_name = getpass.getuser()
    BACKUP_FOLDER = r"E:\Resure\Working V3\Backups"

    try:
        conn = connect()
        cursor = conn.cursor()

        cursor.execute(
            'SELECT DISTINCT "BatchCode Paid" FROM "Paid Register Raw"'
        )
        batches = [r[0] for r in cursor.fetchall() if r[0] is not None]

        if not batches or len(batches) > 1:
            conn.close()
            return

        batch_code = batches[0]

        cursor.execute(
            'SELECT COUNT(*) FROM "Paid Register Compiled" WHERE "BatchCode Paid" = ?',
            (batch_code,)
        )
        exists = cursor.fetchone()[0] > 0

        action = "NEW"
        backup_file_path = None

        if exists:
            choice = input("Type R to Replace, C to Cancel: ").strip().upper()
            if choice == "C":
                conn.close()
                return

            if choice == "R":
                backup_df = pd.read_sql_query(
                    'SELECT * FROM "Paid Register Compiled" WHERE "BatchCode Paid" = ?',
                    conn,
                    params=(batch_code,)
                )

                backup_file_path = os.path.join(
                    BACKUP_FOLDER,
                    f"Paid_Compiled_Backup_{batch_code}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
                )
                backup_df.to_excel(backup_file_path, index=False)

                cursor.execute(
                    'DELETE FROM "Paid Register Compiled" WHERE "BatchCode Paid" = ?',
                    (batch_code,)
                )
                action = "REPLACE"

        compiled_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        cursor.execute(
            '''
            INSERT INTO "Paid Register Compiled" (
                "POLICY NUMBER",
                "RISK CATEGORY",
                "Claim Number",
                "Loss Date",
                "Paid Date",
                "INSURED NAME",
                "LOCATION OF RISK",
                "LOCATION CODE",
                "Loss Cause",
                "Event Code",
                "Gross Paid Amount",
                "Data Start Date",
                "Data End Date",
                "Compiled At",
                "BatchCode Paid",
                "Uploaded At",
                "LOB"
            )
            SELECT
                "POLICY NUMBER",
                "RISK CATEGORY",
                "Claim Number",
                "Loss Date",
                "Paid Date",
                "INSURED NAME",
                "LOCATION OF RISK",
                "LOCATION CODE",
                "Loss Cause",
                "Event Code",
                "Gross Paid Amount",
                "Data Start Date",
                "Data End Date",
                ?,
                "BatchCode Paid",
                "Uploaded At",
                "LOB"
            FROM "Paid Register Raw"
            WHERE "BatchCode Paid" = ?
            ''',
            (compiled_at, batch_code)
        )

        cursor.execute(
            '''
            INSERT INTO "Compiled_Log"
            ("Run Timestamp","BatchCode","User Name",
             "Action","Backup File Path","Status")
            VALUES (?, ?, ?, ?, ?, ?)
            ''',
            (
                datetime.now(),
                batch_code,
                user_name,
                action,
                backup_file_path,
                "SUCCESS"
            )
        )

        conn.commit()
        conn.close()

    except Exception as e:
        try:
            conn.rollback()
            conn.close()
        except:
            pass







def populate_cession_calculations_for_new_risks():

    conn = connect()
    cursor = conn.cursor()

    try:
        # ---------------------------------------------
        # STEP 1: Clear existing cession calculations
        # ---------------------------------------------
        cursor.execute("""
            DELETE FROM "Cession Calculations"
        """)

        # ---------------------------------------------
        # STEP 2: Identify new risks + aggregate data
        # ---------------------------------------------
        cursor.execute("""
            SELECT
                p."POLICY NUMBER",
                p."RISK CATEGORY",
                MIN(p."ISSUE DATE")              AS "ISSUE DATE",
                p."SOURCE OF BUSINESS",
                p."LOCATION OF RISK",
                MAX(p."FAC%")                    AS "FAC%",
                p."LOCATION CODE",
                p."PRODUCT CODE",
                SUM(p."SUM INSURED")             AS "SUM INSURED",
                SUM(p."Probable Maximum Loss")   AS "PML"
            FROM "Premium Register Compiled" p
            LEFT JOIN "Cession Table" c
                ON p."POLICY NUMBER" = c."Policy Number"
               AND p."RISK CATEGORY" = c."Risk Category"
            WHERE c."Policy Number" IS NULL
            GROUP BY
                p."POLICY NUMBER",
                p."RISK CATEGORY",
                p."SOURCE OF BUSINESS",
                p."LOCATION OF RISK",
                p."LOCATION CODE",
                p."PRODUCT CODE"
        """)

        rows = cursor.fetchall()

        # ---------------------------------------------
        # STEP 3: Insert into Cession Calculations
        # ---------------------------------------------
        for row in rows:
            cursor.execute("""
                INSERT INTO "Cession Calculations" (
                    "Policy Number",
                    "Risk Category",
                    "Issue Date",
                    "Source of Business",
                    "Location of Risk",
                    "FAC%",
                    "Location Code",
                    "Product Code",
                    "Sum Insured",
                    "Probable Maximum Loss"
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, row)

        conn.commit()

    except Exception as e:
        conn.rollback()
        raise e

    finally:
        conn.close()


def expand_cession_calculations_many_to_many():

    conn = connect()
    cursor = conn.cursor()

    try:
        # -------------------------------------------------
        # STEP 1: Expand risks against Capacity (many-to-many)
        # -------------------------------------------------
        cursor.execute("""
            CREATE TEMP TABLE temp_cession_expanded AS
            SELECT
                cc."Policy Number",
                cc."Risk Category",
                cc."Issue Date",
                cc."Source of Business",
                cc."Location of Risk",
                cc."FAC%",
                cc."Location Code",
                cc."Product Code",
                cc."Sum Insured",
                cc."Probable Maximum Loss",

                c."Treaty Code",
                c."Treaty Type",
                c."Cession (%)",
                c."100% Capacity",
                c."Retention (Amount)"

            FROM "Cession Calculations" cc
            JOIN "Capacity Table" c
                ON cc."Product Code" = c."Product Code"
               AND cc."Risk Category" = c."Risk Category"
               AND cc."Source of Business" = c."Source of Business"
               AND c."Start Date" IS NOT NULL
               AND c."End Date" IS NOT NULL
               AND julianday(cc."Issue Date")
                   BETWEEN
                       julianday(c."Start Date")
                   AND julianday(c."End Date");
        """)

        # -------------------------------------------------
        # STEP 2: Replace Cession Calculations
        # -------------------------------------------------
        cursor.execute("""
            DELETE FROM "Cession Calculations";
        """)

        cursor.execute("""
            INSERT INTO "Cession Calculations" (
                "Policy Number",
                "Risk Category",
                "Issue Date",
                "Source of Business",
                "Location of Risk",
                "FAC%",
                "Location Code",
                "Product Code",
                "Sum Insured",
                "Probable Maximum Loss",
                "Treaty Code",
                "Treaty Type",
                "Cession (%)",
                "100% Capacity",
                "Retention (Amount)"
            )
            SELECT
                *
            FROM temp_cession_expanded;
        """)

        conn.commit()

    except Exception as e:
        conn.rollback()
        raise e

    finally:
        cursor.execute("DROP TABLE IF EXISTS temp_cession_expanded;")
        conn.close()


def calculate_quota_and_surplus_cession():

    conn = connect()
    cursor = conn.cursor()

    try:
        # =================================================
        # QUOTA SHARE CALCULATION (USING CESSION %)
        # =================================================
        cursor.execute("""
            UPDATE "Cession Calculations"
            SET
                "Cession% Quota Share" =
                    CASE
                        WHEN "Treaty Type" = 'Quota Share'
                        THEN
                            MIN(
                                "Cession (%)",
                                (
                                    "100% Capacity"
                                    / ("Probable Maximum Loss" * (1 - "FAC%"))
                                )
                                * "Cession (%)"
                            )
                            * (1 - "FAC%")
                        ELSE 0
                    END,

                "Cession% Surplus Share" = 0,
                "Calculation Run Date" = CURRENT_TIMESTAMP
            WHERE "Treaty Type" = 'Quota Share';
        """)

        # =================================================
        # SURPLUS SHARE CALCULATION
        # =================================================
        cursor.execute("""
            UPDATE "Cession Calculations"
            SET
                "Cession% Surplus Share" =
                    CASE
                        WHEN "Treaty Type" = 'Surplus'
                        THEN
                            (
                                (
                                    MAX(
                                        MIN(
                                            "100% Capacity",
                                            (1 - "FAC%") * "Probable Maximum Loss"
                                        )
                                        - "Retention (Amount)",
                                        0
                                    )
                                )
                                / ((1 - "FAC%") * "Probable Maximum Loss")
                            )
                            * (1 - "FAC%")
                        ELSE 0
                    END,

                "Cession% Quota Share" = 0,
                "Calculation Run Date" = CURRENT_TIMESTAMP
            WHERE "Treaty Type" = 'Surplus';
        """)

        conn.commit()

    except Exception as e:
        conn.rollback()
        raise e

    finally:
        conn.close()


def append_cession_calculations_to_cession_table():

    MODULE_NAME = "Cession Compilation"
    user_name = getpass.getuser()

    DUPLICATES_FOLDER = r"E:\Resure\Working V3\Duplicates"
    BACKUP_FOLDER     = r"E:\Resure\Working V3\Backups"

    conn = connect()
    cursor = conn.cursor()

    duplicates_file_path = None
    backup_file_path = None
    action = "NEW"

    # Control flag to avoid double-append
    append_all = True

    try:
        # -------------------------------------------------
        # STEP 0: Single datetime for this run
        # -------------------------------------------------
        run_datetime = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        # -------------------------------------------------
        # STEP 1: Identify duplicates
        # -------------------------------------------------
        duplicate_df = pd.read_sql_query("""
            SELECT cc.*
            FROM "Cession Calculations" cc
            INNER JOIN "Cession Table" ct
                ON cc."Policy Number" = ct."Policy Number"
               AND cc."Risk Category" = ct."Risk Category"
               AND cc."Treaty Code"   = ct."Treaty Code"
        """, conn)

        duplicate_count = len(duplicate_df)

        # -------------------------------------------------
        # STEP 2: If duplicates exist
        # -------------------------------------------------
        if duplicate_count > 0:

            print(f"⚠ {duplicate_count} policies already exist in Cession Table.")

            duplicates_file_path = os.path.join(
                DUPLICATES_FOLDER,
                f"Cession_Calculation_Duplicates_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            )
            duplicate_df.to_excel(duplicates_file_path, index=False)

            choice = input("Type R to Replace, C to Cancel: ").strip().upper()

            # -------------------------------------------------
            # C → Append ONLY new risks
            # -------------------------------------------------
            if choice == "C":
                print("ℹ Existing policies retained. Appending NEW risks only.")
                action = "PARTIAL_APPEND"
                append_all = False

                cursor.execute("""
                    INSERT INTO "Cession Table" (
                        "Policy Number",
                        "Risk Category",
                        "Treaty Code",
                        "Cession (%)",
                        "Status",
                        "Compiled At",
                        "Approved At"
                    )
                    SELECT
                        cc."Policy Number",
                        cc."Risk Category",
                        cc."Treaty Code",
                        IFNULL(cc."Cession% Quota Share",0)
                        + IFNULL(cc."Cession% Surplus Share",0),
                        'COMPILED',
                        ?,
                        NULL
                    FROM "Cession Calculations" cc
                    LEFT JOIN "Cession Table" ct
                        ON cc."Policy Number" = ct."Policy Number"
                       AND cc."Risk Category" = ct."Risk Category"
                       AND cc."Treaty Code"   = ct."Treaty Code"
                    WHERE ct."Policy Number" IS NULL
                """, (run_datetime,))

            # -------------------------------------------------
            # R → Replace existing policies
            # -------------------------------------------------
            elif choice == "R":
                print("🔁 Replacing existing policies.")
                action = "REPLACE"

                existing_df = pd.read_sql_query("""
                    SELECT ct.*
                    FROM "Cession Table" ct
                    INNER JOIN "Cession Calculations" cc
                        ON cc."Policy Number" = ct."Policy Number"
                       AND cc."Risk Category" = ct."Risk Category"
                       AND cc."Treaty Code"   = ct."Treaty Code"
                """, conn)

                backup_file_path = os.path.join(
                    BACKUP_FOLDER,
                    f"Cession_Table_Backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
                )
                existing_df.to_excel(backup_file_path, index=False)

                cursor.execute("""
                    DELETE FROM "Cession Table"
                    WHERE ("Policy Number","Risk Category","Treaty Code") IN (
                        SELECT
                            "Policy Number",
                            "Risk Category",
                            "Treaty Code"
                        FROM "Cession Calculations"
                    )
                """)

            else:
                print("❌ Invalid choice. Operation cancelled.")
                conn.close()
                return

        # -------------------------------------------------
        # STEP 3: Append ALL (only if allowed)
        # -------------------------------------------------
        if append_all:
            cursor.execute("""
                INSERT INTO "Cession Table" (
                    "Policy Number",
                    "Risk Category",
                    "Treaty Code",
                    "Cession (%)",
                    "Status",
                    "Compiled At",
                    "Approved At"
                )
                SELECT
                    "Policy Number",
                    "Risk Category",
                    "Treaty Code",
                    IFNULL("Cession% Quota Share",0)
                    + IFNULL("Cession% Surplus Share",0),
                    'COMPILED',
                    ?,
                    NULL
                FROM "Cession Calculations"
            """, (run_datetime,))

        # -------------------------------------------------
        # STEP 4: Compiled_Log (DATETIME STRING)
        # -------------------------------------------------
        cursor.execute("""
            INSERT INTO "Compiled_Log"
            ("Run Timestamp","BatchCode","User Name",
             "Action","Backup File Path","Status")
            VALUES (?, ?, ?, ?, ?, ?)
        """, (
            run_datetime,
            None,
            user_name,
            action,
            backup_file_path,
            "SUCCESS"
        ))

        conn.commit()
        print("✔ Cession compilation completed successfully.")

    except Exception as e:
        conn.rollback()

        cursor.execute("""
            INSERT INTO "Compiled_Log"
            ("Run Timestamp","BatchCode Premium","User Name",
             "Action","Backup File Path","Status")
            VALUES (?, ?, ?, ?, ?, ?)
        """, (
            run_datetime,
            None,
            user_name,
            "FAILED",
            backup_file_path,
            "FAILED"
        ))

        conn.commit()
        print("❌ Cession compilation failed:", e)

    finally:
        conn.close()


def generate_cession_override_template():

    OUTPUT_FOLDER = r"E:\Resure\Working V3\Overrides"
    os.makedirs(OUTPUT_FOLDER, exist_ok=True)

    conn = connect()

    # -------------------------------------------------
    # Step 1: Fetch COMPILED risks only
    # -------------------------------------------------
    df = pd.read_sql_query("""
        SELECT *
        FROM "Cession Table"
        WHERE "Status" = 'COMPILED'
    """, conn)

    conn.close()

    if df.empty:
        print("⚠ No COMPILED risks found. Override file not created.")
        return

    # -------------------------------------------------
    # Step 2: Write to Excel
    # -------------------------------------------------
    file_path = os.path.join(
        OUTPUT_FOLDER,
        f"Cession_Override_Template_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    )

    df.to_excel(file_path, index=False)

    # -------------------------------------------------
    # Step 3: Formatting, sizing, locking & validation
    # -------------------------------------------------
    wb = load_workbook(file_path)
    ws = wb.active

    headers = [cell.value for cell in ws[1]]

    override_flag_col = headers.index("Override Flag") + 1
    override_pct_col  = headers.index("Override (%)") + 1

    locked_fill = PatternFill(
        start_color="D9D9D9",
        end_color="D9D9D9",
        fill_type="solid"
    )

    # -------------------------------------------------
    # Auto-size ALL columns (critical)
    # -------------------------------------------------
    for col in ws.columns:
        max_length = 0
        col_letter = col[0].column_letter

        for cell in col:
            if cell.value:
                max_length = max(max_length, len(str(cell.value)))

        ws.column_dimensions[col_letter].width = min(max_length + 2, 50)

    # -------------------------------------------------
    # Lock everything + grey fill
    # -------------------------------------------------
    for row in ws.iter_rows():
        for cell in row:
            cell.protection = Protection(locked=True)
            cell.fill = locked_fill

    # -------------------------------------------------
    # Unlock override columns (data rows only)
    # -------------------------------------------------
    for row in ws.iter_rows(min_row=2):
        row[override_flag_col - 1].protection = Protection(locked=False)
        row[override_flag_col - 1].fill = PatternFill(fill_type=None)

        row[override_pct_col - 1].protection = Protection(locked=False)
        row[override_pct_col - 1].fill = PatternFill(fill_type=None)

    # -------------------------------------------------
    # Dropdown for Override Flag (YES / NO)
    # -------------------------------------------------
    dv = DataValidation(
        type="list",
        formula1='"YES,NO"',
        allow_blank=True,
        showDropDown=False
    )

    ws.add_data_validation(dv)

    dv.add(
        f"{ws.cell(row=2, column=override_flag_col).coordinate}:"
        f"{ws.cell(row=ws.max_row, column=override_flag_col).coordinate}"
    )

    # -------------------------------------------------
    # Protect the sheet BUT allow column resizing
    # -------------------------------------------------
    ws.protection.sheet = True
    ws.protection.enable()
    ws.protection.enable()
    ws.protection.enable()

    ws.protection.enable()
    ws.protection.enable()

    # Key permissions 👇
    ws.protection.enable()
    ws.protection.allowInsertColumns = False
    ws.protection.allowInsertRows = False
    ws.protection.allowDeleteColumns = False
    ws.protection.allowDeleteRows = False
    ws.protection.enable()

    ws.protection.enable()

    # THIS is the important one:
    ws.protection.enable()
    ws.protection.enable()

    # Allow column width adjustment
    ws.protection.enable()
    ws.protection.allowEditObjects = False
    ws.protection.allowEditScenarios = False

    wb.save(file_path)

    print("✔ Override template created:")
    print("• Columns auto-sized")
    print("• Locked cells highlighted")
    print("• Override Flag dropdown added (YES / NO)")
    print("• Column resizing allowed")
    print(file_path)



def apply_and_approve_cession_overrides():

    MODULE_NAME = "Cession Approval"
    user_name = getpass.getuser()

    # -------------------------------------------------
    # Select Override Excel file
    # -------------------------------------------------
    root = Tk()
    root.withdraw()
    root.attributes("-topmost", True)

    file_path = filedialog.askopenfilename(
        title="Select Cession Override Excel File",
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )

    root.destroy()

    if not file_path:
        print("❌ No file selected.")
        return

    try:
        # -------------------------------------------------
        # Read override file
        # -------------------------------------------------
        df = pd.read_excel(file_path)

        required_cols = [
            "Policy Number",
            "Risk Category",
            "Treaty Code",
            "Override Flag",
            "Override (%)"
        ]

        for col in required_cols:
            if col not in df.columns:
                raise Exception(f"Missing required column: {col}")

        # -------------------------------------------------
        # Clean Override Flag
        # -------------------------------------------------
        df["Override Flag"] = (
            df["Override Flag"]
            .astype(str)
            .str.strip()
            .str.upper()
        )

        # -------------------------------------------------
        # YES overrides only
        # -------------------------------------------------
        df_yes = df[df["Override Flag"] == "YES"]

        # -------------------------------------------------
        # Validation: Override % mandatory for YES
        # -------------------------------------------------
        invalid_rows = df_yes[df_yes["Override (%)"].isna()]

        if not invalid_rows.empty:
            raise Exception(
                "Override Flag is YES but Override (%) is missing for "
                f"{len(invalid_rows)} row(s). Please correct the file and re-upload."
            )

        conn = connect()
        cursor = conn.cursor()

        approved_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        # -------------------------------------------------
        # STEP 1: Clear staging table
        # -------------------------------------------------
        cursor.execute('DELETE FROM "Cession Override"')

        # -------------------------------------------------
        # STEP 2: Insert YES overrides into staging
        # -------------------------------------------------
        insert_sql = """
            INSERT INTO "Cession Override" (
                "Policy Number",
                "Risk Category",
                "Treaty Code",
                "Override Flag",
                "Override (%)"
            )
            VALUES (?, ?, ?, ?, ?)
        """

        for _, row in df_yes.iterrows():
            cursor.execute(insert_sql, (
                row["Policy Number"],
                row["Risk Category"],
                row["Treaty Code"],
                "YES",
                row["Override (%)"]
            ))

        # -------------------------------------------------
        # STEP 3A: Apply YES overrides
        # -------------------------------------------------
        cursor.execute("""
            UPDATE "Cession Table"
            SET
                "Override Flag"      = 'YES',
                "Override (%)"       = o."Override (%)",
                "Cession % (Final)"  = o."Override (%)",
                "Status"             = 'APPROVED',
                "Approved At"        = ?
            FROM "Cession Override" o
            WHERE
                "Cession Table"."Policy Number" = o."Policy Number"
                AND "Cession Table"."Risk Category" = o."Risk Category"
                AND "Cession Table"."Treaty Code" = o."Treaty Code"
                AND "Cession Table"."Status" = 'COMPILED'
        """, (approved_at,))

        # -------------------------------------------------
        # STEP 3B: Approve remaining COMPILED risks
        # (no override → accept system cession)
        # -------------------------------------------------
        cursor.execute("""
            UPDATE "Cession Table"
            SET
                "Override Flag"      = 'NO',
                "Override (%)"       = NULL,
                "Cession % (Final)"  = "Cession (%)",
                "Status"             = 'APPROVED',
                "Approved At"        = ?
            WHERE
                "Status" = 'COMPILED'
        """, (approved_at,))

        conn.commit()
        conn.close()

        print("✔ Cession approval completed successfully.")
        print("✔ YES overrides applied.")
        print("✔ Remaining risks approved with system cession.")

    except Exception as e:
        try:
            conn.rollback()
            conn.close()
        except:
            pass

        print("❌ Cession approval failed:", e)



def apply_specific_cession_overrides():

    MODULE_NAME = "Specific Cession Override"
    user_name = getpass.getuser()

    # -------------------------------------------------
    # Select Excel file
    # -------------------------------------------------
    root = Tk()
    root.withdraw()
    root.attributes("-topmost", True)

    file_path = filedialog.askopenfilename(
        title="Select Cession Override File",
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )
    root.destroy()

    if not file_path:
        print("❌ No file selected.")
        return

    try:
        # -------------------------------------------------
        # Read Excel (STRICT TEMPLATE)
        # -------------------------------------------------
        df = pd.read_excel(
            file_path,
            sheet_name="Cession Override",
            header=1,        # row 2 = headers
            usecols="C:F"    # skip S.No (column B)
        )

        df = df.dropna(how="all")

        required_cols = [
            "Policy Number",
            "Risk Category",
            "Treaty Code",
            "Cession Override (%)"
        ]

        for col in required_cols:
            if col not in df.columns:
                raise Exception(f"Missing required column: {col}")

        # -------------------------------------------------
        # 🔥 CRITICAL FIXES (THIS WAS THE BUG)
        # -------------------------------------------------
        df["Policy Number"] = (
            df["Policy Number"]
            .astype(str)
            .str.strip()
            .str.upper()
        )

        # FIX: 3.0 -> 3
        df["Risk Category"] = (
            df["Risk Category"]
            .astype(str)
            .str.replace(".0", "", regex=False)
            .str.strip()
        )

        df["Treaty Code"] = (
            df["Treaty Code"]
            .astype(str)
            .str.strip()
            .str.upper()
        )

        # -------------------------------------------------
        # Validation
        # -------------------------------------------------
        if df["Cession Override (%)"].isna().any():
            raise Exception(
                "Cession Override (%) is missing for one or more rows."
            )

        conn = connect()
        cursor = conn.cursor()

        override_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        # -------------------------------------------------
        # Clear staging table
        # -------------------------------------------------
        cursor.execute('DELETE FROM "Cession Override"')

        # -------------------------------------------------
        # Insert into Cession Override (STAGING)
        # -------------------------------------------------
        insert_sql = """
            INSERT INTO "Cession Override" (
                "Policy Number",
                "Risk Category",
                "Treaty Code",
                "Override Flag",
                "Override (%)"
            )
            VALUES (?, ?, ?, ?, ?)
        """

        for _, row in df.iterrows():
            cursor.execute(insert_sql, (
                row["Policy Number"],
                row["Risk Category"],
                row["Treaty Code"],
                "YES",
                row["Cession Override (%)"]
            ))

        # -------------------------------------------------
        # 🔥 APPLY OVERRIDE (LOOKUP + UPDATE)
        # -------------------------------------------------
        cursor.execute("""
            UPDATE "Cession Table"
            SET
                "Override Flag"      = 'YES',
                "Override (%)"       = o."Override (%)",
                "Cession % (Final)"  = o."Override (%)",
                "Status"             = 'OVERRIDDEN',
                "Approved At"        = ?
            FROM "Cession Override" o
            WHERE
                TRIM(UPPER("Cession Table"."Policy Number"))
                    = TRIM(UPPER(o."Policy Number"))
                AND TRIM("Cession Table"."Risk Category")
                    = TRIM(o."Risk Category")
                AND TRIM(UPPER("Cession Table"."Treaty Code"))
                    = TRIM(UPPER(o."Treaty Code"))
        """, (override_time,))

        conn.commit()
        conn.close()

        print("✔ Specific overrides applied successfully.")
        print("✔ Risk Category (3.0 → 3) issue FIXED.")
        print("✔ Status set to OVERRIDDEN.")
        print("✔ Cession % (Final) updated.")

    except Exception as e:
        try:
            conn.rollback()
            conn.close()
        except:
            pass

        print("❌ Specific override failed:", e)


def pwri_batch_sanity_check():

    print("\n🔍 STEP 1: PWRI Batch Sanity Check started...")

    conn = connect()
    cursor = conn.cursor()

    try:
        orphan_df = pd.read_sql_query("""
            SELECT *
            FROM "Premium With RI (Treaty)"
            WHERE "BatchCode Premium" NOT IN (
                SELECT DISTINCT "BatchCode Premium"
                FROM "Premium Register Compiled"
            )
        """, conn)

        if orphan_df.empty:
            print("✔ No orphan batches found in PWRI.")
            conn.close()
            return

        print(f"⚠ {len(orphan_df)} orphan PWRI rows found.")

        backup_path = os.path.join(
            BACKUP_FOLDER,
            f"PWRI_Orphan_Batches_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        )
        orphan_df.to_excel(backup_path, index=False)

        print(f"📄 Backup created at:\n{backup_path}")

        choice = input(
            "Type D to DELETE these rows or C to CONTINUE without deleting: "
        ).strip().upper()

        if choice == "D":
            cursor.execute("""
                DELETE FROM "Premium With RI (Treaty)"
                WHERE "BatchCode Premium" NOT IN (
                    SELECT DISTINCT "BatchCode Premium"
                    FROM "Premium Register Compiled"
                )
            """)
            conn.commit()
            print("✔ Orphan PWRI rows deleted.")

        else:
            print("ℹ Orphan PWRI rows retained.")

        conn.close()

    except Exception as e:
        conn.rollback()
        conn.close()
        print("❌ STEP 1 failed:", e)



def pwri_insert_new_premium_rows():

    conn = connect()
    cursor = conn.cursor()

    try:
        new_rows_df = pd.read_sql_query("""
            SELECT
                prc."BatchCode Premium",
                prc."POLICY NUMBER",
                prc."ENDORSEMENT NUMBER",
                prc."RISK CATEGORY",

                prc."UNDERWRITING YEAR",
                prc."PRODUCT CODE",
                prc."PRODUCT DESCRIPTION",
                prc."INSURED NAME",
                prc."LOCATION OF RISK",
                prc."LOCATION CODE",
                prc."SOURCE OF BUSINESS",
                prc."ISSUE DATE",
                prc."PERIOD FROM",
                prc."PERIOD TO",
                prc."LOB",

                prc."GROSS PREMIUM",
                 
                prc."NET RISK PREMIUM"
                

            FROM "Premium Register Compiled" prc
            WHERE NOT EXISTS (
                SELECT 1
                FROM "Premium With RI (Treaty)" pwri
                WHERE
                    TRIM(UPPER(pwri."BatchCode Premium"))
                        = TRIM(UPPER(prc."BatchCode Premium"))
                AND TRIM(UPPER(pwri."POLICY NUMBER"))
                        = TRIM(UPPER(prc."POLICY NUMBER"))
                AND TRIM(COALESCE(pwri."ENDORSEMENT NUMBER",''))
                        = TRIM(COALESCE(prc."ENDORSEMENT NUMBER",''))
                AND TRIM(COALESCE(pwri."RISK CATEGORY",''))
                        = TRIM(COALESCE(prc."RISK CATEGORY",''))
            )
        """, conn)

        if new_rows_df.empty:
            print("✔ No new premium rows found for PWRI.")
            conn.close()
            return

        total_new_rows = len(new_rows_df)
        print(f"✔ {total_new_rows} new premium rows identified for PWRI.")

        new_rows_df["RI Status"] = "UNCALCULATED"
        new_rows_df["Calculated At"] = None

        new_rows_df["Treaty Code"] = None
        new_rows_df["Treaty Type"] = None
        new_rows_df["Treaty Cession %"] = None
        new_rows_df["Treaty Premium"] = None
        

        columns = ', '.join(f'"{c}"' for c in new_rows_df.columns)
        placeholders = ', '.join(['?'] * len(new_rows_df.columns))

        insert_sql = f"""
            INSERT INTO "Premium With RI (Treaty)" ({columns})
            VALUES ({placeholders})
        """

        for _, row in new_rows_df.iterrows():
            cursor.execute(insert_sql, tuple(row.tolist()))

        conn.commit()
        conn.close()

        print(f"✔ {total_new_rows} rows inserted into Premium With RI (UNCALCULATED).")

    except Exception as e:
        conn.rollback()
        conn.close()
        print("❌ STEP 2 failed:", e)





def pwri_expand_with_cession():

    print("\n🔀 STEP 3: Expanding PWRI rows with treaty cession...")

    conn = connect()
    cursor = conn.cursor()

    try:
        cursor.execute("""
            INSERT INTO "Premium With RI (Treaty)" (
                "BatchCode Premium",
                "POLICY NUMBER",
                "ENDORSEMENT NUMBER",
                "RISK CATEGORY",

                "UNDERWRITING YEAR",
                "PRODUCT CODE",
                "PRODUCT DESCRIPTION",
                "INSURED NAME",
                "LOCATION OF RISK",
                "LOCATION CODE",
                "SOURCE OF BUSINESS",
                "ISSUE DATE",
                "PERIOD FROM",
                "PERIOD TO",
                "LOB",

                "GROSS PREMIUM",
                "NET RISK PREMIUM",
                "Treaty Code",
                "Treaty Type",
                "Treaty Cession %",

                "Treaty Premium",
                "RI Status"
            )
            SELECT
                pwri."BatchCode Premium",
                pwri."POLICY NUMBER",
                pwri."ENDORSEMENT NUMBER",
                pwri."RISK CATEGORY",

                pwri."UNDERWRITING YEAR",
                pwri."PRODUCT CODE",
                pwri."PRODUCT DESCRIPTION",
                pwri."INSURED NAME",
                pwri."LOCATION OF RISK",
                pwri."LOCATION CODE",
                pwri."SOURCE OF BUSINESS",
                pwri."ISSUE DATE",
                pwri."PERIOD FROM",
                pwri."PERIOD TO",
                pwri."LOB",

                pwri."GROSS PREMIUM",
                pwri."NET RISK PREMIUM",  
                ct."Treaty Code",
                ct."Treaty Type",
                ct."Cession % (Final)",

                NULL,
                'UNCALCULATED'
            FROM "Premium With RI (Treaty)" pwri
            JOIN "Cession Table" ct
                ON TRIM(UPPER(pwri."POLICY NUMBER"))
                    = TRIM(UPPER(ct."Policy Number"))
               AND TRIM(COALESCE(pwri."RISK CATEGORY",''))
                    = TRIM(COALESCE(ct."Risk Category",''))
            WHERE pwri."RI Status" = 'UNCALCULATED'
              AND NOT EXISTS (
                    SELECT 1
                    FROM "Premium With RI (Treaty)" x
                    WHERE
                        TRIM(UPPER(x."POLICY NUMBER"))
                            = TRIM(UPPER(pwri."POLICY NUMBER"))
                    AND TRIM(COALESCE(x."RISK CATEGORY",''))
                            = TRIM(COALESCE(pwri."RISK CATEGORY",''))
                    AND TRIM(UPPER(x."Treaty Code"))
                            = TRIM(UPPER(ct."Treaty Code"))
                    AND x."RI Status" = 'UNCALCULATED'
              )
        """)

        inserted = cursor.rowcount

        cursor.execute("""
            DELETE FROM "Premium With RI (Treaty)"
            WHERE "RI Status" = 'UNCALCULATED'
              AND "Treaty Code" IS NULL
        """)

        conn.commit()
        conn.close()

        print(f"✔ STEP 3 completed: {inserted} treaty rows added.")

    except Exception as e:
        conn.rollback()
        conn.close()
        print("❌ STEP 3 failed:", e)


def pwri_calculate_treaty_ri_premium():

    print("\n🧮 STEP 4: Calculating Treaty Premium...")

    conn = connect()
    cursor = conn.cursor()

    try:
        cursor.execute("""
            UPDATE "Premium With RI (Treaty)"
            SET
                "Treaty Premium" =
                    COALESCE("GROSS PREMIUM",0)
                    * COALESCE("Treaty Cession %",0),

                "RI Status" = 'CALCULATED',
                "Calculated At" = CURRENT_TIMESTAMP
            WHERE
                "RI Status" = 'UNCALCULATED'
                AND "Treaty Cession %" IS NOT NULL
        """)

        rows = cursor.rowcount
        conn.commit()
        conn.close()

        print(f"✔ STEP 4 completed: {rows} rows calculated.")

    except Exception as e:
        conn.rollback()
        conn.close()
        print("❌ STEP 4 failed:", e)

def total_premium_policies_from_cession_Table():

    print("\n🔄 STEP 5A: Refreshing RI Total Premium (Treaty) from Cession Table...")

    conn = connect()
    cursor = conn.cursor()

    try:
        # ---------------------------------------
        # STEP 5A.1 — Clear RI Total Premium (Treaty) table
        # ---------------------------------------
        cursor.execute("""
            DELETE FROM "RI Total Premium (Treaty)"
        """)

        # ---------------------------------------
        # STEP 5A.2 — Insert from Cession Table
        # (Policy + Risk + Treaty + Treaty Cession %)
        # ---------------------------------------
        cursor.execute("""
            INSERT INTO "RI Total Premium (Treaty)" (
                "Policy Number",
                "Risk Category",
                "Treaty Code",
                "Treaty Cession %"
            )
            SELECT DISTINCT
                ct."Policy Number",
                ct."Risk Category",
                ct."Treaty Code",
                ct."Cession % (Final)"
            FROM "Cession Table" ct
        """)

        rows = cursor.rowcount
        conn.commit()
        conn.close()

        print(f"✔ STEP 5A completed: {rows} rows inserted into RI Total Premium (Treaty).")

    except Exception as e:
        conn.rollback()
        conn.close()
        print("❌ STEP 5A failed:", e)

def populate_premiums_into_ri_total_premium():

    print("\n🔄 STEP 5B: Populating gross and net risk premiums into RI Total Premium (Treaty)...")

    conn = connect()
    cursor = conn.cursor()

    try:
        cursor.execute("""
            UPDATE "RI Total Premium (Treaty)"
            SET
                "Total Gross Premium" = (
                    SELECT SUM(p4."GROSS PREMIUM")
                    FROM "Premium Register Compiled" p4
                    WHERE
                        p4."POLICY NUMBER" = "RI Total Premium (Treaty)"."Policy Number"
                    AND p4."RISK CATEGORY" = "RI Total Premium (Treaty)"."Risk Category"
                ),

                "Total NET RISK PREMIUM" = (
                    SELECT SUM(p5."NET RISK PREMIUM")
                    FROM "Premium Register Compiled" p5
                    WHERE
                        p5."POLICY NUMBER" = "RI Total Premium (Treaty)"."Policy Number"
                    AND p5."RISK CATEGORY" = "RI Total Premium (Treaty)"."Risk Category"
                );
        """)

        updated_rows = cursor.rowcount
        conn.commit()
        conn.close()

        print(f"✔ STEP 5B completed: {updated_rows} rows updated (Gross & Net Risk only).")

    except Exception as e:
        conn.rollback()
        conn.close()
        print("❌ STEP 5B failed:", e)



def update_treaty_ri_premium_with_sanity_check():

    print("\n🧮 STEP 5C: Calculating Treaty Premium with premium sanity check...")

    conn = connect()

    try:
        # -------------------------------------------------
        # STEP 5C.1 — Calculate Treaty Premium
        # -------------------------------------------------
        conn.execute("""
            UPDATE "RI Total Premium (Treaty)"
            SET
                "Treaty Premium" =
                    "Total Gross Premium" * "Treaty Cession %"
        """)

        # -------------------------------------------------
        # SANITY CHECK
        # Gross ≥ Treaty RI + FAC
        # -------------------------------------------------
        sanity_df = pd.read_sql_query("""
            WITH prc_agg AS (
                SELECT
                    "POLICY NUMBER" AS policy_no,
                    "RISK CATEGORY" AS risk_cat,
                    SUM("GROSS PREMIUM") AS gross_premium,
                    SUM("FACULTATIVE OUTWARD PREMIUM") AS fac_premium
                FROM "Premium Register Compiled"
                GROUP BY
                    "POLICY NUMBER",
                    "RISK CATEGORY"
            ),
            ri_agg AS (
                SELECT
                    "Policy Number" AS policy_no,
                    "Risk Category" AS risk_cat,
                    SUM("Treaty Premium") AS treaty_premium
                FROM "RI Total Premium (Treaty)"
                GROUP BY
                    "Policy Number",
                    "Risk Category"
            )
            SELECT
                p.policy_no         AS "Policy Number",
                p.risk_cat          AS "Risk Category",
                p.gross_premium     AS "Total Gross Premium",
                r.treaty_premium    AS "Total Treaty Premium",
                p.fac_premium       AS "FAC Outwards Premium",
                (p.gross_premium
                 - (IFNULL(r.treaty_premium,0)
                    + IFNULL(p.fac_premium,0))
                ) AS "Difference"
            FROM prc_agg p
            LEFT JOIN ri_agg r
                ON p.policy_no = r.policy_no
               AND p.risk_cat  = r.risk_cat
            WHERE
                p.gross_premium
                < (IFNULL(r.treaty_premium,0)
                   + IFNULL(p.fac_premium,0))
        """, conn)

        if not sanity_df.empty:
            error_file = (
                r"E:\Resure\Working V3\Error Files"
                r"\RI_Premium_Sanity_Failure_"
                + datetime.now().strftime("%Y%m%d_%H%M%S")
                + ".xlsx"
            )

            sanity_df.to_excel(error_file, index=False)

            conn.close()
            print("❌ SANITY CHECK FAILED")
            print("📄 Error file created at:")
            print(error_file)
            return

        conn.commit()
        conn.close()

        print("✔ STEP 5C completed successfully.")
        print("✔ Sanity check PASSED: Gross ≥ (Treaty RI + FAC Outwards)")

    except Exception as e:
        conn.rollback()
        conn.close()
        print("❌ STEP 5C failed:", e)


        
def pwri_post_treaty_adjustments_with_excel():

    print("\n🧮 STEP 5D: Treaty Premium adjustment & audit file generation...")

    ADJUSTMENT_FOLDER = r"E:\Resure\Working V3\Adjustments"
    os.makedirs(ADJUSTMENT_FOLDER, exist_ok=True)

    conn = connect()
    cursor = conn.cursor()

    try:
        # =========================================================
        # STEP 5D.1 — Expected vs Actual (Treaty Type from PWRI)
        # =========================================================
        adjustment_df = pd.read_sql_query("""
            WITH pwri_actual AS (
                SELECT
                    "POLICY NUMBER" AS policy_no,
                    "RISK CATEGORY" AS risk_cat,
                    "Treaty Code"   AS treaty_code,
                    MAX("Treaty Type") AS treaty_type,
                    SUM("Treaty Premium") AS actual_treaty_premium
                FROM "Premium With RI (Treaty)"
                GROUP BY
                    "POLICY NUMBER",
                    "RISK CATEGORY",
                    "Treaty Code"
            )
            SELECT
                rtp."Policy Number",
                rtp."Risk Category",
                rtp."Treaty Code",
                p.treaty_type                AS "Treaty Type",
                rtp."Treaty Cession %",
                rtp."Total GROSS PREMIUM",
                rtp."Total NET RISK PREMIUM",
                rtp."Treaty Premium"         AS expected_treaty_premium,
                IFNULL(p.actual_treaty_premium,0) AS actual_treaty_premium,
                (rtp."Treaty Premium"
                 - IFNULL(p.actual_treaty_premium,0)
                ) AS adjustment_amount
            FROM "RI Total Premium (Treaty)" rtp
            LEFT JOIN pwri_actual p
                ON p.policy_no   = rtp."Policy Number"
               AND p.risk_cat    = rtp."Risk Category"
               AND p.treaty_code = rtp."Treaty Code"
            WHERE
                ABS(
                    rtp."Treaty Premium"
                    - IFNULL(p.actual_treaty_premium,0)
                ) > 0.0001
        """, conn)

        if adjustment_df.empty:
            conn.close()
            print("✔ STEP 5D completed: No adjustment required.")
            return

        run_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        # =========================================================
        # STEP 5D.2 — PWRI Detail (BEFORE adjustment)
        # =========================================================
        pwri_detail_df = pd.read_sql_query("""
            SELECT *
            FROM "Premium With RI (Treaty)"
            WHERE
                ("POLICY NUMBER","RISK CATEGORY","Treaty Code") IN (
                    SELECT
                        "Policy Number",
                        "Risk Category",
                        "Treaty Code"
                    FROM "RI Total Premium (Treaty)"
                )
        """, conn)

        # =========================================================
        # STEP 5D.3 — Add Final Treaty % (Excel only, SAFE SOURCE)
        # =========================================================
        final_cession_df = pd.read_sql_query("""
            SELECT
                "Policy Number",
                "Risk Category",
                "Treaty Code",
                "Treaty Cession %" AS "Final Treaty %"
            FROM "RI Total Premium (Treaty)"
        """, conn)

        pwri_detail_df = pwri_detail_df.merge(
            final_cession_df,
            left_on=["POLICY NUMBER","RISK CATEGORY","Treaty Code"],
            right_on=["Policy Number","Risk Category","Treaty Code"],
            how="left"
        )

        # ---------------------------------------------------------
        # Treaty Premium @ Final % (row-level explanation)
        # ---------------------------------------------------------
        if "GROSS PREMIUM" in pwri_detail_df.columns:
            pwri_detail_df["Treaty Premium @ Final %"] = (
                pwri_detail_df["GROSS PREMIUM"]
                * pwri_detail_df["Final Treaty %"]
            )
        else:
            pwri_detail_df["Treaty Premium @ Final %"] = None

        # =========================================================
        # STEP 5D.4 — Insert ADJUSTMENT rows into PWRI
        # =========================================================
        for _, row in adjustment_df.iterrows():
            cursor.execute("""
                INSERT INTO "Premium With RI (Treaty)" (
                    "BatchCode Premium",
                    "POLICY NUMBER",
                    "ENDORSEMENT NUMBER",
                    "RISK CATEGORY",

                    "Treaty Code",
                    "Treaty Type",
                    "Treaty Cession %",
                    "Treaty Premium",

                    "RI Status",
                    "Calculated At"
                )
                VALUES (
                    'ADJUSTMENT',
                    ?,
                    'ADJ',
                    ?,
                    ?,
                    ?,
                    ?,
                    ?,
                    'ADJUSTED',
                    CURRENT_TIMESTAMP
                )
            """, (
                row["Policy Number"],
                row["Risk Category"],
                row["Treaty Code"],
                row["Treaty Type"],
                row["Treaty Cession %"],
                row["adjustment_amount"]
            ))

        # =========================================================
        # STEP 5D.5 — Adjustment Summary (Excel)
        # =========================================================
        summary_df = adjustment_df.copy()
        summary_df["Adjustment Run Date"] = run_time
        summary_df["Remarks"] = "System-generated treaty premium adjustment"

        summary_df.rename(columns={
            "expected_treaty_premium": "Expected Treaty Premium",
            "actual_treaty_premium":   "Actual Treaty Premium (Before Adjustment)",
            "adjustment_amount":        "Adjustment Amount"
        }, inplace=True)

        # =========================================================
        # STEP 5D.6 — Write Excel Audit File
        # =========================================================
        file_path = os.path.join(
            ADJUSTMENT_FOLDER,
            f"Treaty_RI_Adjustments_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        )

        with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
            summary_df.to_excel(writer, sheet_name="Adjustment Summary", index=False)
            pwri_detail_df.to_excel(writer, sheet_name="PWRI Detail (Explained)", index=False)
            adjustment_df.to_excel(writer, sheet_name="Adjustment Rows Inserted", index=False)

        conn.commit()
        conn.close()

        print("✔ STEP 5D completed successfully.")
        print(f"✔ {len(adjustment_df)} adjustment row(s) posted.")
        print("📄 Adjustment audit file created at:")
        print(file_path)

    except Exception as e:
        conn.rollback()
        conn.close()
        print("❌ STEP 5D failed:", e)


def upload_reinsurers_from_excel():
    root = Tk()
    root.withdraw()
    root.attributes('-topmost', True)

    file_path = filedialog.askopenfilename(
        title="Select Excel File",
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )
    root.destroy()
    if not file_path:
        print("❌ No file selected.")
        return

    try:
        # Read fixed range C3:N1002 from sheet
        df = pd.read_excel(
            file_path,
            sheet_name="REINSURER LIST",
            usecols="C:N",
            skiprows=1,    # start from row 3
            nrows=1001
        )

        # Remove completely empty rows
        df = df.dropna(how="all")

        conn = connect()
        cursor = conn.cursor()

        for _, row in df.iterrows():

            # Skip rows with no REINSURERID
            if pd.isna(row.iloc[0]):
                continue

            cursor.execute("""
                INSERT INTO ReinsurersList (
                    REINSURERID,
                    REINSURERNAME,
                    ADDRESS,
                    ACCOUNTNUMBER,
                    DOMCOUNTRY,
                    LICENSENUMBER,
                    TAXREGNUMBER,
                    VATAPPLICABLE,
                    VATPERCENT,
                    CONTACTPERSON,
                    EMAIL,
                    CREDITRATING
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(REINSURERID) DO UPDATE SET
                    REINSURERNAME   = excluded.REINSURERNAME,
                    ADDRESS         = excluded.ADDRESS,
                    ACCOUNTNUMBER   = excluded.ACCOUNTNUMBER,
                    DOMCOUNTRY      = excluded.DOMCOUNTRY,
                    LICENSENUMBER  = excluded.LICENSENUMBER,
                    TAXREGNUMBER    = excluded.TAXREGNUMBER,
                    VATAPPLICABLE   = excluded.VATAPPLICABLE,
                    VATPERCENT      = excluded.VATPERCENT,
                    CONTACTPERSON   = excluded.CONTACTPERSON,
                    EMAIL           = excluded.EMAIL,
                    CREDITRATING    = excluded.CREDITRATING;
            """, (
                row.iloc[0],   # C: REINSURERID
                row.iloc[1],   # D: REINSURERNAME
                row.iloc[2],   # E: ADDRESS
                row.iloc[3],   # F: ACCOUNTNUMBER
                row.iloc[4],   # G: DOMCOUNTRY
                row.iloc[5],   # H: LICENSENUMBER
                row.iloc[6],   # I: TAXREGNUMBER
                row.iloc[7],   # J: VATAPPLICABLE
                row.iloc[8],   # K: VATPERCENT
                row.iloc[9],   # L: CONTACTPERSON
                row.iloc[10],  # M: EMAIL
                row.iloc[11]   # N: CREDITRATING
            ))

        conn.commit()
        conn.close()

        print("✔ Reinsurers uploaded successfully (table structure aligned).")

    except Exception as e:
        print("❌ Upload failed:", e)


def upload_brokers_from_excel():
    root = Tk()
    root.withdraw()
    root.attributes('-topmost', True)

    file_path = filedialog.askopenfilename(
        title="Select Excel File",
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )
    root.destroy()
    if not file_path:
        print("❌ No file selected.")
        return

    try:
        # Read fixed range C3:N1002 from sheet
        df = pd.read_excel(
            file_path,
            sheet_name="BROKER LIST",
            usecols="C:N",
            skiprows=1,    # start from row 3
            nrows=1001
        )

        # Remove completely empty rows
        df = df.dropna(how="all")

        conn = connect()
        cursor = conn.cursor()

        for _, row in df.iterrows():

            # Skip rows with no REINSURERID
            if pd.isna(row.iloc[0]):
                continue

            cursor.execute("""
                INSERT INTO BrokersList (
                    BROKERID,
                    BROKERNAME,
                    ADDRESS,
                    ACCOUNTNUMBER,
                    DOMCOUNTRY,
                    LICENSENUMBER,
                    TAXREGNUMBER,
                    VATAPPLICABLE,
                    VATPERCENT,
                    CONTACTPERSON,
                    EMAIL,
                    CREDITRATING
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(BROKERID) DO UPDATE SET
                    BROKERNAME   = excluded.BROKERNAME,
                    ADDRESS         = excluded.ADDRESS,
                    ACCOUNTNUMBER   = excluded.ACCOUNTNUMBER,
                    DOMCOUNTRY      = excluded.DOMCOUNTRY,
                    LICENSENUMBER  = excluded.LICENSENUMBER,
                    TAXREGNUMBER    = excluded.TAXREGNUMBER,
                    VATAPPLICABLE   = excluded.VATAPPLICABLE,
                    VATPERCENT      = excluded.VATPERCENT,
                    CONTACTPERSON   = excluded.CONTACTPERSON,
                    EMAIL           = excluded.EMAIL,
                    CREDITRATING    = excluded.CREDITRATING;
            """, (
                row.iloc[0],   # C: BROKERID
                row.iloc[1],   # D: BROKERNAME
                row.iloc[2],   # E: ADDRESS
                row.iloc[3],   # F: ACCOUNTNUMBER
                row.iloc[4],   # G: DOMCOUNTRY
                row.iloc[5],   # H: LICENSENUMBER
                row.iloc[6],   # I: TAXREGNUMBER
                row.iloc[7],   # J: VATAPPLICABLE
                row.iloc[8],   # K: VATPERCENT
                row.iloc[9],   # L: CONTACTPERSON
                row.iloc[10],  # M: EMAIL
                row.iloc[11]   # N: CREDITRATING
            ))

        conn.commit()
        conn.close()

        print("✔ Brokers uploaded successfully (table structure aligned).")

    except Exception as e:
        print("❌ Upload failed:", e)
        


def menu():
    while True:
        print("\n--- Reinsurance DB Menu ---")
        print("1. Add Treaty")
        print("2. View All Treaties")
        print("3. Update Treaty")
        print("4. Delete Treaty")
        print("5. Reinsurer List Upload")
        print("6. Broker List Upload")
        print("7. Upload Basic Treaty Details → Master Table")
        print("9. Upload CAPACITY → Capacity Table")
        print("10. Upload PANEL → Reinsurance Panel")
        print("11. Upload PREMIUM → Premium Register Raw")
        print("12. Compile Premium Data")
        print("13. Populate and Expand Cession Calculations (New Risks Only)")
        print("14. Apply and Approve Cession Overrides")
        print("15. Append Cession Calculations → Cession Table")
        print("16. Apply Specific Policy Overrides (OVERRIDDEN)")
        print("17. Upload PAID → Paid Register Raw")
        print("18. Compile PAID Data")
        print("19. Run Premium With RI Process")
        print("8. Exit")


        choice = input("Select option (1-19): ")
        if choice == "1":
            add_batch()
        elif choice == "2":
            view_treaties()
        elif choice == "3":
            update_treaty()
        elif choice == "4":
            delete_treaty()
        elif choice == "5":
            debug_list_tables()
            upload_reinsurers_from_excel()    
        elif choice == "6":
            upload_brokers_from_excel() 
        elif choice == "7":
             upload_primary_to_master_table()
        elif choice == "9":
             upload_capacity_to_db()
        elif choice == "10":
             upload_panel_to_db()
        elif choice == "11":
             upload_premium_to_db()
        elif choice == "12":
             compile_premium_data()
        elif choice == "13":
             populate_cession_calculations_for_new_risks()
             expand_cession_calculations_many_to_many()
             calculate_quota_and_surplus_cession()
        elif choice == "14":
             apply_and_approve_cession_overrides()
        elif choice == "15":
             append_cession_calculations_to_cession_table()
             generate_cession_override_template()
        elif choice == "16":
             apply_specific_cession_overrides()
        elif choice == "17":
             upload_paid_to_db()
        elif choice == "18":
             compile_paid_data()
        elif choice == "19":
             pwri_batch_sanity_check()
             pwri_insert_new_premium_rows()
             pwri_expand_with_cession()
             pwri_calculate_treaty_ri_premium()
             total_premium_policies_from_cession_Table()
             populate_premiums_into_ri_total_premium()
             update_treaty_ri_premium_with_sanity_check()
             pwri_post_treaty_adjustments_with_excel()
        elif choice == "8":
            print("Exiting program...")
            break
        else:
            print("❌ Invalid choice. Try again!")

menu()










