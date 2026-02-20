from flask import Flask, render_template, request, redirect, url_for, send_file, jsonify
from numpy import where
import pandas as pd
import mysql.connector
from mysql.connector import pooling
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from datetime import datetime
import os

app = Flask(__name__)

# ====================== DATABASE CONNECTION POOL ======================
db_config = {
    "host": "127.0.0.1",
    "user": "root",
    "password": "Vinit09@",
    "database": "cdc_detail",
    "autocommit": True,
    "pool_name": "mypool",
    "pool_size": 5,
    "pool_reset_session": True
}

# Create connection pool
connection_pool = pooling.MySQLConnectionPool(**db_config)

def get_db_connection():
    """Get a connection from the pool"""
    try:
        return connection_pool.get_connection()
    except mysql.connector.Error as err:
        print(f"Error getting connection: {err}")
        # If pool fails, create a new connection
        return mysql.connector.connect(
            host=db_config["host"],
            user=db_config["user"],
            password=db_config["password"],
            database=db_config["database"],
            autocommit=True
        )

# ====================== MAIN DASHBOARD ======================
@app.route('/')
def main_dashboard():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    
    try:
        departments = {
            1: "BCA",
            2: "BSc",
            3: "CSE",
            4: "ECE",
            5: "EEE",
            6: "MBA",
            7: "MECH"
        }

        college = request.args.get("college", "all")
        department = request.args.get("department", "all")
        specialization = request.args.get("specialization", "all")

    # ======================
    # COMMON FILTER
    # ======================
        conditions = []
        params = []

        if college != "all":
            conditions.append("Institution_Name = %s")
            params.append(college)

        if department != "all":
            conditions.append("Department = %s")
            params.append(department)

        if specialization != "all":
            conditions.append("Specialization = %s")
            params.append(specialization)

        where = ""
        if conditions:
            where = " WHERE " + " AND ".join(conditions)

        print("DEBUG SQL:", where, params)
        print("college:", college)
        print("department:", department)
        print("specialization:", specialization)
        print("params:", params)


        # ---------- TOTAL STUDENTS ----------
        cursor.execute(
            f"SELECT COUNT(*) AS total FROM StudentData {where}",
            params
        )
        total_students = cursor.fetchone()["total"]


        # ---------- PLACED STUDENTS ----------
        placed_where = where + (" AND " if where else " WHERE ") + "Company_Placed IS NOT NULL AND Company_Placed != ''"
        cursor.execute(
            f"SELECT COUNT(*) AS placed FROM StudentData {placed_where}",
            params
        )
        placed_students = cursor.fetchone()["placed"]


        # ---------- MALE STUDENTS ----------
        male_where = where + (" AND " if where else " WHERE ") + "Gender = 'Male'"
        cursor.execute(
            f"SELECT COUNT(*) AS male FROM StudentData {male_where}",
            params
        )
        male_students = cursor.fetchone()["male"]


        # ---------- FEMALE STUDENTS ----------
        female_where = where + (" AND " if where else " WHERE ") + "Gender = 'Female'"
        cursor.execute(
            f"SELECT COUNT(*) AS female FROM StudentData {female_where}",
            params
        )
        female_students = cursor.fetchone()["female"]


        # ---------- COMPANIES ----------
        companies_where = where + (" AND " if where else " WHERE ") + "Company_Placed IS NOT NULL AND Company_Placed <> ''"
        cursor.execute(
            f"SELECT COUNT(DISTINCT Company_Placed) AS companies FROM StudentData {companies_where}",
            params
        )
        total_companies = cursor.fetchone()["companies"]


        # ---------- PLACEMENT PERCENTAGE ----------
        placement_percent = round((placed_students / total_students) * 100, 2) if total_students else 0

        return render_template(
                "nhcedashboard.html",
                total_students=total_students,
                placed_students=placed_students,
                placement_percent=placement_percent,
                male_students=male_students,
                female_students=female_students,
                # avg_offers=avg_offers,
                total_companies=total_companies,
                branches=departments
            )
    finally:
        cursor.close()
        conn.close()

# ====================== Get Colleges API ======================
@app.route("/api/colleges")
def get_colleges():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    
    try:
        cursor.execute("""
            SELECT DISTINCT Institution_Name
            FROM StudentData
            WHERE Institution_Name IS NOT NULL
              AND Institution_Name <> ''
        """)

        colleges = [row["Institution_Name"] for row in cursor.fetchall()]
        return jsonify(colleges)
    finally:
        cursor.close()
        conn.close()

# ====================== Get Department API ======================
@app.route("/api/departments")
def get_departments():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    
    try:
        college = request.args.get("college")

        sql = """
            SELECT DISTINCT Department
            FROM StudentData
            WHERE Institution_Name = %s
            AND Department IS NOT NULL
            ORDER BY Department
        """

        cursor.execute(sql, (college,))
        rows = cursor.fetchall()

        return jsonify([r["Department"] for r in rows])
    finally:
        cursor.close()
        conn.close()

# ====================== Get Specializations API (NEW) ======================
@app.route("/api/specializations")
def get_specializations():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    
    try:
        college = request.args.get("college")
        department = request.args.get("department")

        sql = """
            SELECT DISTINCT Specialization
            FROM StudentData
            WHERE Institution_Name = %s
            AND Department = %s
            AND Specialization IS NOT NULL
            AND Specialization != ''
            ORDER BY Specialization
        """

        cursor.execute(sql, (college, department))
        rows = cursor.fetchall()

        return jsonify([r["Specialization"] for r in rows])
    finally:
        cursor.close()
        conn.close()




# ====================== DASHBOARD API ======================
@app.route("/api/dashboard-data")
def dashboard_data():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    
    try:
        college = request.args.get("college", "all")
        department = request.args.get("department", "all")
        specialization = request.args.get("specialization", "all")

    # COMMON FILTER
        conditions = []
        params = []

        if college != "all":
            conditions.append("Institution_Name = %s")
            params.append(college)

        if department != "all":
            conditions.append("Department = %s")
            params.append(department)

        if specialization != "all":
            conditions.append("Specialization = %s")
            params.append(specialization)

        base_where = ""
        if conditions:
            base_where = " WHERE " + " AND ".join(conditions)

        # ======================================================
        # 1️⃣ Placement Status
        # ======================================================
        sql = """
        SELECT 
            CASE 
                WHEN Company_Placed IS NOT NULL AND Company_Placed!=''
                THEN 'Placed'
                ELSE 'Not Placed'
            END AS status,
            COUNT(*) AS count
            FROM StudentData
        """ + base_where + " GROUP BY status"

        cursor.execute(sql, params)
        placement = cursor.fetchall()

        # ======================================================
        # 2️⃣ Branch-wise Placed
        # ======================================================
        sql = """
        SELECT 
            Department AS branch,
            COUNT(*) AS count
            FROM StudentData
        """ + base_where

        if base_where:
            sql += " AND Company_Placed IS NOT NULL AND Company_Placed!=''"
        else:
            sql += " WHERE Company_Placed IS NOT NULL AND Company_Placed!=''"

        sql += " GROUP BY Department"

        cursor.execute(sql, params)
        branch_chart = cursor.fetchall()

        # ======================================================
        # 3️⃣ Salary Distribution
        # ======================================================
        sql = """
            SELECT
                CASE
                    WHEN Salary_Max < 300000 THEN '<3'
                    WHEN Salary_Max < 500000 THEN '3-5'
                    WHEN Salary_Max < 800000 THEN '5-8'
                    WHEN Salary_Max < 1200000 THEN '8-12'
                    WHEN Salary_Max < 2000000 THEN '12-20'
                    WHEN Salary_Max < 3000000 THEN '20-30'
                    ELSE '30+'
                END AS label,
                COUNT(*) AS count
            FROM StudentData
        """ + base_where

        if base_where:
            sql += " AND Salary_Max IS NOT NULL"
        else:
            sql += " WHERE Salary_Max IS NOT NULL"

        sql += " GROUP BY label"

        cursor.execute(sql, params)
        package_chart = cursor.fetchall()

        # ======================================================
        # 4️⃣ Top Companies
        # ======================================================
        sql = """
            SELECT 
                TRIM(company) AS company,
                COUNT(*) AS count
            FROM StudentData,
            JSON_TABLE(
                CONCAT('["', REPLACE(Company_Placed, ',', '","'), '"]'),
                '$[*]' COLUMNS (company VARCHAR(100) PATH '$')
            ) jt
        """ + base_where

        if base_where:
            sql += " AND Company_Placed IS NOT NULL AND Company_Placed!=''"
        else:
            sql += " WHERE Company_Placed IS NOT NULL AND Company_Placed!=''"

        sql += """
            GROUP BY company
            ORDER BY count DESC
            LIMIT 10
        """

        cursor.execute(sql, params)
        companies = cursor.fetchall()

        # ======================================================
        # 5️⃣ Top Performers Table
        # ======================================================
        sql = """
            SELECT 
                Name_of_student AS student_name,
                Specialization AS branch,
                Company_Placed AS company,
                FLOOR(CAST(Salary_Max AS UNSIGNED) / 100000) AS package_lpa,
                'Placed' AS status
            FROM StudentData
        """ + base_where

        if base_where:
            sql += " AND CAST(Salary_Max AS UNSIGNED) > 0"
        else:
            sql += " WHERE CAST(Salary_Max AS UNSIGNED) > 0"

        sql += " ORDER BY Salary_Max DESC LIMIT 15"

        cursor.execute(sql, params)
        table = cursor.fetchall()

        # ======================================================
        # 6️⃣ KPIs
        # ======================================================

        # ---------- TOTAL STUDENTS ----------
        cursor.execute(
            f"SELECT COUNT(*) AS total FROM StudentData {base_where}",
            params
        )
        total_students = cursor.fetchone()["total"]


        # ---------- PLACED STUDENTS ----------
        placed_where = base_where + (" AND " if base_where else " WHERE ") + "Company_Placed IS NOT NULL AND Company_Placed != ''"
        cursor.execute(
            f"SELECT COUNT(*) AS placed FROM StudentData {placed_where}",
            params
        )
        placed_students = cursor.fetchone()["placed"]


        # ---------- MALE STUDENTS ----------
        male_where = base_where + (" AND " if base_where else " WHERE ") + "Gender = 'Male'"
        cursor.execute(
            f"SELECT COUNT(*) AS male FROM StudentData {male_where}",
            params
        )
        male_students = cursor.fetchone()["male"]


        # ---------- FEMALE STUDENTS ----------
        female_where = base_where + (" AND " if base_where else " WHERE ") + "Gender = 'Female'"
        cursor.execute(
            f"SELECT COUNT(*) AS female FROM StudentData {female_where}",
            params
        )
        female_students = cursor.fetchone()["female"]


        # ---------- PLACEMENT RATE ----------
        placement_rate = round(
            (placed_students / total_students) * 100, 1
        ) if total_students else 0

        

        # ======================================================
        # FINAL JSON
        # ======================================================
        return jsonify({
            "kpis": {
                "total_students": total_students,
                "placed_students": placed_students,
                "male_students": male_students,
                "female_students": female_students,
                "placement_rate": placement_rate
            },
            "placement": placement,
            "branch_chart": branch_chart,
            "package_chart": package_chart,
            "companies": companies,
            "table": table
        })
    finally:
        cursor.close()
        conn.close()



# ---------------------- Helper Functions ---------------------------
def normalize_salary(val):
    """
    Converts LPA to salary if needed.
    Handles None / NaN safely.
    """
    if val is None or pd.isna(val):
        return None

    try:
        val = float(val)
        # If user enters LPA (e.g., 35), keep as is since we're storing LPA now
        return val
    except:
        return None


def normalize_stipend(val):
    """
    Handles stipend values safely
    """
    if val is None or pd.isna(val):
        return None
    
    try:
        return int(float(val))
    except:
        return None


# ---------------------- Placement Management---------------------------
@app.route('/manage', methods=['GET', 'POST'])
def manage_placement():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    message = None

    try:
        if request.method == 'POST':
            reg_no = request.form.get('Registeration_Number')
            company = request.form.get('Company_Placed')
            designation = request.form.get('Designation')
            campus_category = request.form.get('Campus_Category')
            domestic = request.form.get('Domestic_International')
            offer_category = request.form.get('Offer_Category')
            stipend = normalize_stipend(request.form.get('Stipend'))
            salary_min = normalize_salary(request.form.get('Salary_Min'))
            salary_max = normalize_salary(request.form.get('Salary_Max'))

            # Check if RN exists
            cursor.execute(
                "SELECT Registeration_Number FROM StudentData WHERE Registeration_Number=%s",
                (reg_no,)
            )
            student = cursor.fetchone()

            if not student:
                message = "❌ Registration Number not found."
            else:
                cursor.execute("""
                    UPDATE StudentData
                    SET Company_Placed=%s,
                        Designation=%s,
                        Campus_Category=%s,
                        Domestic_International=%s,
                        Offer_Category=%s,
                        Stipend=%s,
                        Salary_Min=%s,
                        Salary_Max=%s
                    WHERE Registeration_Number=%s
                """, (
                    company, designation, campus_category,
                    domestic, offer_category, stipend, salary_min,
                    salary_max, reg_no
                ))
                conn.commit()
                message = "✅ Placement updated successfully!"

    except Exception as e:
        print("ERROR:", e)
        message = f"❌ Error: {e}"

    # ✅ ALWAYS RUN (not inside except)
    cursor.execute("""
        SELECT Registeration_Number, Name_of_student, Specialization, Batch,
               Company_Placed, Designation, Campus_Category, Domestic_International, Offer_Category,
               Stipend, Salary_Min, Salary_Max
        FROM StudentData
        WHERE Company_Placed IS NOT NULL AND Company_Placed != ''
        ORDER BY Registeration_Number DESC
        LIMIT 10
    """)
    students = cursor.fetchall()

    cursor.close()
    conn.close()

    # ✅ FINAL RETURN (always executes)
    return render_template('index.html', students=students, message=message)


# ====================== EXCEL UPLOAD ======================
@app.route('/upload', methods=['POST'])
def upload_excel():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    
    try:
        file = request.files.get('excel')
        if not file:
            return redirect(url_for('manage_placement'))

        # Read Excel file
        df = pd.read_excel(file)
        
        # Normalize column names
        df.columns = (
            df.columns
            .str.strip()
            .str.replace(" ", "_")
            .str.replace("/", "_")
        )

        # Convert NaN to None
        df = df.where(pd.notnull(df), None)

        # Required columns
        required_cols = [
            'Name_of_student',
            'Registeration_Number',
            'Specialization',
            'Batch'
        ]

        missing = [c for c in required_cols if c not in df.columns]
        if missing:
            return f"❌ Missing required columns in Excel: {', '.join(missing)}", 400

        # Replace the for loop section with this:
        for _, row in df.iterrows():
            # Helper function to convert NaN to None
            def get_value(key):
                val = row.get(key)
                return None if pd.isna(val) else val
            
            # Normalize values
            salary_min = normalize_salary(get_value('Salary_Min'))
            salary_max = normalize_salary(get_value('Salary_Max'))
            stipend = normalize_stipend(get_value('Stipend'))

            # Check if student exists
            cursor.execute(
                "SELECT Registeration_Number FROM StudentData WHERE Registeration_Number = %s",
                (get_value('Registeration_Number'),)
            )
            exists = cursor.fetchone()
            cursor.fetchall()  # ← Add this to consume any remaining results

            if exists:
                # Update existing record
                cursor.execute("""
                    UPDATE StudentData
                    SET Name_of_student = %s,
                        Institution_Name = %s,
                        Department = %s,
                        Specialization = %s,
                        Batch = %s,
                        Company_Placed = %s,
                        Designation = %s,
                        Campus_Category = %s,
                        Offer_Category = %s,
                        Stipend = %s,
                        Salary_Min = %s,
                        Salary_Max = %s
                    WHERE Registeration_Number = %s
                """, (
                    get_value('Name_of_student'),
                    get_value('Institution_Name'),
                    get_value('Department'),
                    get_value('Specialization'),
                    get_value('Batch'),
                    get_value('Company_Placed'),
                    get_value('Designation'),
                    get_value('Campus_Category'),
                    get_value('Offer_Category'),
                    stipend,
                    salary_min,
                    salary_max,
                    get_value('Registeration_Number')
                ))
            else:
                # Insert new record
                cursor.execute("""
                    INSERT INTO StudentData
                    (Name_of_student, Registeration_Number, Institution_Name, Department,
                    Specialization, Batch, Company_Placed, Designation, Campus_Category,
                    Offer_Category, Stipend, Salary_Min, Salary_Max)
                    VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                """, (
                    get_value('Name_of_student'),
                    get_value('Registeration_Number'),
                    get_value('Institution_Name'),
                    get_value('Department'),
                    get_value('Specialization'),
                    get_value('Batch'),
                    get_value('Company_Placed'),
                    get_value('Designation'),
                    get_value('Campus_Category'),
                    get_value('Offer_Category'),
                    stipend,
                    salary_min,
                    salary_max
                ))

        conn.commit()
        return redirect(url_for('manage_placement'))
    except Exception as e:
        print(f"Error in upload: {str(e)}")
        conn.rollback()
        return f"❌ Error uploading file: {str(e)}", 500
    finally:
        cursor.close()
        conn.close()


# ====================== EXCEL DOWNLOAD - PLACED STUDENTS ======================
@app.route('/download')
def download_excel():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    
    try:
        # Get only placed students
        cursor.execute("""
            SELECT 
                Registeration_Number as 'Registration Number',
                Name_of_student as 'Student Name',
                Institution_Name as 'Institution',
                Department,
                Specialization as 'Branch',
                Batch,
                Company_Placed as 'Company',
                Designation,
                Campus_Category as 'Campus Type',
                Offer_Category as 'Offer Type',
                Stipend,
                Salary_Min as 'Min Package (LPA)',
                Salary_Max as 'Max Package (LPA)'
            FROM StudentData
            WHERE Company_Placed IS NOT NULL AND Company_Placed != ''
            ORDER BY Batch DESC, Salary_Max DESC
        """)
        data = cursor.fetchall()

        if not data:
            return "No placed students found", 404

        # Create Excel workbook with openpyxl for better formatting
        wb = Workbook()
        ws = wb.active
        ws.title = "Placed Students"

        # Headers
        headers = list(data[0].keys())
        
        # Style for headers
        header_font = Font(bold=True, color="FFFFFF", size=11)
        header_fill = PatternFill(start_color="1E40AF", end_color="1E40AF", fill_type="solid")
        header_alignment = Alignment(horizontal="center", vertical="center")
        
        # Write headers
        for col_num, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_num, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment

        # Write data
        for row_num, row_data in enumerate(data, 2):
            for col_num, (key, value) in enumerate(row_data.items(), 1):
                cell = ws.cell(row=row_num, column=col_num, value=value)
                cell.alignment = Alignment(horizontal="left", vertical="center")

        # Auto-adjust column widths
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column_letter].width = adjusted_width

        # Freeze header row
        ws.freeze_panes = "A2"

        # Save file
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        file_path = f"Placed_Students_Report_{timestamp}.xlsx"
        wb.save(file_path)
        
        return send_file(file_path, as_attachment=True, download_name=f"Placed_Students_{timestamp}.xlsx")
    except Exception as e:
        print(f"Error in download: {str(e)}")
        return f"Error generating report: {str(e)}", 500
    finally:
        cursor.close()
        conn.close()


# ====================== EXCEL DOWNLOAD - ALL STUDENTS ======================
@app.route('/download_all')
def download_all_students():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    
    try:
        # Get all students
        cursor.execute("""
            SELECT 
                Registeration_Number as 'Registration Number',
                Name_of_student as 'Student Name',
                Institution_Name as 'Institution',
                Department,
                Specialization as 'Branch',
                Batch,
                Company_Placed as 'Company',
                Designation,
                Campus_Category as 'Campus Type',
                Offer_Category as 'Offer Type',
                Stipend,
                Salary_Min as 'Min Package (LPA)',
                Salary_Max as 'Max Package (LPA)'
            FROM StudentData
            ORDER BY Batch DESC, Name_of_student
        """)
        data = cursor.fetchall()

        if not data:
            return "No students found", 404

        # Create Excel with formatting
        wb = Workbook()
        ws = wb.active
        ws.title = "All Students"

        # Headers
        headers = list(data[0].keys())
        
        # Header styling
        header_font = Font(bold=True, color="FFFFFF", size=11)
        header_fill = PatternFill(start_color="059669", end_color="059669", fill_type="solid")
        header_alignment = Alignment(horizontal="center", vertical="center")
        
        # Write headers
        for col_num, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_num, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment

        # Write data with conditional formatting
        for row_num, row_data in enumerate(data, 2):
            has_company = row_data.get('Company') is not None and row_data.get('Company') != ''
            
            for col_num, (key, value) in enumerate(row_data.items(), 1):
                cell = ws.cell(row=row_num, column=col_num, value=value)
                cell.alignment = Alignment(horizontal="left", vertical="center")
                
                # Highlight placed students with light green background
                if has_company:
                    cell.fill = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")

        # Auto-adjust column widths
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column_letter].width = adjusted_width

        # Freeze header row
        ws.freeze_panes = "A2"

        # Save file
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        file_path = f"All_Students_Report_{timestamp}.xlsx"
        wb.save(file_path)
        
        return send_file(file_path, as_attachment=True, download_name=f"All_Students_{timestamp}.xlsx")
    except Exception as e:
        print(f"Error in download_all: {str(e)}")
        return f"Error generating report: {str(e)}", 500
    finally:
        cursor.close()
        conn.close()



# ====================== Student DATA ======================
@app.route('/students')
def student_page():
    return render_template('DataView.html')
# -----------------------------------------------------------

@app.route('/api/students')
def students_api():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)

    try:
        draw = int(request.args.get("draw", 1))
        start = int(request.args.get("start", 0))
        length = int(request.args.get("length", 10))
        search_value = request.args.get("search[value]", "").strip()

        order_column_index = int(request.args.get("order[0][column]", 0))
        order_direction = request.args.get("order[0][dir]", "asc")

        columns = [
            "Registeration_Number",
            "Name_of_student",
            "Institution_Name",
            "Department",
            "Specialization",
            "Batch",
            "Company_Placed",
            "Stipend",
            "Salary_Max"
        ]

        order_column = columns[order_column_index]

        base_query = "FROM StudentData WHERE 1=1"
        params = []

        # FIXED: Now searches ALL columns including Registration Number
        if search_value:
            base_query += """
            AND (
                Registeration_Number LIKE %s
                OR Name_of_student LIKE %s
                OR Institution_Name LIKE %s
                OR Department LIKE %s
                OR Specialization LIKE %s
                OR Batch LIKE %s
                OR Company_Placed LIKE %s
            )
            """
            like = f"%{search_value}%"
            # Add search value 7 times (once for each column)
            params.extend([like, like, like, like, like, like, like])

        # Get total records count (without search filter)
        cursor.execute("SELECT COUNT(*) AS total FROM StudentData")
        records_total = cursor.fetchone()["total"]

        # Get filtered records count (with search filter)
        cursor.execute(f"SELECT COUNT(*) AS filtered {base_query}", params)
        records_filtered = cursor.fetchone()["filtered"]

        # Get the actual data
        data_query = f"""
            SELECT
                Registeration_Number AS registration_number,
                Name_of_student AS student_name,
                Institution_Name AS institution_name,
                Department AS department,
                Specialization AS branch,
                Batch AS batch,
                Company_Placed AS company,
                Stipend AS stipend,
                FLOOR(CAST(REPLACE(Salary_Max, ',', '') AS UNSIGNED) / 100000) AS package_lpa
            {base_query}
            ORDER BY {order_column} {order_direction}
            LIMIT %s OFFSET %s
        """

        # Add pagination parameters
        params.extend([length, start])
        cursor.execute(data_query, params)
        data = cursor.fetchall()

        return jsonify({
            "draw": draw,
            "recordsTotal": records_total,
            "recordsFiltered": records_filtered,
            "data": data
        })
    except Exception as e:
        # Log the error for debugging
        print(f"Error in students_api: {str(e)}")
        return jsonify({
            "draw": draw,
            "recordsTotal": 0,
            "recordsFiltered": 0,
            "data": [],
            "error": str(e)
        }), 500
    finally:
        cursor.close()
        conn.close()



# ====================== RUN APP ======================
if __name__ == '__main__':
    app.run(debug=True)