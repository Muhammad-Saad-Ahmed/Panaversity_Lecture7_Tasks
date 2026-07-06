import os
import pandas as pd
import numpy as np

def grade_to_percentage(letter_grade):
    """Convert letter grade to minimum percentage needed"""
    grade_map = {
        'A+': 95, 'A': 90, 'A-': 85,
        'B+': 80, 'B': 75, 'B-': 70,
        'C+': 65, 'C': 60, 'C-': 55,
        'D': 50, 'F': 0
    }
    return grade_map.get(letter_grade, 0)

def calculate_current_grades(policy_path, grades_path):
    # Verify files exist before running calculations
    if not os.path.exists(policy_path):
        raise FileNotFoundError(f"Could not find file at: {policy_path}")
    if not os.path.exists(grades_path):
        raise FileNotFoundError(f"Could not find file at: {grades_path}")

    # Load the datasets verbatim by their file names (NO CACHING - reads fresh every time)
    # Skip first 2 rows (title + blank) to read actual headers at row 2, then read only 4 data rows
    df_policy = pd.read_excel(policy_path, sheet_name='Grading Policy', header=2, nrows=4)
    df_grades = pd.read_excel(grades_path, sheet_name='Student Grades')

    # Parse grading policy from Excel file
    policy = {}
    for idx, row in df_policy.iterrows():
        if pd.notna(row['Category']) and row['Category'] not in ['GRADING SCALE', 'ADDITIONAL POLICIES']:
            category = row['Category'].lower().replace(' ', '_')

            # Extract drop count from Special Rules if 'Lowest Dropped' column doesn't exist
            drop_count = 0
            if 'Lowest Dropped' in df_policy.columns and pd.notna(row['Lowest Dropped']):
                drop_count = int(row['Lowest Dropped'])
            elif 'Special Rules' in df_policy.columns and pd.notna(row['Special Rules']):
                # Parse "Drop lowest" from special rules text
                special_rules = str(row['Special Rules']).lower()
                if 'drop lowest' in special_rules:
                    drop_count = 1  # Default to dropping 1 if "drop lowest" is mentioned

            policy[category] = {
                'weight': float(str(row['Weight']).strip('%')) / 100,
                'items': int(row['Items']) if pd.notna(row['Items']) else 0,
                'drop_lowest': drop_count,
                'special_rules': row['Special Rules'] if pd.notna(row['Special Rules']) else ''
            }

    print("\n=== GRADING POLICY LOADED ===")
    for category, details in policy.items():
        print(f"{category.replace('_', ' ').title()}: Weight={details['weight']*100}%, Items={details['items']}, Drop={details['drop_lowest']}")
    print("=" * 40 + "\n")

    # Identify relevant evaluation columns dynamically
    assignment_cols = [c for c in df_grades.columns if 'Assignment' in c]
    quiz_cols = [c for c in df_grades.columns if 'Quiz' in c]

    results = []

    for idx, row in df_grades.iterrows():
        # 1. Process Assignments using policy
        assign_scores = [row[col] for col in assignment_cols if pd.notna(row[col])]
        assignments_policy = policy.get('assignments', {})
        drop_count = assignments_policy.get('drop_lowest', 0)

        # Check special rule: Drop if any assignment < 80
        special_rules = assignments_policy.get('special_rules', '').lower()
        dropped_due_to_low_assignment = False
        # Match various phrasings including typo "assigment"
        if ('drop' in special_rules and 'less' in special_rules and '80' in special_rules) or \
           'drop if assignment < 80' in special_rules or 'drop if assigment less' in special_rules:
            if any(score < 80 for score in assign_scores):
                dropped_due_to_low_assignment = True

        for _ in range(drop_count):
            if len(assign_scores) > 1:
                assign_scores.remove(min(assign_scores))
        avg_assignment = np.mean(assign_scores) if assign_scores else 0

        # 2. Process Quizzes using policy
        quiz_scores = [row[col] for col in quiz_cols if pd.notna(row[col])]
        quizzes_policy = policy.get('quizzes', {})
        drop_count = quizzes_policy.get('drop_lowest', 0)

        for _ in range(drop_count):
            if len(quiz_scores) > 1:
                quiz_scores.remove(min(quiz_scores))
        avg_quiz = np.mean(quiz_scores) if quiz_scores else 0

        # 3. Process Exams
        midterm = row['Midterm Exam'] if pd.notna(row['Midterm Exam']) else 0
        final = row['Final Exam'] if pd.notna(row['Final Exam']) else None

        # Grade replacement policy application: Final exam can replace midterm if higher
        if final is not None and final > midterm:
            midterm = final

        # 4. Weighting Logic using policy weights
        weights = {
            'assignment': policy.get('assignments', {}).get('weight', 0.30),
            'quiz': policy.get('quizzes', {}).get('weight', 0.20),
            'midterm': policy.get('midterm_exam', {}).get('weight', 0.20),
            'final': policy.get('final_exam', {}).get('weight', 0.30)
        }

        earned_points = (avg_assignment * weights['assignment'] +
                         avg_quiz * weights['quiz'] +
                         midterm * weights['midterm'])

        total_possible_weight = weights['assignment'] + weights['quiz'] + weights['midterm']

        if final is not None:
            earned_points += final * weights['final']
            total_possible_weight += weights['final']

        # Normalize to a 100-point scale
        current_score = (earned_points / total_possible_weight)

        # 5. Determine Letter Grade based on the grading scale
        if current_score >= 90:
            letter_grade = 'A'
        elif current_score >= 70:
            letter_grade = 'B'
        elif current_score >= 55:
            letter_grade = 'C'
        elif current_score >= 50:
            letter_grade = 'D'
        else:
            letter_grade = 'F'

        # Enforce strict policy: Must score minimum 50% on Final Exam to pass if Final exists
        final_exam_policy = policy.get('final_exam', {}).get('special_rules', '')
        if final is not None and 'minimum 50%' in final_exam_policy.lower() and final < 50:
            letter_grade = 'F'

        # Apply dropped status if assignment < 80 rule triggered
        if dropped_due_to_low_assignment:
            final_needed_status = "DROPPED (Assignment < 80%)"
            letter_grade = 'F'

        # Calculate final exam score needed to reach target grade
        target_grade = row['Target Grades']

        if not dropped_due_to_low_assignment:
            final_needed_status = ""

        if pd.notna(target_grade) and not dropped_due_to_low_assignment:
            target_pct = grade_to_percentage(target_grade)

            if final is None:
                # SCENARIO 1: Student hasn't taken final yet - calculate needed score
                # Grade replacement rule: if final > midterm, final replaces midterm
                # This creates a circular dependency, so we try BOTH cases

                assign_part = avg_assignment * weights['assignment']
                quiz_part = avg_quiz * weights['quiz']
                midterm_part = midterm * weights['midterm']

                # Case A: Assume NO replacement (final <= midterm)
                final_no_repl = (target_pct - assign_part - quiz_part - midterm_part) / weights['final']

                # Case B: Assume replacement happens (final > midterm, so final weight = midterm+final)
                final_with_repl = (target_pct - assign_part - quiz_part) / (weights['midterm'] + weights['final'])

                # Pick the case that is self-consistent
                if final_no_repl <= midterm:
                    # No replacement needed, Case A is consistent
                    final_score_needed = final_no_repl
                else:
                    # Replacement happens, Case B is consistent (assuming final_with_repl > midterm too)
                    final_score_needed = final_with_repl

                if final_score_needed <= 0:
                    final_needed_status = "Already achieved"
                elif final_score_needed > 100:
                    final_needed_status = f"Impossible (need {final_score_needed:.2f}%)"
                else:
                    final_needed_status = f"Need {final_score_needed:.2f}%"
            else:
                # SCENARIO 2: Student has taken final - show if target achieved with difference
                difference = current_score - target_pct
                if difference >= 0:
                    final_needed_status = f"Achieved (+{difference:.2f}%)"
                else:
                    final_needed_status = f"Missed ({difference:.2f}%)"

        results.append({
            'Student ID': row['Student ID'],
            'Student Name': row['Student Name'],
            'Current Weighted Score': f"{current_score:.2f}%",
            'Calculated Grade': letter_grade,
            'Target Grade': target_grade,
            'Status': final_needed_status
        })

    return pd.DataFrame(results), policy

# Explicit file paths matching your local directory structure
policy_file = r"D:\hackthaon\PANAVERSITY\PO-101\Task-7\Lecture-7 Task-2\grading_policy_and_calculations - New.xlsx"
grades_file = r"D:\hackthaon\PANAVERSITY\PO-101\Task-7\Lecture-7 Task-2\students_grades.xlsx"
html_output = r"D:\hackthaon\PANAVERSITY\PO-101\Task-7\Lecture-7 Task-2\grade_report.html"
excel_output = r"D:\hackthaon\PANAVERSITY\PO-101\Task-7\Lecture-7 Task-2\grade_report.xlsx"

# Run calculation and output the summary table
calculated_df, policy = calculate_current_grades(policy_file, grades_file)
print("\n--- CURRENT ROSTER CALCULATED GRADES ---")
print(calculated_df.to_string(index=False))

# Generate Excel report with formatting
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

wb = Workbook()
ws = wb.active
ws.title = "Grade Report"

# Add title and timestamp
ws['A1'] = "Grade Calculation Report"
ws['A1'].font = Font(bold=True, size=14, color="1F4E78")
ws['A2'] = f"Generated: {pd.Timestamp.now().strftime('%Y-%m-%d %H:%M:%S')}"
ws['A2'].font = Font(size=10, color="7F8C8D")

# Add grading policy section
ws['A4'] = "GRADING POLICY"
ws['A4'].font = Font(bold=True, size=12)
ws['A5'] = f"Assignments: 30% (3 items, drop {policy.get('assignments', {}).get('drop_lowest', 0)})"
ws['A6'] = f"Quizzes: 20% (2 items, drop {policy.get('quizzes', {}).get('drop_lowest', 0)})"
ws['A7'] = "Midterm Exam: 20% (1 item)"
ws['A8'] = "Final Exam: 30% (1 item)"

# Add student grades table
start_row = 10
ws[f'A{start_row}'] = "Student ID"
ws[f'B{start_row}'] = "Student Name"
ws[f'C{start_row}'] = "Current Score"
ws[f'D{start_row}'] = "Grade"
ws[f'E{start_row}'] = "Target"
ws[f'F{start_row}'] = "Status"

# Format headers
header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
header_font = Font(bold=True, color="FFFFFF")
for col in ['A', 'B', 'C', 'D', 'E', 'F']:
    ws[f'{col}{start_row}'].fill = header_fill
    ws[f'{col}{start_row}'].font = header_font
    ws[f'{col}{start_row}'].alignment = Alignment(horizontal='center', vertical='center')

# Add data rows
for idx, row in calculated_df.iterrows():
    row_num = start_row + 1 + idx
    ws[f'A{row_num}'] = row['Student ID']
    ws[f'B{row_num}'] = row['Student Name']
    ws[f'C{row_num}'] = row['Current Weighted Score']
    ws[f'D{row_num}'] = row['Calculated Grade']
    ws[f'E{row_num}'] = row['Target Grade']
    ws[f'F{row_num}'] = row['Status']

    # Color-code status
    status_cell = ws[f'F{row_num}']
    if 'Achieved' in row['Status']:
        status_cell.font = Font(color="27AE60", bold=True)
    elif 'Missed' in row['Status']:
        status_cell.font = Font(color="E74C3C", bold=True)
    else:
        status_cell.font = Font(color="F39C12", bold=True)

# Set column widths
ws.column_dimensions['A'].width = 12
ws.column_dimensions['B'].width = 20
ws.column_dimensions['C'].width = 15
ws.column_dimensions['D'].width = 10
ws.column_dimensions['E'].width = 10
ws.column_dimensions['F'].width = 25

# Add scenario explanation
explanation_row = start_row + len(calculated_df) + 3
ws[f'A{explanation_row}'] = "SCENARIO EXPLANATION"
ws[f'A{explanation_row}'].font = Font(bold=True, size=11)
ws[f'A{explanation_row + 1}'] = "Before Final: Shows exact score needed on final exam to reach target grade"
ws[f'A{explanation_row + 2}'] = "After Final: Shows whether target was achieved/missed and by how many percentage points"

wb.save(excel_output)
print(f"\n Excel report generated: {excel_output}")

# Generate HTML report
html_content = f"""
<!DOCTYPE html>
<html>
<head>
    <meta charset="UTF-8">
    <title>Grade Report</title>
    <style>
        body {{ font-family: Arial, sans-serif; margin: 40px; background-color: #f5f5f5; }}
        .container {{ max-width: 1200px; margin: 0 auto; background-color: white; padding: 30px; border-radius: 8px; box-shadow: 0 2px 4px rgba(0,0,0,0.1); }}
        h1 {{ color: #2c3e50; border-bottom: 3px solid #3498db; padding-bottom: 10px; }}
        h2 {{ color: #34495e; margin-top: 30px; }}
        table {{ width: 100%; border-collapse: collapse; margin-top: 20px; }}
        th {{ background-color: #3498db; color: white; padding: 12px; text-align: left; }}
        td {{ padding: 10px; border-bottom: 1px solid #ddd; }}
        tr:hover {{ background-color: #f8f9fa; }}
        .achieved {{ color: #27ae60; font-weight: bold; }}
        .missed {{ color: #e74c3c; font-weight: bold; }}
        .need {{ color: #f39c12; font-weight: bold; }}
        .policy {{ background-color: #ecf0f1; padding: 15px; border-radius: 5px; margin: 20px 0; }}
        .policy-item {{ margin: 5px 0; }}
        .timestamp {{ color: #7f8c8d; font-size: 0.9em; margin-top: 20px; }}
    </style>
</head>
<body>
    <div class="container">
        <h1>Grade Calculation Report</h1>
        <p class="timestamp">Generated: {pd.Timestamp.now().strftime('%Y-%m-%d %H:%M:%S')}</p>

        <div class="policy">
            <h2>Grading Policy</h2>
            <div class="policy-item"><strong>Assignments:</strong> 30% (3 items, drop {policy.get('assignments', {}).get('drop_lowest', 0)})</div>
            <div class="policy-item"><strong>Quizzes:</strong> 20% (2 items, drop {policy.get('quizzes', {}).get('drop_lowest', 0)})</div>
            <div class="policy-item"><strong>Midterm Exam:</strong> 20% (1 item)</div>
            <div class="policy-item"><strong>Final Exam:</strong> 30% (1 item)</div>
        </div>

        <h2>Student Grade Summary</h2>
        <table>
            <thead>
                <tr>
                    <th>Student ID</th>
                    <th>Student Name</th>
                    <th>Current Score</th>
                    <th>Grade</th>
                    <th>Target</th>
                    <th>Status</th>
                </tr>
            </thead>
            <tbody>
"""

for _, row in calculated_df.iterrows():
    status = row['Status']
    status_class = 'achieved' if 'Achieved' in status else ('missed' if 'Missed' in status else 'need')

    html_content += f"""
                <tr>
                    <td>{row['Student ID']}</td>
                    <td>{row['Student Name']}</td>
                    <td>{row['Current Weighted Score']}</td>
                    <td>{row['Calculated Grade']}</td>
                    <td>{row['Target Grade']}</td>
                    <td class="{status_class}">{status}</td>
                </tr>
"""

html_content += """
            </tbody>
        </table>

        <h2>Scenario Explanation</h2>
        <ul>
            <li><strong>Before Final Exam:</strong> Shows the exact score needed on the final exam to reach target grade</li>
            <li><strong>After Final Exam:</strong> Shows whether target was achieved/missed and by how many percentage points</li>
        </ul>
    </div>
</body>
</html>
"""

with open(html_output, 'w', encoding='utf-8') as f:
    f.write(html_content)

print(f"\n HTML report generated: {html_output}")