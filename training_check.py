import pandas as pd

# --- Load your files ---
hr_df = pd.read_excel("hr_users.xlsx")        # All staff from HR
q1_df = pd.read_excel("training_q1.xlsx")     # Completed Q1 training
q2_df = pd.read_excel("training_q2.xlsx")     # Completed Q2 training

# --- Column names (adjust to match your actual column headers) ---
HR_COL = "Email"
Q1_COL = "Email"
Q2_COL = "Email"

# Normalise: lowercase + strip whitespace to avoid false mismatches
hr_emails = set(hr_df[HR_COL].str.lower().str.strip())
q1_emails = set(q1_df[Q1_COL].str.lower().str.strip())
q2_emails = set(q2_df[Q2_COL].str.lower().str.strip())

# --- Find who has NOT completed training ---
not_q1 = hr_emails - q1_emails   # In HR but not in Q1 completions
not_q2 = hr_emails - q2_emails   # In HR but not in Q2 completions

# --- Repeat offenders: missing from BOTH quarters ---
repeat_offenders = not_q1 & not_q2

# --- Build output DataFrames ---
df_not_q1 = pd.DataFrame(sorted(not_q1), columns=["Email"])
df_not_q2 = pd.DataFrame(sorted(not_q2), columns=["Email"])
df_repeat  = pd.DataFrame(sorted(repeat_offenders), columns=["Email"])

# --- Write results to a single Excel file with three sheets ---
with pd.ExcelWriter("training_gaps.xlsx", engine="openpyxl") as writer:
    df_not_q1.to_excel(writer, sheet_name="Not Completed Q1", index=False)
    df_not_q2.to_excel(writer, sheet_name="Not Completed Q2", index=False)
    df_repeat.to_excel(writer, sheet_name="Repeat Offenders",  index=False)

# --- Summary ---
print(f"Total staff:              {len(hr_emails)}")
print(f"Did not complete Q1:      {len(not_q1)}")
print(f"Did not complete Q2:      {len(not_q2)}")
print(f"Repeat offenders (both):  {len(repeat_offenders)}")
print("Output saved to training_gaps.xlsx")
