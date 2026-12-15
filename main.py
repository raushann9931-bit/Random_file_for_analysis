import pandas as pd
import matplotlib.pyplot as plt
# import numpy as np
import seaborn as sns

df = pd.read_excel('Book1.xlsx')
df.columns = df.columns.str.strip().str.lower().str.replace(' ', '_')
df = df.drop_duplicates()
# print(df.info())
# print(df)



'''from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from copy import copy

# Excel file ka path
file_path = r"D:\Data Analytics\Advance_Python_practice\Random_file_for_analysis\Book1.xlsx"

# Excel file open karo
workbook = load_workbook(file_path)

# Har sheet par formatting apply karo
for sheet in workbook.worksheets:

    # Sabhi columns ki width automatically adjust karo
    for column in sheet.columns:
        max_length = 0
        column_letter = column[0].column_letter

        for cell in column:
            if cell.value is not None:

                # Text ki length check karo
                cell_value = str(cell.value).replace("\n", " ").replace("\r", " ")
                max_length = max(max_length, len(cell_value))

                # Text ko ek line mein rakho
                alignment = copy(cell.alignment)
                alignment.wrap_text = False
                alignment.vertical = "center"
                cell.alignment = alignment

                # Existing text mein line breaks hatao
                if isinstance(cell.value, str):
                    cell.value = cell.value.replace("\n", " ").replace("\r", " ")

        # Column ki width set karo
        sheet.column_dimensions[column_letter].width = min(max_length + 3, 255)

    # Sabhi rows ki height set karo
    for row in sheet.iter_rows():
        sheet.row_dimensions[row[0].row].height = 22

# Nayi Excel file save karo
workbook.save("Qua_AI_formated_railways_Data.xlsx")'''

# print("Excel formatting successfully completed!")



'''
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
# from copy import copy

file_path = "Qua_AI_formated_property_Data.xlsx"

workbook = load_workbook(file_path)

for sheet in workbook.worksheets:

    # Column headings ko colour dena
    for cell in sheet[1]:
        cell.fill = PatternFill(
            fill_type="solid",
            fgColor="1F4E78"
        )

        cell.font = Font(
            color="FFFFFF",
            bold=True,
            size=11
        )

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=False
        )

    # Column width automatically adjust karna
    for column in sheet.columns:
        max_length = 0
        column_letter = column[0].column_letter

        for cell in column:
            if cell.value is not None:
                cell_value = str(cell.value)
                max_length = max(max_length, len(cell_value))

        sheet.column_dimensions[column_letter].width = min(max_length + 3, 255)

    # Row height set karna
    for row in sheet.iter_rows():
        sheet.row_dimensions[row[0].row].height = 22

# Header row ki height
    sheet.row_dimensions[1].height = 30

workbook.save("Qua_AI_formated_property_Data.xlsx")

print("Excel formatting completed successfully!")'''



# 1. Distribution of project_id (or any other numerical column)
# plt.figure(figsize=(8, 6))
# sns.histplot(df['physical_progress_(%)'], kde=True)
# plt.title('Distribution of Physical Progress')
# plt.xlabel('Physical Progress (%)')
# plt.ylabel('Frequency')
# plt.show()
# plt.savefig('Distribution of Physical Progress.pdf')
# print(df.info())

# 2. Bar plot of contract_type
# plt.figure(figsize=(8, 6))
# sns.countplot(x='contract_type', data=df)
# plt.title('Contract Type Distribution')
# plt.xlabel('Contract Type')
# plt.ylabel('Count')
# plt.savefig('Contract Type Distribution.png')
# plt.show()

# 3. Scatter plot of route_km_covered vs. contract_value
# plt.figure(figsize=(8, 6))
# sns.scatterplot(x='route_km_covered', y='contract_value_(₹_cr)', data=df)
# plt.title('Route Km Covered vs. Contract Value')
# plt.xlabel('Route Km Covered')
# plt.ylabel('Contract Value (₹_cr)')
# plt.savefig('Route Km Covered')
# plt.show()

# 4. Boxplot of project_id by physical_progress_%
# plt.figure(figsize=(8, 6))
# sns.boxplot(x='project_id', y='physical_progress_(%)', data=df)
# plt.title('Physical Progress by Project ID')
# plt.xlabel('Project ID')
# plt.ylabel('Physical Progress (%)')
# plt.savefig('Physical Progress by Project ID')
# plt.show()

# 5.  Correlation heatmap
'''plt.figure(figsize=(10, 8))
sns.heatmap(df.corr(), annot=True, cmap='coolwarm')
plt.title('Correlation Heatmap')
plt.tight_layout()
df['contract_value_(₹_cr)'] = df["contract_value_(₹_cr)"].astype(str).str.replace(',', '').astype(str)
# # plt.savefig('correlation_heatmap.png')
plt.show()
# print(df.dtypes)'''


# --- Further Analysis and Plotting ---
# You can add more plots based on your specific research questions.  
# For example, time series analysis, grouped plots, etc.

#  Example: Grouping by state and plotting the average contract value
# plt.figure(figsize=(8, 6))
# sns.boxplot(x='state', y='contract_value_(₹_cr)', data=df)
# plt.title('Contract Value by State')
# plt.xlabel('State')
# plt.ylabel('Contract Value (₹_cr)')
# plt.savefig('Contract Value by State')
# plt.show()




'''
# ye bahut important hai
plt.figure(figsize=(8, 6))
sns.barplot(x='division', y='physical_progress_(%)', data=df.head(10))
plt.title('division_physical_progress')
plt.xlabel('division')
plt.ylabel('physical_progress_(%)')
plt.savefig('work_progress')
plt.show()'''

