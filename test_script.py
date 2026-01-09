#%% [markdown]
# # Fabric-Style Report Orchestrator
# This script simulates a Fabric notebook. It imports logic from the library
# and orchestrates the creation of the final document.

#%% 1. SETUP & IMPORTS
# ------------------------------------------------------------------------------
import pandas as pd
import matplotlib.pyplot as plt
import os

# Import our custom "Standard Library"
import lib_document_factory as doc_engine

# Create a dummy logo for the purpose of this demo
from PIL import Image, ImageDraw
if not os.path.exists("logo_dummy.png"):
    vImg = Image.new('RGB', (100, 30), color = (0, 51, 102))
    vDraw = ImageDraw.Draw(vImg)
    vDraw.text((10,10), "COMPANY", fill=(255,255,255))
    vImg.save('logo_dummy.png')

print("Libraries loaded and environment ready.")

#%% 2. DATA INGESTION (Simulating PySpark/ETL)
# ------------------------------------------------------------------------------
# In a real scenario, this would be: dfSales = spark.sql("SELECT...").toPandas()

vData = {
    'department_name': ['Sales', 'Engineering', 'HR', 'Legal', 'Marketing'],
    'budget_variance': [5000, -1200, 300, -4500, 1500],
    'headcount_total': [12, 45, 4, 3, 8],
    'kpi_score': [98, 92, 95, 88, 91]
}

dfSummary = pd.DataFrame(vData)

# Calculate a summary metric
vTotalVariance = dfSummary['budget_variance'].sum()

print(f"Data Loaded. Total Variance: {vTotalVariance}")
display(dfSummary) # VS Code will show this table nicely

#%% 3. VISUALIZATION GENERATION
# ------------------------------------------------------------------------------
# We create the chart here, but DO NOT show it. We keep the object 'vFig' to inject later.

vFig, vAx = plt.subplots(figsize=(8, 4))

# Colour logic: Red if negative, Blue if positive
vColours = ['red' if v < 0 else '#003366' for v in dfSummary['budget_variance']]

vAx.bar(dfSummary['department_name'], dfSummary['budget_variance'], color=vColours)
vAx.set_title("Budget Variance by Department (Jan 2026)")
vAx.set_ylabel("Variance (£)")
vAx.axhline(0, color='black', linewidth=0.8)

plt.close(vFig) # Prevent display in notebook output
print("Chart generated in memory.")

#%% 4. DOCUMENT ASSEMBLY
# ------------------------------------------------------------------------------
# This is the "Pixel Perfect" assembly phase

# A. Initialize
vDoc = doc_engine.create_document_core()

# B. Header
doc_engine.add_header_with_logo(
    vDoc, 
    vTitleText="Monthly Performance", 
    vSubtitleText="January 2026 | Confidential", 
    vLogoPath="logo_dummy.png"
)

# C. Executive Summary
doc_engine.add_section_header(vDoc, "1. Executive Summary")

vSummaryText = (
    f"The organisation reported a net variance of £{vTotalVariance}. "
    "Engineering and Legal departments are currently over budget. "
    "Remedial actions have been proposed."
)
doc_engine.add_paragraph_text(vDoc, vSummaryText)

# D. Charts Section
doc_engine.add_section_header(vDoc, "2. Visual Analysis")
doc_engine.add_paragraph_text(vDoc, "The following chart breakdown highlights the variance outliers.")
vDoc.add_paragraph("\n") # Spacer
doc_engine.add_matplotlib_figure(vDoc, vFig)

# E. Data Appendix
doc_engine.add_section_header(vDoc, "3. Departmental Data")
doc_engine.add_styled_table(vDoc, dfSummary)

print("Document assembly complete.")

#%% 5. EXPORT
# ------------------------------------------------------------------------------
vOutputFilename = "Jan_2026_Report.docx"
vDoc.save(vOutputFilename)

print(f"SUCCESS: Report saved to {os.getcwd()}/{vOutputFilename}")