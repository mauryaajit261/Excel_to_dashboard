import os
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from fastapi import FastAPI, File, UploadFile, Request, HTTPException, Body
from fastapi.responses import HTMLResponse, FileResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from fastapi.responses import JSONResponse
import json
import uuid
from typing import List, Dict, Any, Optional
import shutil
import numpy as np
from docx import Document
from docx.shared import Inches, Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
import io
import plotly.io as pio
import base64
from PIL import Image
from datetime import datetime

app = FastAPI(title="Excel to Dashboard - Data Visualization Tool")

# Create directories if they don't exist
os.makedirs("static", exist_ok=True)
os.makedirs("static/uploads", exist_ok=True)
os.makedirs("static/js", exist_ok=True)
os.makedirs("static/css", exist_ok=True)
os.makedirs("templates", exist_ok=True)

# Mount static files directory
app.mount("/static", StaticFiles(directory="static"), name="static")

# Set up templates
templates = Jinja2Templates(directory="templates")

# Store data analysis results
analysis_cache = {}

# Custom JSON encoder to handle NumPy and pandas types
class CustomJSONEncoder(json.JSONEncoder):
    def default(self, obj):
        if isinstance(obj, (np.integer, np.int64, np.int32, np.int16, np.int8)):
            return int(obj)
        if isinstance(obj, (np.floating, np.float64, np.float32, np.float16)):
            return float(obj)
        if isinstance(obj, np.ndarray):
            return obj.tolist()
        if isinstance(obj, pd.Timestamp):
            return obj.isoformat()
        if pd.isna(obj):
            return None
        return super().default(obj)

@app.get("/", response_class=HTMLResponse)
async def index(request: Request):
    return templates.TemplateResponse("index.html", {"request": request})


@app.post("/upload/")
async def upload_file(file: UploadFile = File(...)):
    if not file.filename.endswith(('.xlsx', '.xls', '.csv')):
        raise HTTPException(status_code=400, detail="Only Excel files (.xlsx, .xls) and CSV files are supported")
    
    # Generate a unique ID for this analysis
    analysis_id = str(uuid.uuid4())
    
    # Save the uploaded file
    file_location = f"static/uploads/{analysis_id}_{file.filename}"
    with open(file_location, "wb") as buffer:
        shutil.copyfileobj(file.file, buffer)
    
    # Process the file and generate insights
    try:
        if file.filename.endswith('.csv'):
            df = pd.read_csv(file_location)
        else:
            df = pd.read_excel(file_location)
        
        # Generate analysis
        analysis = analyze_data(df)
        
        # Cache the analysis results - use a safe way to convert to JSON-serializable format
        records = []
        for _, row in df.head(1000).iterrows():  # Limit to 1000 rows for performance
            row_dict = {}
            for col in df.columns:
                value = row[col]
                # Convert numpy and pandas types to Python native types
                if isinstance(value, (np.integer, np.int64, np.int32, np.int16, np.int8)):
                    row_dict[col] = int(value)
                elif isinstance(value, (np.floating, np.float64, np.float32, np.float16)):
                    row_dict[col] = float(value)
                elif isinstance(value, pd.Timestamp):
                    row_dict[col] = value.isoformat()
                elif pd.isna(value):
                    row_dict[col] = None
                else:
                    row_dict[col] = value
            records.append(row_dict)
        
        analysis_cache[analysis_id] = {
            "filename": file.filename,
            "analysis": analysis,
            "df": records
        }
        
        return JSONResponse({
            "success": True,
            "analysis_id": analysis_id,
            "filename": file.filename,
            "message": "File uploaded and analyzed successfully"
        })
    
    except Exception as e:
        if os.path.exists(file_location):
            os.remove(file_location)
        raise HTTPException(status_code=500, detail=f"Error processing file: {str(e)}")


@app.get("/dashboard/{analysis_id}", response_class=HTMLResponse)
async def dashboard(request: Request, analysis_id: str):
    if analysis_id not in analysis_cache:
        raise HTTPException(status_code=404, detail="Analysis not found")
    
    data = analysis_cache[analysis_id]
    return templates.TemplateResponse("dashboard.html", {
        "request": request,
        "analysis_id": analysis_id,
        "filename": data["filename"]
    })


@app.get("/api/analysis/{analysis_id}")
async def get_analysis(analysis_id: str):
    if analysis_id not in analysis_cache:
        raise HTTPException(status_code=404, detail="Analysis not found")
    
    json_content = json.dumps(analysis_cache[analysis_id]["analysis"], cls=CustomJSONEncoder)
    return JSONResponse(content=json.loads(json_content))


@app.get("/api/data/{analysis_id}")
async def get_data(analysis_id: str):
    if analysis_id not in analysis_cache:
        raise HTTPException(status_code=404, detail="Analysis not found")
    
    json_content = json.dumps(analysis_cache[analysis_id]["df"], cls=CustomJSONEncoder)
    return JSONResponse(content=json.loads(json_content))


@app.post("/api/export/word/{analysis_id}")
async def export_word(analysis_id: str, metadata: Dict[str, Any] = Body(...)):
    """Export analysis to a Word document with metadata"""
    if analysis_id not in analysis_cache:
        raise HTTPException(status_code=404, detail="Analysis not found")
    
    data = analysis_cache[analysis_id]
    filename = data["filename"]
    analysis = data["analysis"]
    
    # Create a new Word document
    doc = Document()
    
    # Set document styles
    styles = doc.styles
    
    # Add custom document styles
    style_normal = styles['Normal']
    style_normal.font.name = 'Calibri'
    style_normal.font.size = Pt(11)
    
    # Set page margins
    sections = doc.sections
    for section in sections:
        section.top_margin = Cm(2)
        section.bottom_margin = Cm(2)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)
    
    # Add a custom heading style for title
    title_style = styles.add_style('TitleStyle', WD_STYLE_TYPE.PARAGRAPH)
    title_style.font.name = 'Calibri'
    title_style.font.size = Pt(28)
    title_style.font.bold = True
    title_style.font.color.rgb = RGBColor(0, 70, 127)  # Dark blue
    title_style_paragraph_format = title_style.paragraph_format
    title_style_paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_style_paragraph_format.space_after = Pt(12)
    
    # Add a subtitle style
    subtitle_style = styles.add_style('SubtitleStyle', WD_STYLE_TYPE.PARAGRAPH)
    subtitle_style.font.name = 'Calibri'
    subtitle_style.font.size = Pt(14)
    subtitle_style.font.color.rgb = RGBColor(80, 80, 80)  # Dark gray
    subtitle_style_paragraph_format = subtitle_style.paragraph_format
    subtitle_style_paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle_style_paragraph_format.space_after = Pt(16)
    
    # Add a heading style for main sections
    section_style = styles.add_style('SectionHeading', WD_STYLE_TYPE.PARAGRAPH)
    section_style.font.name = 'Calibri'
    section_style.font.size = Pt(16)
    section_style.font.bold = True
    section_style.font.color.rgb = RGBColor(0, 70, 127)  # Dark blue
    section_style_paragraph_format = section_style.paragraph_format
    section_style_paragraph_format.space_before = Pt(16)
    section_style_paragraph_format.space_after = Pt(8)
    
    # Add a heading style for subsections
    subsection_style = styles.add_style('SubsectionHeading', WD_STYLE_TYPE.PARAGRAPH)
    subsection_style.font.name = 'Calibri'
    subsection_style.font.size = Pt(14)
    subsection_style.font.bold = True
    subsection_style.font.color.rgb = RGBColor(0, 100, 150)  # Medium blue
    subsection_style_paragraph_format = subsection_style.paragraph_format
    subsection_style_paragraph_format.space_before = Pt(12)
    subsection_style_paragraph_format.space_after = Pt(6)
    
    # Add header footer
    add_header_footer(doc, metadata)
    
    # Add cover page
    add_cover_page(doc, metadata, filename)
    
    # Add table of contents page
    add_toc_page(doc)
    
    # Add file information
    doc.add_heading('File Information', level=1).style = styles['SectionHeading']
    file_info_para = doc.add_paragraph()
    file_info_run = file_info_para.add_run("Filename: ")
    file_info_run.font.bold = True
    file_info_para.add_run(filename)
    
    # Add executive summary
    doc.add_heading('Executive Summary', level=1).style = styles['SectionHeading']
    summary_para = doc.add_paragraph()
    summary_para.add_run("This report provides a comprehensive analysis of the data contained in the uploaded file. ")
    summary_para.add_run("Key highlights include:")
    
    # Add summary bullets
    summary_bullets = [
        f"Dataset contains {analysis['summary'].get('row_count', 'N/A')} rows and {analysis['summary'].get('column_count', 'N/A')} columns",
        f"Analysis includes detailed statistics for each column",
        "Visualizations of key data distributions and relationships",
        "Correlation analysis between numeric variables"
    ]
    
    for bullet in summary_bullets:
        bullet_para = doc.add_paragraph(style='List Bullet')
        bullet_para.add_run(bullet)
    
    # Add summary statistics with improved table styling
    doc.add_heading('Summary Statistics', level=1).style = styles['SectionHeading']
    
    summary = analysis["summary"]
    summary_table = doc.add_table(rows=1, cols=2)
    summary_table.style = 'Table Grid'
    summary_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    apply_table_style(summary_table)
    
    # Add headers
    header_cells = summary_table.rows[0].cells
    header_cells[0].text = 'Metric'
    header_cells[1].text = 'Value'
    make_table_header(summary_table.rows[0])
    
    # Add summary data
    summary_data = [
        ('Number of Rows', summary.get('row_count', 'N/A')),
        ('Number of Columns', summary.get('column_count', 'N/A'))
    ]
    
    for metric, value in summary_data:
        row_cells = summary_table.add_row().cells
        row_cells[0].text = metric
        row_cells[1].text = str(value)
    
    doc.add_paragraph()  # Add spacing
    
    # Add column analysis with improved formatting
    doc.add_heading('Column Analysis', level=1).style = styles['SectionHeading']
    doc.add_paragraph("This section provides detailed analysis of each column in the dataset, including data types, missing values, and statistical information.").italic = True
    
    for idx, (col_name, col_data) in enumerate(analysis.get('columns', {}).items()):
        # Add color alternation for better visual separation between columns
        bg_color = "#F5F9FF" if idx % 2 == 0 else "#FFFFFF"
        
        col_heading = doc.add_heading(col_name, level=2)
        col_heading.style = styles['SubsectionHeading']
        
        # Create a rounded border box for each column
        col_table = doc.add_table(rows=1, cols=1)
        col_table.style = 'Table Grid'
        apply_table_style(col_table, bg_color=bg_color)
        
        cell = col_table.rows[0].cells[0]
        
        # Add column type with badge-like formatting
        type_para = cell.paragraphs[0]
        type_run = type_para.add_run(f"Type: ")
        type_run.font.bold = True
        
        type_badge = type_para.add_run(f" {col_data.get('type', 'Unknown')} ")
        type_badge.font.bold = True
        if col_data.get('type') == 'numeric':
            type_badge.font.color.rgb = RGBColor(255, 255, 255)
            add_run_background(type_badge, "4472C4")  # Blue background
        elif col_data.get('type') == 'categorical':
            type_badge.font.color.rgb = RGBColor(255, 255, 255)
            add_run_background(type_badge, "70AD47")  # Green background
        elif col_data.get('type') == 'datetime':
            type_badge.font.color.rgb = RGBColor(255, 255, 255)
            add_run_background(type_badge, "5B9BD5")  # Light blue background
        else:
            type_badge.font.color.rgb = RGBColor(255, 255, 255)
            add_run_background(type_badge, "A5A5A5")  # Gray background
        
        # Add missing values info
        missing_para = cell.add_paragraph()
        missing_para.add_run(f"Missing Values: ").bold = True
        missing_para.add_run(f"{col_data.get('missing_values', 'N/A')} ({col_data.get('missing_percentage', 0):.2f}%)")
        
        # Add type-specific statistics in a nice table
        if col_data.get('type') == 'numeric':
            stats_para = cell.add_paragraph()
            stats_para.add_run("Statistics:").bold = True
            
            stats_table = cell.add_table(rows=6, cols=2)
            stats_table.style = 'Table Grid'
            apply_table_style(stats_table, is_nested=True)
            make_table_header(stats_table.rows[0])
            
            # Add headers
            header_cells = stats_table.rows[0].cells
            header_cells[0].text = 'Statistic'
            header_cells[1].text = 'Value'
            
            # Add stats data
            stats_data = [
                ('Min', col_data.get('min', 'N/A')),
                ('Max', col_data.get('max', 'N/A')),
                ('Mean', col_data.get('mean', 'N/A')),
                ('Median', col_data.get('median', 'N/A')),
                ('Std Dev', col_data.get('std', 'N/A'))
            ]
            
            for i, (stat, value) in enumerate(stats_data):
                row_cells = stats_table.rows[i+1].cells
                row_cells[0].text = stat
                row_cells[1].text = str(value) if value is not None else 'N/A'
        
        elif col_data.get('type') == 'categorical' and 'value_counts' in col_data:
            counts_para = cell.add_paragraph()
            counts_para.add_run("Top Values:").bold = True
            
            counts_table = cell.add_table(rows=1, cols=2)
            counts_table.style = 'Table Grid'
            apply_table_style(counts_table, is_nested=True)
            make_table_header(counts_table.rows[0])
            
            # Add headers
            header_cells = counts_table.rows[0].cells
            header_cells[0].text = 'Value'
            header_cells[1].text = 'Count'
            
            # Add top values
            for value, count in col_data.get('value_counts', {}).items():
                row_cells = counts_table.add_row().cells
                row_cells[0].text = str(value)
                row_cells[1].text = str(count)
        
        elif col_data.get('type') == 'datetime':
            date_para = cell.add_paragraph()
            date_para.add_run("Date Range:").bold = True
            
            date_range_table = cell.add_table(rows=3, cols=2)
            date_range_table.style = 'Table Grid'
            apply_table_style(date_range_table, is_nested=True)
            make_table_header(date_range_table.rows[0])
            
            # Add headers
            header_cells = date_range_table.rows[0].cells
            header_cells[0].text = 'Range'
            header_cells[1].text = 'Value'
            
            # Add range data
            date_range_table.rows[1].cells[0].text = 'From'
            date_range_table.rows[1].cells[1].text = str(col_data.get('min', 'N/A'))
            
            date_range_table.rows[2].cells[0].text = 'To'
            date_range_table.rows[2].cells[1].text = str(col_data.get('max', 'N/A'))
        
        doc.add_paragraph()  # Add spacing between columns
    
    # Add correlations with improved styling
    correlations = analysis.get('correlations', {})
    if correlations:
        doc.add_heading('Correlation Analysis', level=1).style = styles['SectionHeading']
        doc.add_paragraph("This section shows significant correlations between numeric variables in the dataset. Strong correlations may indicate meaningful relationships between variables.").italic = True
        
        corr_table = doc.add_table(rows=1, cols=3)
        corr_table.style = 'Table Grid'
        apply_table_style(corr_table)
        
        # Add headers
        header_cells = corr_table.rows[0].cells
        header_cells[0].text = 'Variable 1'
        header_cells[1].text = 'Variable 2'
        header_cells[2].text = 'Correlation'
        make_table_header(corr_table.rows[0])
        
        # Add correlation data with color coding
        for col1, correlsList in correlations.items():
            for correl in correlsList:
                row_cells = corr_table.add_row().cells
                row_cells[0].text = col1
                row_cells[1].text = correl.get('with', '')
                
                corr_value = correl.get('value', 0)
                row_cells[2].text = f"{corr_value:.3f}"
                
                # Color code correlation values
                if corr_value >= 0.7:
                    row_cells[2].paragraphs[0].runs[0].font.color.rgb = RGBColor(0, 128, 0)  # Strong positive (green)
                    row_cells[2].paragraphs[0].runs[0].font.bold = True
                elif corr_value >= 0.5:
                    row_cells[2].paragraphs[0].runs[0].font.color.rgb = RGBColor(0, 176, 80)  # Moderate positive (light green)
                elif corr_value <= -0.7:
                    row_cells[2].paragraphs[0].runs[0].font.color.rgb = RGBColor(192, 0, 0)  # Strong negative (red)
                    row_cells[2].paragraphs[0].runs[0].font.bold = True
                elif corr_value <= -0.5:
                    row_cells[2].paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 0, 0)  # Moderate negative (light red)
    else:
        doc.add_heading('Correlation Analysis', level=1).style = styles['SectionHeading']
        doc.add_paragraph("No significant correlations were found between variables in this dataset.").italic = True
    
    # Add conclusion 
    doc.add_heading('Conclusion', level=1).style = styles['SectionHeading']
    conclusion_para = doc.add_paragraph()
    conclusion_para.add_run("This report provides a detailed statistical overview of the dataset. Key observations include:")
    
    # Add a few general conclusions
    if analysis.get('summary', {}).get('row_count', 0) > 1000:
        conclusion_para = doc.add_paragraph(style='List Bullet')
        conclusion_para.add_run("This is a large dataset with over 1,000 records, providing a substantial amount of data for analysis.")
    
    numeric_cols = sum(1 for col in analysis.get('columns', {}).values() if col.get('type') == 'numeric')
    if numeric_cols > 0:
        conclusion_para = doc.add_paragraph(style='List Bullet')
        conclusion_para.add_run(f"The dataset contains {numeric_cols} numeric columns that can be used for quantitative analysis.")
    
    categorical_cols = sum(1 for col in analysis.get('columns', {}).values() if col.get('type') == 'categorical')
    if categorical_cols > 0:
        conclusion_para = doc.add_paragraph(style='List Bullet')
        conclusion_para.add_run(f"The dataset contains {categorical_cols} categorical columns that can be used for grouping and segmentation.")
    
    if correlations:
        conclusion_para = doc.add_paragraph(style='List Bullet')
        conclusion_para.add_run("Several strong correlations were identified between numeric variables, suggesting meaningful relationships in the data.")
    
    # Add signature/footer if prepared by is provided
    if metadata.get('preparedBy'):
        doc.add_page_break()
        doc.add_heading('Signature', level=1).style = styles['SectionHeading']
        
        sig_table = doc.add_table(rows=1, cols=1)
        sig_table.style = 'Table Grid'
        sig_cell = sig_table.rows[0].cells[0]
        
        sig_para = sig_cell.add_paragraph()
        sig_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        sig_para.add_run("\n\n\n_______________________________\n")
        
        name_para = sig_cell.add_paragraph()
        name_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        name_para.add_run(metadata.get('preparedBy')).bold = True
        
        if metadata.get('organization'):
            org_para = sig_cell.add_paragraph()
            org_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            org_para.add_run(metadata.get('organization'))
        
        date_para = sig_cell.add_paragraph()
        date_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        date_para.add_run(f"Date: {metadata.get('submissionDate', datetime.now().strftime('%Y-%m-%d'))}")
    
    # Save the document to a BytesIO object
    docx_io = io.BytesIO()
    doc.save(docx_io)
    docx_io.seek(0)
    
    # Create a filename for the Word document
    report_title = metadata.get('title', 'data_analysis').replace(' ', '_').lower()
    docx_filename = f"{report_title}_{analysis_id}.docx"
    
    # Create a temporary file path
    temp_file_path = f"static/uploads/{docx_filename}"
    
    # Save the BytesIO object to a temporary file
    with open(temp_file_path, "wb") as f:
        f.write(docx_io.getvalue())
    
    # Return the file as a response
    return FileResponse(
        temp_file_path,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        filename=docx_filename
    )

# Helper functions for document styling

def add_run_background(run, color_hex):
    """Add background color to a run"""
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), color_hex)
    run._element.rPr.append(shd)

def add_header_footer(doc, metadata):
    """Add header and footer to the document"""
    # Add header
    header = doc.sections[0].header
    header_para = header.paragraphs[0]
    header_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    header_para.add_run(f"Data Analysis Report\t").bold = True
    
    # Add footer
    footer = doc.sections[0].footer
    footer_para = footer.paragraphs[0]
    footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    if metadata.get('organization'):
        footer_para.add_run(f"{metadata.get('organization')} | ")
    
    footer_para.add_run("Generated on " + datetime.now().strftime("%Y-%m-%d"))
    footer_para.add_run("\tPage ")
    
    # Add page number field
    page_num = OxmlElement('w:fldChar')
    page_num.set(qn('w:fldCharType'), 'begin')
    
    instr_text = OxmlElement('w:instrText')
    instr_text.set(qn('xml:space'), 'preserve')
    instr_text.text = "PAGE"
    
    fld_char = OxmlElement('w:fldChar')
    fld_char.set(qn('w:fldCharType'), 'end')
    
    page_num_run = footer_para.add_run()
    page_num_run._element.append(page_num)
    page_num_run._element.append(instr_text)
    page_num_run._element.append(fld_char)
    
    footer_para.add_run(" of ")
    
    # Add total pages field
    total_pages = OxmlElement('w:fldChar')
    total_pages.set(qn('w:fldCharType'), 'begin')
    
    instr_text = OxmlElement('w:instrText')
    instr_text.set(qn('xml:space'), 'preserve')
    instr_text.text = "NUMPAGES"
    
    fld_char = OxmlElement('w:fldChar')
    fld_char.set(qn('w:fldCharType'), 'end')
    
    total_pages_run = footer_para.add_run()
    total_pages_run._element.append(total_pages)
    total_pages_run._element.append(instr_text)
    total_pages_run._element.append(fld_char)

def add_cover_page(doc, metadata, filename):
    """Add professional cover page to the document"""
    # Add title
    title_para = doc.add_paragraph(style='TitleStyle')
    title_para.add_run(metadata.get('title', f'Data Analysis Report'))
    
    # Add file info
    subtitle_para = doc.add_paragraph(style='SubtitleStyle')
    subtitle_para.add_run(f"Analysis of {filename}")
    
    # Add some vertical space
    for _ in range(5):
        doc.add_paragraph()
    
    # Add prepared for/by section
    info_para = doc.add_paragraph()
    info_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    
    if metadata.get('preparedFor'):
        prepared_for = info_para.add_run(f"Prepared for:\n")
        prepared_for.font.bold = True
        prepared_for.font.size = Pt(14)
        
        client = info_para.add_run(f"{metadata.get('preparedFor')}\n\n")
        client.font.size = Pt(12)
    
    if metadata.get('preparedBy'):
        prepared_by = info_para.add_run(f"Prepared by:\n")
        prepared_by.font.bold = True
        prepared_by.font.size = Pt(14)
        
        analyst = info_para.add_run(f"{metadata.get('preparedBy')}")
        analyst.font.size = Pt(12)
        
        if metadata.get('organization'):
            org = info_para.add_run(f"\n{metadata.get('organization')}")
            org.font.size = Pt(12)
    
    # Add dates
    date_para = doc.add_paragraph()
    date_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    
    dates = date_para.add_run()
    dates.font.size = Pt(12)
    
    if metadata.get('preparedDate'):
        dates.add_text(f"Preparation Date: {metadata.get('preparedDate')}")
    
    if metadata.get('submissionDate'):
        if metadata.get('preparedDate'):
            dates.add_text("\n")
        dates.add_text(f"Submission Date: {metadata.get('submissionDate')}")
    
    # Add page break
    doc.add_page_break()

def add_toc_page(doc):
    """Add table of contents page"""
    doc.add_heading('Table of Contents', level=1).style = 'TitleStyle'
    
    # Add paragraph for TOC
    toc_paragraph = doc.add_paragraph()
    
    # Create TOC XML
    toc_run = toc_paragraph.add_run()
    fldChar = OxmlElement('w:fldChar')
    fldChar.set(qn('w:fldCharType'), 'begin')
    toc_run._element.append(fldChar)
    
    instrText = OxmlElement('w:instrText')
    instrText.set(qn('xml:space'), 'preserve')
    instrText.text = 'TOC \\o "1-3" \\h \\z \\u'
    toc_run._element.append(instrText)
    
    fldChar = OxmlElement('w:fldChar')
    fldChar.set(qn('w:fldCharType'), 'separate')
    toc_run._element.append(fldChar)
    
    fldChar = OxmlElement('w:t')
    fldChar.text = "Right-click to update field."
    toc_run._element.append(fldChar)
    
    fldChar = OxmlElement('w:fldChar')
    fldChar.set(qn('w:fldCharType'), 'end')
    toc_run._element.append(fldChar)
    
    # Add page break after TOC
    doc.add_page_break()

def apply_table_style(table, bg_color=None, is_nested=False):
    """Apply professional styling to tables"""
    # Set table properties
    table.allow_autofit = True
    
    # Set table cell formatting
    for row_idx, row in enumerate(table.rows):
        for cell in row.cells:
            # Set vertical alignment
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            
            # Add cell padding
            tc = cell._tc
            tcPr = tc.get_or_add_tcPr()
            tcMar = OxmlElement('w:tcMar')
            
            for margin_name, margin_val in [('top', 100), ('right', 100), ('bottom', 100), ('left', 100)]:
                node = OxmlElement(f'w:{margin_name}')
                node.set(qn('w:w'), str(margin_val))
                node.set(qn('w:type'), 'dxa')
                tcMar.append(node)
            
            tcPr.append(tcMar)
            
            # Add background color for alternating rows
            if not is_nested and row_idx > 0 and row_idx % 2 == 1:
                shading = OxmlElement('w:shd')
                shading.set(qn('w:fill'), 'F5F5F5')  # Light gray for alternating rows
                cell._tc.get_or_add_tcPr().append(shading)
            
            # Add custom background color if specified
            if bg_color and row_idx == 0:
                shading = OxmlElement('w:shd')
                shading.set(qn('w:fill'), bg_color.replace('#', ''))
                cell._tc.get_or_add_tcPr().append(shading)

def make_table_header(row):
    """Format a table row as a header row"""
    for cell in row.cells:
        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.font.bold = True
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Add background color
        shading = OxmlElement('w:shd')
        shading.set(qn('w:fill'), '4472C4')  # Blue background
        cell._tc.get_or_add_tcPr().append(shading)
        
        # Set text color to white
        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.font.color.rgb = RGBColor(255, 255, 255)

def analyze_data(df: pd.DataFrame) -> Dict[str, Any]:
    """Analyze the DataFrame and return insights"""
    analysis = {
        "summary": {},
        "columns": {},
        "correlations": {},
        "charts": []
    }
    
    try:
        # Basic summary
        analysis["summary"]["row_count"] = len(df)
        analysis["summary"]["column_count"] = len(df.columns)
        
        # Column analysis
        for column in df.columns:
            try:
                col_data = {
                    "name": column,
                    "dtype": str(df[column].dtype),
                    "missing_values": int(df[column].isna().sum()),
                    "missing_percentage": float(df[column].isna().sum() / len(df) * 100)
                }
                
                # Numerical column statistics
                if pd.api.types.is_numeric_dtype(df[column]):
                    col_data["type"] = "numeric"
                    col_data["min"] = float(df[column].min()) if not pd.isna(df[column].min()) else None
                    col_data["max"] = float(df[column].max()) if not pd.isna(df[column].max()) else None
                    col_data["mean"] = float(df[column].mean()) if not pd.isna(df[column].mean()) else None
                    col_data["median"] = float(df[column].median()) if not pd.isna(df[column].median()) else None
                    col_data["std"] = float(df[column].std()) if not pd.isna(df[column].std()) else None
                    
                    # Generate histogram data
                    if len(df) > 0 and col_data["min"] is not None and col_data["max"] is not None:
                        chart_id = f"hist_{column.replace(' ', '_')}"
                        analysis["charts"].append({
                            "id": chart_id,
                            "type": "histogram",
                            "title": f"Distribution of {column}",
                            "column": column
                        })
                
                # Categorical column statistics
                elif pd.api.types.is_string_dtype(df[column]) or df[column].nunique() < min(10, len(df) // 5):
                    col_data["type"] = "categorical"
                    value_counts = df[column].value_counts().head(10).to_dict()
                    col_data["value_counts"] = {str(k): int(v) for k, v in value_counts.items()}
                    col_data["unique_values"] = int(df[column].nunique())
                    
                    # Generate bar chart data
                    if len(value_counts) > 0 and len(value_counts) <= 15:
                        chart_id = f"bar_{column.replace(' ', '_')}"
                        analysis["charts"].append({
                            "id": chart_id,
                            "type": "bar",
                            "title": f"Top Values in {column}",
                            "column": column
                        })
                
                # Date column statistics
                elif pd.api.types.is_datetime64_any_dtype(df[column]):
                    col_data["type"] = "datetime"
                    col_data["min"] = str(df[column].min()) if not pd.isna(df[column].min()) else None
                    col_data["max"] = str(df[column].max()) if not pd.isna(df[column].max()) else None
                    
                    # Generate time series chart if there are other numeric columns
                    numeric_cols = [col for col in df.columns if col != column and pd.api.types.is_numeric_dtype(df[col])]
                    if numeric_cols and len(df) > 1:
                        for num_col in numeric_cols[:3]:  # Limit to first 3 numeric columns
                            chart_id = f"timeseries_{column.replace(' ', '_')}_{num_col.replace(' ', '_')}"
                            analysis["charts"].append({
                                "id": chart_id,
                                "type": "timeseries",
                                "title": f"{num_col} over {column}",
                                "x_column": column,
                                "y_column": num_col
                            })
                
                # Other column types
                else:
                    col_data["type"] = "other"
                
                analysis["columns"][column] = col_data
            except Exception as e:
                print(f"Error analyzing column {column}: {str(e)}")
                # Add basic information about the column without detailed analysis
                analysis["columns"][column] = {
                    "name": column,
                    "type": "error",
                    "error": str(e)
                }
        
        # Correlation analysis for numeric columns
        try:
            numeric_columns = df.select_dtypes(include=['number']).columns.tolist()
            if len(numeric_columns) > 1:
                corr_matrix = df[numeric_columns].corr().fillna(0).round(3)
                for i, col1 in enumerate(numeric_columns):
                    for j, col2 in enumerate(numeric_columns):
                        if i < j:  # Upper triangle only
                            corr_value = corr_matrix.loc[col1, col2]
                            if abs(corr_value) > 0.5:  # Only include strong correlations
                                if col1 not in analysis["correlations"]:
                                    analysis["correlations"][col1] = []
                                
                                analysis["correlations"][col1].append({
                                    "with": col2,
                                    "value": float(corr_value)
                                })
                                
                                # Generate scatter plot for correlated columns
                                chart_id = f"scatter_{col1.replace(' ', '_')}_{col2.replace(' ', '_')}"
                                analysis["charts"].append({
                                    "id": chart_id,
                                    "type": "scatter",
                                    "title": f"Correlation between {col1} and {col2}",
                                    "x_column": col1,
                                    "y_column": col2
                                })
        except Exception as e:
            print(f"Error calculating correlations: {str(e)}")
    
    except Exception as e:
        print(f"Error in analyze_data: {str(e)}")
        analysis["error"] = str(e)
    
    return analysis


if __name__ == "__main__":
    import uvicorn
    uvicorn.run("main:app", host="0.0.0.0", port=8000, reload=True) 