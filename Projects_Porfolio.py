from flask import Flask, render_template_string, request, redirect, url_for, send_file, flash
from flask_cors import CORS
import openpyxl
from datetime import datetime
import os
from pathlib import Path
import shutil

app = Flask(__name__)
app.secret_key = 'your-secret-key-here-change-in-production'
CORS(app)

BASE_DIR = Path(__file__).resolve().parent
EXCEL_FILE = BASE_DIR / "projects_data.xlsx"
ALLOWED_EXTENSIONS = {'xlsx'}

UPLOAD_FOLDER = BASE_DIR / "UPLOAD_FOLDER"
LOGOS_DIR = BASE_DIR / "Logos"
FCL_LOGO = LOGOS_DIR / "CM LOGO.jpg"
CM_LOGO = LOGOS_DIR / "farmers-choice-logo.png"

app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

@app.route('/logo/<logo_name>')
def serve_logo(logo_name):
    if logo_name == 'cm':
        if os.path.exists(CM_LOGO):
            return send_file(CM_LOGO, mimetype='image/jpeg')
    elif logo_name == 'fcl':
        if os.path.exists(FCL_LOGO):
            return send_file(FCL_LOGO, mimetype='image/png')
    return '', 404

@app.route('/download-excel')
def download_excel():
    if os.path.exists(EXCEL_FILE):
        return send_file(EXCEL_FILE, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', as_attachment=True, download_name='projects_data.xlsx')
    else:
        flash('Excel file not found!', 'error')
        return redirect(url_for('dashboard'))

@app.route('/upload-excel', methods=['POST'])
def upload_excel():
    if 'file' not in request.files:
        flash('No file selected', 'error')
        return redirect(url_for('dashboard'))
    file = request.files['file']
    if file.filename == '':
        flash('No file selected', 'error')
        return redirect(url_for('dashboard'))
    if file and allowed_file(file.filename):
        if os.path.exists(EXCEL_FILE):
            backup_file = EXCEL_FILE.with_name(EXCEL_FILE.stem + f"_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}" + EXCEL_FILE.suffix)
            shutil.copy2(EXCEL_FILE, backup_file)
            print(f"✅ Backup created: {backup_file}")
        file.save(EXCEL_FILE)
        flash('Excel file uploaded successfully! Previous version backed up.', 'success')
        return redirect(url_for('dashboard'))
    else:
        flash('Invalid file type. Please upload an .xlsx file', 'error')
        return redirect(url_for('dashboard'))

def read_excel_data():
    if not os.path.exists(EXCEL_FILE):
        print(f"⚠️  Excel file '{EXCEL_FILE}' not found!")
        print("📝 Run the create_excel_template.py script first to generate the template.")
        return [], {}
    try:
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws_projects = wb["Projects"]
        projects = []
        for row in ws_projects.iter_rows(min_row=2, values_only=True):
            if not row[0]:
                continue
            project_id = int(row[0]) if row[0] else 0
            project = {
                "id": project_id,
                "name": str(row[1]) if row[1] else "",
                "category": str(row[2]) if row[2] else "",
                "status": str(row[3]) if row[3] else "Not Started",
                "progress": int(row[4]) if row[4] else 0,
                "startDate": str(row[5]) if row[5] else "",
                "endDate": str(row[6]) if row[6] else "",
                "budget": float(row[7]) if row[7] else 0,
                "spent": float(row[8]) if row[8] else 0,
                "team": int(row[9]) if row[9] else 0,
                "lead": str(row[10]) if row[10] else "",
                "risks": str(row[11]) if row[11] else "Low",
                "milestones": []
            }
            projects.append(project)
        ws_milestones = wb["Milestones"]
        milestones_by_project = {}
        for row in ws_milestones.iter_rows(min_row=2, values_only=True):
            if not row[0]:
                continue
            project_id = int(row[0]) if row[0] else 0
            milestone = {
                "name": str(row[1]) if row[1] else "",
                "completed": str(row[2]).lower() in ['yes', 'y', 'true', '1'] if row[2] else False
            }
            if project_id not in milestones_by_project:
                milestones_by_project[project_id] = []
            milestones_by_project[project_id].append(milestone)
        for project in projects:
            if project["id"] in milestones_by_project:
                project["milestones"] = milestones_by_project[project["id"]]
        wb.close()
        return projects, milestones_by_project
    except Exception as e:
        print(f"❌ Error reading Excel file: {e}")
        return [], {}

def write_progress_to_excel(project_id, new_progress):
    try:
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb["Projects"]
        for row in range(2, ws.max_row + 1):
            if ws.cell(row=row, column=1).value == project_id:
                ws.cell(row=row, column=5).value = new_progress
                break
        wb.save(EXCEL_FILE)
        wb.close()
        return True
    except Exception as e:
        print(f"❌ Error updating Excel: {e}")
        return False

HTML = '''<!DOCTYPE html><html><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width, initial-scale=1.0"><title>Portfolio Dashboard 2026</title><script src="/static/js/chart.umd.min.js"></script><style>*{margin:0;padding:0;box-sizing:border-box}body{font-family:system-ui,-apple-system,sans-serif;background:linear-gradient(135deg,#dc2626,#2563eb,#059669);min-height:100vh;padding:2rem}.container{max-width:1400px;margin:0 auto}.header{background:#fff;padding:2rem;border-radius:1rem;box-shadow:0 10px 30px rgba(0,0,0,.2);margin-bottom:2rem;position:relative}.logo-container{display:flex;justify-content:space-between;align-items:center;margin-bottom:1.5rem;gap:2rem;flex-wrap:wrap}.logo-box{flex:1;min-width:150px;max-width:200px;height:100px;border:none;border-radius:.5rem;display:flex;align-items:center;justify-content:center;padding:1rem;background:transparent;overflow:hidden}.logo-box img{max-width:100%;max-height:100%;object-fit:contain;filter:drop-shadow(0 2px 4px rgba(0,0,0,0.08));transition:transform .3s ease}.logo-box img:hover{transform:scale(1.05)}.logo-placeholder{color:#9ca3af;font-size:.875rem;text-align:center;padding:1rem;background:#f9fafb;border-radius:.5rem;border:2px dashed #e5e7eb}.header-content{flex:1;min-width:300px}.header h1{font-size:2.5rem;background:linear-gradient(135deg,#dc2626,#2563eb,#059669);-webkit-background-clip:text;-webkit-text-fill-color:transparent;background-clip:text;margin-bottom:.5rem}.header p{color:#6b7280}.excel-notice{background:#059669;color:#fff;padding:.75rem 1rem;border-radius:.5rem;margin-top:1rem;font-size:.875rem}.excel-notice a{color:#fff;text-decoration:underline}.stats{display:grid;grid-template-columns:repeat(auto-fit,minmax(250px,1fr));gap:1.5rem;margin-bottom:2rem}.stat{background:#fff;padding:1.5rem;border-radius:1rem;box-shadow:0 4px 15px rgba(0,0,0,.1);border-left:4px solid}.stat:nth-child(1){border-left-color:#dc2626}.stat:nth-child(2){border-left-color:#2563eb}.stat:nth-child(3){border-left-color:#059669}.stat:nth-child(4){border-left-color:#dc2626}.stat-label{font-size:.875rem;color:#6b7280;margin-bottom:.5rem}.stat-value{font-size:2.5rem;font-weight:700}.stat:nth-child(1) .stat-value{color:#dc2626}.stat:nth-child(2) .stat-value{color:#2563eb}.stat:nth-child(3) .stat-value{color:#059669}.stat:nth-child(4) .stat-value{color:#dc2626}.stat-detail{font-size:.875rem;color:#9ca3af;margin-top:.25rem}.tabs{background:#fff;border-radius:1rem;box-shadow:0 4px 15px rgba(0,0,0,.1);margin-bottom:2rem;display:flex;border-bottom:2px solid #e5e7eb;overflow-x:auto}.tab{padding:1rem 2rem;cursor:pointer;border:none;background:0 0;font-size:1rem;color:#6b7280;border-bottom:3px solid transparent;transition:all .3s;white-space:nowrap}.tab:hover{color:#2563eb}.tab.active{color:#2563eb;border-bottom-color:#2563eb}.content{display:none}.content.active{display:block}.card{background:#fff;padding:2rem;border-radius:1rem;box-shadow:0 4px 15px rgba(0,0,0,.1);margin-bottom:1.5rem;border-top:4px solid #2563eb}.card-header{display:flex;justify-content:space-between;margin-bottom:1rem;flex-wrap:wrap;gap:1rem}.card-title{font-size:1.5rem;font-weight:700;margin-bottom:.5rem;color:#1f2937}.badges{display:flex;gap:.5rem;flex-wrap:wrap}.badge{padding:.375rem .875rem;border-radius:9999px;font-size:.875rem;font-weight:600}.badge-in-progress{background:#2563eb;color:#fff}.badge-planning{background:#dc2626;color:#fff}.badge-not-started{background:#6b7280;color:#fff}.badge-completed{background:#059669;color:#fff}.badge-category{background:#2563eb;color:#fff}.badge-risk-high{background:#dc2626;color:#fff}.badge-risk-medium{background:#f59e0b;color:#fff}.badge-risk-low{background:#059669;color:#fff}.progress-value{font-size:2rem;font-weight:700;color:#2563eb}.progress-bar{width:100%;height:1rem;background:#e5e7eb;border-radius:9999px;overflow:hidden;margin:1rem 0}.progress-fill{height:100%;transition:width .5s}.progress-green{background:#059669}.progress-blue{background:#2563eb}.progress-yellow{background:#dc2626}.progress-gray{background:#9ca3af}.details{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:1rem;padding:1rem 0;border-top:1px solid #e5e7eb;border-bottom:1px solid #e5e7eb;margin:1rem 0}.detail-label{font-size:.875rem;color:#6b7280}.detail-value{font-weight:600;color:#1f2937;margin-top:.25rem}.milestones{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:.75rem;margin-top:1rem}.milestone{display:flex;align-items:center;gap:.5rem}.milestone-icon{width:1rem;height:1rem;border-radius:50%}.milestone-completed{background:#059669}.milestone-pending{background:#d1d5db}.update-form{display:flex;gap:.5rem;margin-top:1rem;align-items:center;flex-wrap:wrap}.update-input{width:100px;padding:.625rem;border:2px solid #e5e7eb;border-radius:.5rem}.update-btn{padding:.625rem 1.25rem;background:#2563eb;color:#fff;border:none;border-radius:.5rem;cursor:pointer;font-weight:600}.update-btn:hover{background:#1d4ed8}.reload-btn{padding:.625rem 1.25rem;background:#059669;color:#fff;border:none;border-radius:.5rem;cursor:pointer;font-weight:600;margin-left:.5rem}.reload-btn:hover{background:#047857}table{width:100%;background:#fff;border-radius:1rem;overflow:hidden;box-shadow:0 4px 15px rgba(0,0,0,.1)}thead{background:linear-gradient(135deg,#dc2626,#2563eb,#059669);color:#fff}th{padding:1rem;text-align:left;font-size:.875rem;font-weight:600}td{padding:1rem;border-top:1px solid #e5e7eb}tr:hover{background:#f9fafb}.timeline-item{border-left:4px solid #2563eb;padding-left:1.5rem;padding-top:.75rem;padding-bottom:.75rem;margin-bottom:1rem}.timeline-title{font-weight:600;margin-bottom:.25rem}.category-section{background:#fff;padding:2rem;border-radius:1rem;box-shadow:0 4px 15px rgba(0,0,0,.1);margin-bottom:2rem;border-left:4px solid #2563eb}.category-title{font-size:1.5rem;font-weight:700;margin-bottom:1rem;color:#1f2937}.category-item{display:flex;justify-content:space-between;padding:1rem;background:#f9fafb;border-radius:.5rem;margin-bottom:.75rem;align-items:center;flex-wrap:wrap;gap:1rem}.empty-state{background:#fff;padding:3rem;border-radius:1rem;box-shadow:0 4px 15px rgba(0,0,0,.1);text-align:center}.empty-state h2{font-size:1.5rem;color:#1f2937;margin-bottom:1rem}.empty-state p{color:#6b7280;margin-bottom:.5rem}.plan-card{background:#fff;padding:2rem;border-radius:1rem;box-shadow:0 4px 15px rgba(0,0,0,.1);margin-bottom:2rem;border-left:6px solid}.plan-card-electrical{border-left-color:#f59e0b}.plan-card-mechanical{border-left-color:#8b5cf6}.plan-card-civil{border-left-color:#dc2626}.plan-card-industrial{border-left-color:#059669}.plan-card-default{border-left-color:#2563eb}.plan-header{display:flex;justify-content:space-between;align-items:flex-start;margin-bottom:1.5rem;gap:1rem;flex-wrap:wrap}.plan-title{font-size:1.75rem;font-weight:700;color:#1f2937;margin-bottom:.5rem}.plan-section{margin:1.5rem 0;padding:1rem;background:#f9fafb;border-radius:.5rem}.plan-section-title{font-size:1rem;font-weight:600;color:#1f2937;margin-bottom:1rem}.plan-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(250px,1fr));gap:1rem}.plan-item{display:flex;justify-content:space-between;padding:.75rem;background:#fff;border-radius:.375rem;border:1px solid #e5e7eb}.plan-item-label{color:#6b7280;font-size:.875rem}.plan-item-value{font-weight:600;color:#1f2937}.milestone-list{display:flex;flex-direction:column;gap:.75rem}.milestone-item{display:flex;align-items:center;justify-content:space-between;padding:.75rem 1rem;background:#fff;border-radius:.375rem;border:1px solid #e5e7eb}.milestone-item-completed{background:#d1fae5;border-color:#059669}.milestone-info{display:flex;align-items:center;gap:.75rem}.print-btn{padding:.625rem 1.25rem;background:#6b7280;color:#fff;border:none;border-radius:.5rem;cursor:pointer;font-weight:600;display:inline-flex;align-items:center;gap:.5rem}.print-btn:hover{background:#4b5563}.chart-container{background:#fff;padding:2rem;border-radius:1rem;box-shadow:0 4px 15px rgba(0,0,0,.1);margin-bottom:2rem}.chart-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(400px,1fr));gap:2rem;margin-bottom:2rem}.chart-box{background:#fff;padding:2rem;border-radius:1rem;box-shadow:0 4px 15px rgba(0,0,0,.1);border-top:4px solid #2563eb}.chart-title{font-size:1.25rem;font-weight:700;color:#1f2937;margin-bottom:1.5rem;text-align:center}.data-management{background:#fff;padding:2rem;border-radius:1rem;box-shadow:0 4px 15px rgba(0,0,0,.1);margin-bottom:2rem}.data-management h2{font-size:1.5rem;font-weight:700;color:#1f2937;margin-bottom:1.5rem}.data-actions{display:grid;grid-template-columns:repeat(auto-fit,minmax(300px,1fr));gap:1.5rem}.action-card{padding:1.5rem;border:2px solid #e5e7eb;border-radius:.5rem;transition:all .3s}.action-card:hover{border-color:#2563eb;box-shadow:0 4px 12px rgba(37,99,235,.1)}.action-card h3{font-size:1.125rem;font-weight:600;color:#1f2937;margin-bottom:.5rem}.action-card p{color:#6b7280;font-size:.875rem;margin-bottom:1rem}.download-btn{padding:.75rem 1.5rem;background:#059669;color:#fff;border:none;border-radius:.5rem;cursor:pointer;font-weight:600;width:100%;display:flex;align-items:center;justify-content:center;gap:.5rem;text-decoration:none}.download-btn:hover{background:#047857}.upload-area{border:2px dashed #e5e7eb;border-radius:.5rem;padding:1.5rem;text-align:center;cursor:pointer;transition:all .3s}.upload-area:hover{border-color:#2563eb;background:#f9fafb}.upload-area input[type="file"]{display:none}.upload-label{color:#2563eb;font-weight:600;cursor:pointer}.flash-messages{position:fixed;top:2rem;right:2rem;z-index:1000;max-width:400px}.flash{padding:1rem 1.5rem;border-radius:.5rem;margin-bottom:.5rem;box-shadow:0 4px 12px rgba(0,0,0,.15);animation:slideIn .3s ease}.flash-success{background:#059669;color:#fff}.flash-error{background:#dc2626;color:#fff}@keyframes slideIn{from{transform:translateX(400px);opacity:0}to{transform:translateX(0);opacity:1}}@media print{body{background:#fff;padding:0}.tabs,.update-form,.print-btn,.excel-notice,.data-management{display:none}.content{display:block!important}}@media(max-width:768px){body{padding:1rem}.header h1{font-size:1.75rem}.stats{grid-template-columns:1fr}.tabs{justify-content:flex-start}.card-header{flex-direction:column}.logo-container{flex-direction:column}.logo-box{max-width:100%}.plan-header{flex-direction:column}.chart-grid{grid-template-columns:1fr}.data-actions{grid-template-columns:1fr}}.chart-grid{grid-template-columns:repeat(2,1fr);gap:2rem}.chart-box{padding:2rem}.chart-box canvas{height:300px!important;max-height:300px!important}.chart-container{padding:2rem}.chart-container canvas{height:350px!important;max-height:350px!important}@media print{.chart-box canvas{height:250px!important}.chart-container canvas{height:280px!important}}@media(max-width:768px){.chart-grid{grid-template-columns:1fr}}</style></head><body><div class="container">{% with messages = get_flashed_messages(with_categories=true) %}{% if messages %}<div class="flash-messages">{% for category, message in messages %}<div class="flash flash-{{ category }}">{{ message }}</div>{% endfor %}</div>{% endif %}{% endwith %}<div class="header"><div class="logo-container"><div class="logo-box">{% if cm_logo_exists %}<img src="/logo/cm" alt="CM Logo">{% else %}<div class="logo-placeholder">CM Logo<br><small>File not found</small></div>{% endif %}</div><div class="header-content"><h1>🔧 2026 Projects Portfolio</h1><p>Project tracking across all disciplines</p></div><div class="logo-box">{% if fcl_logo_exists %}<img src="/logo/fcl" alt="FCL Logo">{% else %}<div class="logo-placeholder">FCL Logo<br><small>File not found</small></div>{% endif %}</div></div></div></div>{% if projects %}<div class="stats"><div class="stat"><div class="stat-label">Total Projects</div><div class="stat-value">{{s.total_projects}}</div><div class="stat-detail">{{s.active_projects}} active</div></div><div class="stat"><div class="stat-label">Avg Progress</div><div class="stat-value">{{s.avg_progress}}%</div><div class="stat-detail">Across all projects</div></div><div class="stat"><div class="stat-label">Budget Used</div><div class="stat-value">{{s.budget_utilization}}%</div><div class="stat-detail">KES{{"%.1f"|format(s.total_spent/1000000)}}M of KES{{"%.1f"|format(s.total_budget/1000000)}}M</div></div><div class="stat"><div class="stat-label">Team Members</div><div class="stat-value">{{s.total_team_members}}</div><div class="stat-detail">Across all teams</div></div></div><div class="tabs"><button class="tab active"onclick="showTab('graphs')">📈 Summary Graphs</button><button class="tab"onclick="showTab('overview')">📋 Overview</button><button class="tab"onclick="showTab('plan')">📑 Project Plan</button><button class="tab"onclick="showTab('table')">📊 Table</button><button class="tab"onclick="showTab('timeline')">📅 Timeline</button><button class="tab"onclick="showTab('manage')">⚙️ Manage Data</button></div><div id="graphs"class="content active"><div class="chart-grid"><div class="chart-box"><h3 class="chart-title">Budget Overview by Project</h3><canvas id="budgetChart"></canvas></div><div class="chart-box"><h3 class="chart-title">Progress by Category</h3><canvas id="categoryProgressChart"></canvas></div></div><div class="chart-container"><h3 class="chart-title">Project Progress Comparison</h3><canvas id="progressChart"></canvas></div></div><div id="overview"class="content">{%for p in projects%}<div class="card"><div class="card-header"><div><div class="card-title">{{p.name}}</div><div class="badges"><span class="badge badge-{{p.status.lower().replace(' ','-')}}">{{p.status}}</span><span class="badge badge-category">{{p.category}}</span><span class="badge badge-risk-{{p.risks.lower()}}">Risk:{{p.risks}}</span></div></div><div style="text-align:right"><div style="font-size:.875rem;color:#6b7280">Progress</div><div class="progress-value">{{p.progress}}%</div></div></div><div class="progress-bar"><div class="progress-fill {%if p.progress>=75%}progress-green{%elif p.progress>=50%}progress-blue{%elif p.progress>=25%}progress-yellow{%else%}progress-gray{%endif%}"style="width:{{p.progress}}%"></div></div><form action="/update/{{p.id}}"method="POST"class="update-form"><input type="number"name="progress"value="{{p.progress}}"min="0"max="100"class="update-input"required><button type="submit"class="update-btn">💾 Update Progress</button><span style="font-size:.875rem;color:#6b7280;margin-left:1rem">Updates Excel file automatically</span></form><div class="details"><div><div class="detail-label">📅 Start Date</div><div class="detail-value">{{p.startDate}}</div></div><div><div class="detail-label">⏰ End Date</div><div class="detail-value">{{p.endDate}}</div></div><div><div class="detail-label">👥 Team Size</div><div class="detail-value">{{p.team}} engineers</div></div><div><div class="detail-label">👤 Lead</div><div class="detail-value">{{p.lead}}</div></div><div><div class="detail-label">💰 Budget</div><div class="detail-value">KES{{"%.1f"|format(p.budget/1000000)}}M</div><div style="font-size:.75rem;color:#9ca3af">KES{{"%.1f"|format(p.spent/1000000)}}M spent</div></div></div>{% if p.milestones %}<div><div style="font-size:.875rem;font-weight:600;color:#1f2937;margin-bottom:.5rem">Milestones:</div><div class="milestones">{%for m in p.milestones%}<div class="milestone"><div class="milestone-icon {%if m.completed%}milestone-completed{%else%}milestone-pending{%endif%}"></div><span style="font-size:.875rem">{{m.name}}</span></div>{%endfor%}</div></div>{% endif %}</div>{%endfor%}</div><div id="plan"class="content"><div style="margin-bottom:1.5rem;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:1rem"><h2 style="font-size:2rem;font-weight:700;color:#fff">📑 Detailed Project Plan 2026</h2><button onclick="window.print()"class="print-btn">🖨️ Print Plan</button></div>{%for p in projects%}<div class="plan-card plan-card-{%if 'electrical'in p.category.lower()%}electrical{%elif'mechanical'in p.category.lower()%}mechanical{%elif'civil'in p.category.lower()%}civil{%elif'industrial'in p.category.lower()%}industrial{%else%}default{%endif%}"><div class="plan-header"><div><div class="plan-title">{{p.name}}</div><div class="badges"><span class="badge badge-{{p.status.lower().replace(' ','-')}}">{{p.status}}</span><span class="badge badge-category">{{p.category}}</span><span class="badge badge-risk-{{p.risks.lower()}}">{{p.risks}} Risk</span></div></div><div style="text-align:right"><div style="font-size:.75rem;color:#6b7280">Overall Progress</div><div style="font-size:2rem;font-weight:700;color:#2563eb">{{p.progress}}%</div></div></div><div class="plan-section"><div class="plan-section-title">📊 Project Overview</div><div class="plan-grid"><div class="plan-item"><span class="plan-item-label">Project ID</span><span class="plan-item-value">#{{p.id}}</span></div><div class="plan-item"><span class="plan-item-label">Project Lead</span><span class="plan-item-value">{{p.lead}}</span></div><div class="plan-item"><span class="plan-item-label">Team Size</span><span class="plan-item-value">{{p.team}} Engineers</span></div><div class="plan-item"><span class="plan-item-label">Start Date</span><span class="plan-item-value">{{p.startDate}}</span></div><div class="plan-item"><span class="plan-item-label">End Date</span><span class="plan-item-value">{{p.endDate}}</span></div></div></div><div class="plan-section"><div class="plan-section-title">💰 Budget & Resources</div><div class="plan-grid"><div class="plan-item"><span class="plan-item-label">Total Budget</span><span class="plan-item-value">KES{{"%.2f"|format(p.budget/1000000)}}M</span></div><div class="plan-item"><span class="plan-item-label">Amount Spent</span><span class="plan-item-value">KES{{"%.2f"|format(p.spent/1000000)}}M</span></div><div class="plan-item"><span class="plan-item-label">Remaining Budget</span><span class="plan-item-value">KES{{"%.2f"|format((p.budget-p.spent)/1000000)}}M</span></div><div class="plan-item"><span class="plan-item-label">Budget Utilization</span><span class="plan-item-value">{{"%.1f"|format((p.spent/p.budget*100)if p.budget>0 else 0)}}%</span></div></div></div>{%if p.milestones%}<div class="plan-section"><div class="plan-section-title">🎯 Project Milestones</div><div class="milestone-list">{%for m in p.milestones%}<div class="milestone-item{%if m.completed%} milestone-item-completed{%endif%}"><div class="milestone-info"><div class="milestone-icon {%if m.completed%}milestone-completed{%else%}milestone-pending{%endif%}"></div><span style="font-weight:500">{{m.name}}</span></div><span class="badge {%if m.completed%}badge-completed{%else%}badge-not-started{%endif%}">{%if m.completed%}✓ Completed{%else%}Pending{%endif%}</span></div>{%endfor%}</div><div style="margin-top:1rem;padding:.75rem;background:#fff;border-radius:.375rem;border:1px solid #e5e7eb;display:flex;justify-content:space-between"><span style="font-weight:600;color:#1f2937">Milestone Progress:</span><span style="font-weight:700;color:#2563eb">{{(p.milestones|selectattr('completed')|list|length)}} of {{p.milestones|length}} completed ({{"%.0f"|format((p.milestones|selectattr('completed')|list|length)/p.milestones|length*100 if p.milestones|length>0 else 0)}}%)</span></div></div>{%endif%}<div class="plan-section"><div class="plan-section-title">⚠️ Risk Assessment & Status</div><div class="plan-grid"><div class="plan-item"><span class="plan-item-label">Risk Level</span><span class="plan-item-value"><span class="badge badge-risk-{{p.risks.lower()}}">{{p.risks}}</span></span></div><div class="plan-item"><span class="plan-item-label">Current Status</span><span class="plan-item-value"><span class="badge badge-{{p.status.lower().replace(' ','-')}}">{{p.status}}</span></span></div><div class="plan-item"><span class="plan-item-label">Schedule Status</span><span class="plan-item-value">{%if p.progress>=50%}<span style="color:#059669">✓ On Track</span>{%else%}<span style="color:#f59e0b">⚠ Monitor</span>{%endif%}</span></div><div class="plan-item"><span class="plan-item-label">Budget Status</span><span class="plan-item-value">{%set budget_percent=(p.spent/p.budget*100)if p.budget>0 else 0%}{%if budget_percent<p.progress%}<span style="color:#059669">✓ Under Budget</span>{%elif budget_percent<p.progress*1.1%}<span style="color:#f59e0b">⚠ Monitor</span>{%else%}<span style="color:#dc2626">⚠ Over Budget</span>{%endif%}</span></div></div></div></div>{%endfor%}</div><div id="table"class="content"><table><thead><tr><th>Project</th><th>Category</th><th>Lead</th><th>Status</th><th>Progress</th><th>Team</th><th>Budget</th><th>Risk</th></tr></thead><tbody>{%for p in projects%}<tr><td><strong>{{p.name}}</strong></td><td>{{p.category}}</td><td>{{p.lead}}</td><td><span class="badge badge-{{p.status.lower().replace(' ','-')}}">{{p.status}}</span></td><td>{{p.progress}}%</td><td>{{p.team}}</td><td>KES{{"%.1f"|format(p.budget/1000000)}}M</td><td><span class="badge badge-risk-{{p.risks.lower()}}">{{p.risks}}</span></td></tr>{%endfor%}</tbody></table></div><div id="timeline"class="content"><div class="card"><h3 style="margin-bottom:1.5rem">Project Timeline 2026</h3>{%for p in projects|sort(attribute='startDate')%}<div class="timeline-item"><div style="display:flex;justify-content:space-between;margin-bottom:.5rem;flex-wrap:wrap;gap:.5rem"><div><div class="timeline-title">{{p.name}}</div><div style="font-size:.875rem;color:#6b7280">{{p.category}}</div></div><span class="badge badge-{{p.status.lower().replace(' ','-')}}">{{p.status}}</span></div><div style="font-size:.875rem;color:#6b7280">📅 {{p.startDate}} → {{p.endDate}} | {{p.progress}}% Complete</div></div>{%endfor%}</div></div><div id="manage"class="content"><div class="data-management"><h2>⚙️ Manage Project Data</h2><div class="data-actions"><div class="action-card"><h3>📥 Download Data</h3><p>Download the current Excel file with all project data</p><a href="/download-excel"class="download-btn">⬇️ Download projects_data.xlsx</a></div><div class="action-card"><h3>📤 Upload Data</h3><p>Upload a new Excel file to replace current data (creates backup)</p><form action="/upload-excel"method="POST"enctype="multipart/form-data"><div class="upload-area"onclick="document.getElementById('fileInput').click()"><input type="file"id="fileInput"name="file"accept=".xlsx"onchange="this.form.submit()"><p style="margin-bottom:.5rem">📁 Click to select Excel file</p><p class="upload-label">Choose .xlsx file</p></div></form></div></div></div></div>{% else %}<div class="empty-state"><h2>📊 No Project Data Found</h2><p>The Excel file "projects_data.xlsx" was not found or contains no data.</p><p style="margin-top:1rem">Please follow these steps:</p><ol style="text-align:left;max-width:500px;margin:1.5rem auto;line-height:1.8"><li>Run: <code style="background:#f3f4f6;padding:.25rem .5rem;border-radius:.25rem">python create_excel_template.py</code></li><li>Fill in your project data in the Excel file</li><li>Refresh this page</li></ol></div>{% endif %}</div><script>function showTab(t){document.querySelectorAll('.content').forEach(c=>c.classList.remove('active'));document.querySelectorAll('.tab').forEach(b=>b.classList.remove('active'));document.getElementById(t).classList.add('active');event.target.classList.add('active')}{% if projects %}const projects={{projects|tojson}};new Chart(document.getElementById('budgetChart'),{type:'bar',data:{labels:projects.map(p=>p.name),datasets:[{label:'Budget',data:projects.map(p=>p.budget/1000000),backgroundColor:'#2563eb'},{label:'Spent',data:projects.map(p=>p.spent/1000000),backgroundColor:'#dc2626'}]},options:{responsive:true,maintainAspectRatio:false,scales:{y:{beginAtZero:true,title:{display:true,text:'Amount (KES Millions)'}}},plugins:{legend:{position:'bottom'}}}});const catProgress={};projects.forEach(p=>{if(!catProgress[p.category])catProgress[p.category]=[];catProgress[p.category].push(p.progress)});const catAvg={};Object.keys(catProgress).forEach(cat=>{const arr=catProgress[cat];catAvg[cat]=arr.reduce((a,b)=>a+b,0)/arr.length});new Chart(document.getElementById('categoryProgressChart'),{type:'bar',data:{labels:Object.keys(catAvg),datasets:[{label:'Average Progress (%)',data:Object.values(catAvg),backgroundColor:['#2563eb','#059669','#f59e0b','#8b5cf6','#dc2626']}]},options:{responsive:true,maintainAspectRatio:false,scales:{y:{beginAtZero:true,max:100}},plugins:{legend:{position:'bottom'}}}});new Chart(document.getElementById('progressChart'),{type:'line',data:{labels:projects.map(p=>p.name),datasets:[{label:'Progress (%)',data:projects.map(p=>p.progress),borderColor:'#2563eb',backgroundColor:'rgba(37,99,235,0.1)',fill:true,tension:0.4}]},options:{responsive:true,maintainAspectRatio:false,scales:{y:{beginAtZero:true,max:100}},plugins:{legend:{position:'bottom'}}}});{% endif %}setTimeout(()=>{document.querySelectorAll('.flash').forEach(el=>el.style.display='none')},5000);</script></body></html>'''

def calc_stats(projects):
    if not projects:
        return {"total_projects": 0, "active_projects": 0, "total_budget": 0, "total_spent": 0, "budget_utilization": 0, "avg_progress": 0, "total_team_members": 0}
    tb = sum(p['budget'] for p in projects)
    ts = sum(p['spent'] for p in projects)
    return {"total_projects": len(projects), "active_projects": len([p for p in projects if p['status']=='In Progress']), "total_budget": tb, "total_spent": ts, "budget_utilization": round((ts/tb*100),2) if tb>0 else 0, "avg_progress": round(sum(p['progress'] for p in projects)/len(projects),2), "total_team_members": sum(p['team'] for p in projects)}

def get_cats(projects):
    cats = {}
    for p in projects:
        cats[p['category']] = cats.get(p['category'],0)+1
    return cats

@app.route('/')
def dashboard():
    projects, _ = read_excel_data()
    cm_logo_exists = os.path.exists(CM_LOGO)
    fcl_logo_exists = os.path.exists(FCL_LOGO)
    return render_template_string(HTML, projects=projects, s=calc_stats(projects), categories=get_cats(projects), cm_logo_exists=cm_logo_exists, fcl_logo_exists=fcl_logo_exists)

@app.route('/update/<int:pid>', methods=['POST'])
def update(pid):
    prog = int(request.form.get('progress',0))
    prog = max(0, min(100, prog))
    write_progress_to_excel(pid, prog)
    return redirect(url_for('dashboard'))

if __name__=='__main__':
    print("\n" + "="*70)
    print("🚀 ENGINEERING DASHBOARD 2026 - EXCEL INTEGRATED")
    print("="*70)
    if os.path.exists(EXCEL_FILE):
        projects, _ = read_excel_data()
        print(f"✅ Excel file loaded: {len(projects)} projects found")
    else:
        print(f"⚠️  Excel file '{EXCEL_FILE}' not found!")
        print("📝 Run: python create_excel_template.py")
    print("\n🖼️  Logo Status:")
    print(f"  CM Logo: {'✅ Found' if os.path.exists(CM_LOGO) else '❌ Not Found'}")
    print(f"  FCL Logo: {'✅ Found' if os.path.exists(FCL_LOGO) else '❌ Not Found'}")
    print("\n" + "="*70)
    print("🌐 DASHBOARD RUNNING AT:")
    print("="*70)
    print("\n   👉 http://localhost:5000")
    print("   👉 http://127.0.0.1:5000")
    print("\n💡 Copy one of the URLs above and paste in your browser")
    print("="*70)
    print("📊 Available Tabs:")
    print("   - Summary Graphs (Visual analytics) ⭐")
    print("   - Overview (Main dashboard)")
    print("   - Project Plan (Detailed breakdown)")
    print("   - Table (Data table view)")
    print("   - Timeline (Project timeline)")
    print("   - Manage Data (Upload/Download Excel) ⭐")
    print("="*70)
    print("💾 Excel File: projects_data.xlsx")
    print("🔄 Press Ctrl+C to stop the server")
    print("="*70 + "\n")
    app.run(host='0.0.0.0', port=5000)