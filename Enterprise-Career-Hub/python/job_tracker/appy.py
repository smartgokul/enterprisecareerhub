import os
from datetime import datetime
from io import BytesIO
import pandas as pd
from flask import Flask, render_template, request, redirect, url_for, flash, send_file
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import inspect, text

app = Flask(__name__)
app.secret_key = os.environ.get("FLASK_SECRET_KEY", "development-only-change-me")

# Configuration setup
db_path = os.environ.get(
    "JOB_TRACKER_DATABASE_PATH",
    os.path.join(os.path.dirname(__file__), 'database.db'),
)
app.config['SQLALCHEMY_DATABASE_URI'] = f'sqlite:///{db_path}'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
db = SQLAlchemy(app)

# Database Architecture Schema Mapping
class Application(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    company = db.Column(db.String(100), nullable=False)
    role = db.Column(db.String(100), nullable=False)
    location = db.Column(db.String(100), default="Bangalore")
    status = db.Column(db.String(50), default="Applied")
    applied_date = db.Column(db.Date, default=db.func.current_date()) # New Date Field Mapping
    account_reference = db.Column(db.String(150))
    link = db.Column(db.String(255))
    notes = db.Column(db.Text)


def migrate_application_table():
    columns = {column["name"] for column in inspect(db.engine).get_columns("application")}
    with db.engine.begin() as connection:
        if "account_reference" not in columns:
            connection.execute(text("ALTER TABLE application ADD COLUMN account_reference VARCHAR(150)"))
        credential_columns = [
            name for name in ("portal_username", "portal_password") if name in columns
        ]
        if credential_columns:
            assignments = ", ".join(f"{name} = NULL" for name in credential_columns)
            connection.execute(text(f"UPDATE application SET {assignments}"))


with app.app_context():
    db.create_all()
    migrate_application_table()

# Helper utilities to safely format string values to datetime object signatures
def parse_date(date_str):
    if not date_str:
        return datetime.today().date()
    try:
        return datetime.strptime(date_str, '%Y-%m-%d').date()
    except ValueError:
        return datetime.today().date()

@app.route('/')
def index():
    applications = Application.query.order_by(Application.applied_date.desc()).all()
    
    # Generate dynamic month list for analytical reporting blocks
    # Using SQL to safely extract unique Year-Month metrics directly from storage engines
    monthly_stats = db.session.query(
        db.func.strftime('%Y-%m', Application.applied_date).label('month'),
        db.func.count(Application.id).label('count')
    ).group_by('month').order_by(db.desc('month')).all()

    return render_template('index.html', applications=applications, monthly_stats=monthly_stats)

@app.route('/add', methods=['POST'])
def add_application():
    try:
        new_app = Application(
            company=request.form.get('company'),
            role=request.form.get('role'),
            location=request.form.get('location', 'Bangalore'),
            status=request.form.get('status', 'Applied'),
            applied_date=parse_date(request.form.get('applied_date')),
            account_reference=request.form.get('account_reference'),
            link=request.form.get('link'),
            notes=request.form.get('notes')
        )
        db.session.add(new_app)
        db.session.commit()
        flash("Application successfully written to database system.", "success")
    except Exception as e:
        db.session.rollback()
        flash(f"Data Write Failure Instance: {str(e)}", "danger")
    return redirect(url_for('index'))

@app.route('/edit/<int:id>', methods=['POST'])
def edit_application(id):
    app_record = Application.query.get_or_404(id)
    try:
        app_record.company = request.form.get('company')
        app_record.role = request.form.get('role')
        app_record.location = request.form.get('location')
        app_record.status = request.form.get('status')
        app_record.applied_date = parse_date(request.form.get('applied_date'))
        app_record.account_reference = request.form.get('account_reference')
        app_record.link = request.form.get('link')
        app_record.notes = request.form.get('notes')
        
        db.session.commit()
        flash(f"Application record ID #{id} successfully updated.", "success")
    except Exception as e:
        db.session.rollback()
        flash(f"Modification execution error: {str(e)}", "danger")
    return redirect(url_for('index'))

@app.route('/delete/<int:id>', methods=['POST', 'GET'])
def delete_application(id):
    app_record = Application.query.get_or_404(id)
    try:
        db.session.delete(app_record)
        db.session.commit()
        flash("Record cleanly removed from tracking database.", "warning")
    except Exception as e:
        db.session.rollback()
        flash(f"Purge execution aborted: {str(e)}", "danger")
    return redirect(url_for('index'))

@app.route('/export')
def export_data():
    apps = Application.query.all()
    columns = [
        'ID', 'Company', 'Role', 'Location', 'Status', 'Applied Date',
        'Account Reference', 'URL', 'Notes',
    ]
    data_list = [{
        'ID': a.id, 'Company': a.company, 'Role': a.role, 'Location': a.location,
        'Status': a.status, 'Applied Date': a.applied_date.strftime('%Y-%m-%d') if a.applied_date else '',
        'Account Reference': a.account_reference, 'URL': a.link, 'Notes': a.notes
    } for a in apps]
    output = BytesIO()
    pd.DataFrame(data_list, columns=columns).to_excel(output, index=False)
    output.seek(0)
    return send_file(
        output,
        as_attachment=True,
        download_name="Job_Applications_Master.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

@app.route('/import', methods=['POST'])
def import_data():
    if 'file' not in request.files:
        flash('No file partition uploaded.', 'danger')
        return redirect(url_for('index'))
    
    file = request.files['file']
    if file.filename == '':
        flash('Null file submission target.', 'danger')
        return redirect(url_for('index'))
        
    try:
        df = pd.read_excel(file)
        # Match Excel Columns seamlessly to ORM engine
        for _, row in df.iterrows():
            new_entry = Application(
                company=str(row.get('Company', '')),
                role=str(row.get('Role', '')),
                location=str(row.get('Location', 'Bangalore')),
                status=str(row.get('Status', 'Applied')),
                applied_date=parse_date(str(row.get('Applied Date', ''))),
                account_reference=str(row.get('Account Reference', '')),
                link=str(row.get('URL', '')),
                notes=str(row.get('Notes', ''))
            )
            db.session.add(new_entry)
        db.session.commit()
        flash("Excel ledger columns converted and populated successfully.", "success")
    except Exception as e:
        db.session.rollback()
        flash(f"Excel structural formatting import failure: {str(e)}", "danger")
        
    return redirect(url_for('index'))

if __name__ == '__main__':
    app.run(host='127.0.0.1', port=5000, debug=os.environ.get("FLASK_DEBUG") == "1")