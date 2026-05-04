import os
import re
import uuid
import zipfile
import tempfile
import shutil
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.header import Header
from datetime import datetime, timedelta
from flask import Flask, render_template, request, redirect, url_for, flash, send_file, jsonify, Response, session
from flask_sqlalchemy import SQLAlchemy
from werkzeug.utils import secure_filename
from openpyxl import load_workbook

app = Flask(__name__)
app.config['SECRET_KEY'] = 'homework-helper-secret-key-2026'
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///homework.db'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
app.config['UPLOAD_FOLDER'] = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'uploads')
app.config['MAX_CONTENT_LENGTH'] = 100 * 1024 * 1024

app.config['MAIL_ENABLED'] = False
app.config['MAIL_SERVER'] = 'smtp.qq.com'
app.config['MAIL_PORT'] = 465
app.config['MAIL_USE_SSL'] = True
app.config['MAIL_USERNAME'] = ''
app.config['MAIL_PASSWORD'] = ''
app.config['MAIL_SENDER'] = ''

db = SQLAlchemy(app)

if not os.path.exists(app.config['UPLOAD_FOLDER']):
    os.makedirs(app.config['UPLOAD_FOLDER'])


class Student(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    student_id = db.Column(db.String(50), unique=True, nullable=False)
    name = db.Column(db.String(100), nullable=False)
    email = db.Column(db.String(200), nullable=True)
    submissions = db.relationship('Submission', backref='student', lazy=True)


class Assignment(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    title = db.Column(db.String(200), nullable=False)
    description = db.Column(db.Text, default='')
    deadline = db.Column(db.DateTime, nullable=True)
    allow_late = db.Column(db.Boolean, default=False)
    late_grace_minutes = db.Column(db.Integer, default=0)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    is_active = db.Column(db.Boolean, default=True)
    reminders_sent = db.Column(db.Integer, default=0)
    submissions = db.relationship('Submission', backref='assignment', lazy=True)


class Submission(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    student_id = db.Column(db.Integer, db.ForeignKey('student.id'), nullable=False)
    assignment_id = db.Column(db.Integer, db.ForeignKey('assignment.id'), nullable=False)
    file_path = db.Column(db.String(500), nullable=True)
    original_filename = db.Column(db.String(200), nullable=True)
    submitted_at = db.Column(db.DateTime, default=datetime.utcnow)
    is_submitted = db.Column(db.Boolean, default=False)
    is_late = db.Column(db.Boolean, default=False)
    rating = db.Column(db.Integer, nullable=True)
    feedback = db.Column(db.Text, nullable=True)


def normalize_text(text):
    if text is None:
        return ''
    text = str(text)
    text = re.sub(r'\s+', '', text)
    text = text.strip()
    return text


def normalize_name(name):
    if name is None:
        return ''
    name = str(name)
    name = re.sub(r'\s+', '', name)
    name = name.strip()
    return name


def parse_datetime(date_str, time_str=None):
    if not date_str:
        return None
    try:
        if time_str:
            dt_str = f"{date_str} {time_str}"
            return datetime.strptime(dt_str, '%Y-%m-%d %H:%M')
        else:
            return datetime.strptime(date_str, '%Y-%m-%d')
    except ValueError:
        return None


def is_overdue(assignment):
    if not assignment or not assignment.deadline:
        return False
    now = datetime.now()
    deadline = assignment.deadline
    if assignment.allow_late and assignment.late_grace_minutes > 0:
        deadline = deadline + timedelta(minutes=assignment.late_grace_minutes)
    return now > deadline


def get_remaining_time(assignment):
    if not assignment or not assignment.deadline:
        return None
    now = datetime.now()
    deadline = assignment.deadline
    if assignment.allow_late and assignment.late_grace_minutes > 0:
        deadline = deadline + timedelta(minutes=assignment.late_grace_minutes)
    remaining = deadline - now
    if remaining.total_seconds() < 0:
        return None
    return remaining


def send_email(to_email, subject, body):
    if not app.config.get('MAIL_ENABLED'):
        return False
    
    try:
        msg = MIMEMultipart()
        msg['From'] = app.config['MAIL_SENDER']
        msg['To'] = to_email
        msg['Subject'] = Header(subject, 'utf-8')
        
        msg.attach(MIMEText(body, 'plain', 'utf-8'))
        
        if app.config['MAIL_USE_SSL']:
            server = smtplib.SMTP_SSL(app.config['MAIL_SERVER'], app.config['MAIL_PORT'])
        else:
            server = smtplib.SMTP(app.config['MAIL_SERVER'], app.config['MAIL_PORT'])
            server.starttls()
        
        server.login(app.config['MAIL_USERNAME'], app.config['MAIL_PASSWORD'])
        server.sendmail(app.config['MAIL_SENDER'], to_email, msg.as_string())
        server.quit()
        return True
    except Exception as e:
        print(f"邮件发送失败: {e}")
        return False


def check_and_send_reminders():
    now = datetime.now()
    assignments = Assignment.query.filter_by(is_active=True).all()
    
    for assignment in assignments:
        if not assignment.deadline:
            continue
        
        remaining = assignment.deadline - now
        hours_remaining = remaining.total_seconds() / 3600
        
        if hours_remaining <= 24 and hours_remaining > 0 and assignment.reminders_sent == 0:
            send_reminders_to_all(assignment, "24小时提醒")
            assignment.reminders_sent = 1
        elif hours_remaining <= 6 and hours_remaining > 0 and assignment.reminders_sent < 2:
            send_reminders_to_all(assignment, "6小时提醒")
            assignment.reminders_sent = 2
        elif hours_remaining <= 1 and hours_remaining > 0 and assignment.reminders_sent < 3:
            send_reminders_to_all(assignment, "1小时提醒")
            assignment.reminders_sent = 3
    
    db.session.commit()


def send_reminders_to_all(assignment, reminder_type):
    submissions = Submission.query.filter_by(
        assignment_id=assignment.id,
        is_submitted=False
    ).all()
    
    for submission in submissions:
        student = submission.student
        if student.email:
            subject = f"【提醒】作业《{assignment.title}》{reminder_type}"
            body = f"""
{student.name} 同学：

您有一份作业即将截止！

作业名称：{assignment.title}
截止时间：{assignment.deadline.strftime('%Y-%m-%d %H:%M')}

请尽快提交作业，逾期将影响您的成绩。

此邮件为自动发送，请勿回复。
            """
            send_email(student.email, subject, body)


@app.route('/')
def index():
    return redirect(url_for('teacher'))


@app.route('/teacher')
def teacher():
    students = Student.query.order_by(Student.student_id).all()
    active_assignment = Assignment.query.filter_by(is_active=True).first()
    
    if active_assignment:
        check_and_send_reminders()
        submissions = Submission.query.filter_by(assignment_id=active_assignment.id).all()
        submission_dict = {s.student_id: s for s in submissions}
        total = len(students)
        submitted = sum(1 for s in submissions if s.is_submitted)
        on_time = sum(1 for s in submissions if s.is_submitted and not s.is_late)
        late = sum(1 for s in submissions if s.is_submitted and s.is_late)
        ratio = (submitted / total * 100) if total > 0 else 0
        remaining_time = get_remaining_time(active_assignment)
    else:
        submission_dict = {}
        ratio = 0
        submitted = 0
        on_time = 0
        late = 0
        total = 0
        remaining_time = None
    
    assignments = Assignment.query.order_by(Assignment.created_at.desc()).all()
    
    return render_template('teacher.html', 
                         students=students,
                         active_assignment=active_assignment,
                         submission_dict=submission_dict,
                         ratio=ratio,
                         submitted=submitted,
                         on_time=on_time,
                         late=late,
                         total=total,
                         assignments=assignments,
                         remaining_time=remaining_time,
                         now=datetime.now())


@app.route('/student', methods=['GET', 'POST'])
def student():
    if request.method == 'POST':
        student_identifier = request.form.get('identifier', '')
        student_identifier = normalize_text(student_identifier)
        
        student = Student.query.filter(
            (Student.student_id == student_identifier) | 
            (Student.name == student_identifier)
        ).first()
        
        if not student:
            flash('未找到该学生，请检查学号或姓名是否正确')
            return redirect(url_for('student'))
        
        active_assignment = Assignment.query.filter_by(is_active=True).first()
        
        if not active_assignment:
            flash('当前没有进行中的作业')
            return redirect(url_for('student'))
        
        if active_assignment.deadline and not active_assignment.allow_late:
            if datetime.now() > active_assignment.deadline:
                flash('作业已截止，无法提交')
                return redirect(url_for('student'))
        
        if 'file' not in request.files:
            flash('没有选择文件')
            return redirect(request.url)
        
        file = request.files['file']
        
        if file.filename == '':
            flash('没有选择文件')
            return redirect(request.url)
        
        if file:
            original_filename = secure_filename(file.filename)
            if not original_filename:
                original_filename = 'uploaded_file'
            ext = os.path.splitext(original_filename)[1]
            if not ext:
                ext = '.file'
            
            unique_id = uuid.uuid4().hex[:12]
            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
            safe_student_id = re.sub(r'[^\w\-]', '', student.student_id)
            safe_student_name = re.sub(r'[^\w\-]', '', student.name)
            if not safe_student_name:
                safe_student_name = 'student'
            
            new_filename = f"{safe_student_id}_{safe_student_name}_{active_assignment.id}_{timestamp}_{unique_id}{ext}"
            file_path = os.path.join(app.config['UPLOAD_FOLDER'], new_filename)
            
            while os.path.exists(file_path):
                unique_id = uuid.uuid4().hex[:12]
                new_filename = f"{safe_student_id}_{safe_student_name}_{active_assignment.id}_{timestamp}_{unique_id}{ext}"
                file_path = os.path.join(app.config['UPLOAD_FOLDER'], new_filename)
            
            file.save(file_path)
            
            submission = Submission.query.filter_by(
                student_id=student.id,
                assignment_id=active_assignment.id
            ).first()
            
            old_file_path = None
            if submission and submission.file_path and os.path.exists(submission.file_path):
                old_file_path = submission.file_path
            
            is_late = False
            if active_assignment.deadline:
                if datetime.now() > active_assignment.deadline:
                    if not active_assignment.allow_late:
                        try:
                            os.remove(file_path)
                        except:
                            pass
                        flash('作业已截止，无法提交')
                        return redirect(url_for('student'))
                    else:
                        is_late = True
            
            if submission:
                submission.file_path = file_path
                submission.original_filename = original_filename
                submission.submitted_at = datetime.utcnow()
                submission.is_submitted = True
                submission.is_late = is_late
            else:
                submission = Submission(
                    student_id=student.id,
                    assignment_id=active_assignment.id,
                    file_path=file_path,
                    original_filename=original_filename,
                    is_submitted=True,
                    is_late=is_late
                )
                db.session.add(submission)
            
            db.session.commit()
            
            if old_file_path and old_file_path != file_path:
                try:
                    os.remove(old_file_path)
                except:
                    pass
            
            if is_late:
                flash(f'{student.name}，作业提交成功！（迟交）')
            else:
                flash(f'{student.name}，作业提交成功！')
            return redirect(url_for('student'))
    
    active_assignment = Assignment.query.filter_by(is_active=True).first()
    remaining_time = get_remaining_time(active_assignment) if active_assignment else None
    is_overdue_flag = is_overdue(active_assignment) if active_assignment else False
    
    return render_template('student.html', 
                         active_assignment=active_assignment,
                         remaining_time=remaining_time,
                         is_overdue=is_overdue_flag,
                         now=datetime.now())


@app.route('/import_excel', methods=['POST'])
def import_excel():
    if 'file' not in request.files:
        flash('没有选择文件')
        return redirect(url_for('teacher'))
    
    file = request.files['file']
    
    if file.filename == '':
        flash('没有选择文件')
        return redirect(url_for('teacher'))
    
    if file and (file.filename.endswith('.xlsx') or file.filename.endswith('.xls')):
        try:
            wb = load_workbook(file)
            ws = wb.active
            
            imported = 0
            updated = 0
            skipped = 0
            imported_ids = set()
            
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row[0] is None or row[1] is None:
                    continue
                
                student_id = normalize_text(row[0])
                name = normalize_name(row[1])
                email = str(row[2]).strip() if len(row) > 2 and row[2] else None
                
                if not student_id or not name:
                    continue
                
                if student_id in imported_ids:
                    skipped += 1
                    continue
                
                existing = Student.query.filter_by(student_id=student_id).first()
                if not existing:
                    student = Student(student_id=student_id, name=name, email=email)
                    db.session.add(student)
                    imported += 1
                    imported_ids.add(student_id)
                else:
                    if existing.name != name or existing.email != email:
                        existing.name = name
                        existing.email = email
                        updated += 1
                    skipped += 1
            
            db.session.commit()
            msg = f'成功导入 {imported} 名学生'
            if updated > 0:
                msg += f'，更新 {updated} 名学生信息'
            if skipped > 0:
                msg += f'，跳过 {skipped} 条重复记录'
            flash(msg)
        except Exception as e:
            flash(f'导入失败: {str(e)}')
    else:
        flash('请上传Excel文件(.xlsx或.xls)')
    
    return redirect(url_for('teacher'))


@app.route('/create_assignment', methods=['POST'])
def create_assignment():
    title = request.form.get('title', '').strip()
    description = request.form.get('description', '').strip()
    deadline_date = request.form.get('deadline_date', '')
    deadline_time = request.form.get('deadline_time', '23:59')
    allow_late = request.form.get('allow_late') == 'on'
    late_grace_minutes = int(request.form.get('late_grace_minutes', 0))
    
    if not title:
        flash('请输入作业标题')
        return redirect(url_for('teacher'))
    
    deadline = None
    if deadline_date:
        deadline = parse_datetime(deadline_date, deadline_time)
    
    Assignment.query.update({Assignment.is_active: False})
    
    assignment = Assignment(
        title=title, 
        description=description, 
        deadline=deadline,
        allow_late=allow_late,
        late_grace_minutes=late_grace_minutes,
        is_active=True
    )
    db.session.add(assignment)
    
    students = Student.query.all()
    for student in students:
        submission = Submission(
            student_id=student.id,
            assignment_id=assignment.id,
            is_submitted=False
        )
        db.session.add(submission)
    
    db.session.commit()
    
    flash(f'作业 "{title}" 已创建并设为当前作业')
    return redirect(url_for('teacher'))


@app.route('/edit_assignment/<int:assignment_id>', methods=['POST'])
def edit_assignment(assignment_id):
    assignment = Assignment.query.get_or_404(assignment_id)
    
    assignment.title = request.form.get('title', assignment.title).strip()
    assignment.description = request.form.get('description', assignment.description).strip()
    
    deadline_date = request.form.get('deadline_date', '')
    deadline_time = request.form.get('deadline_time', '23:59')
    if deadline_date:
        deadline = parse_datetime(deadline_date, deadline_time)
        if deadline:
            assignment.deadline = deadline
    
    assignment.allow_late = request.form.get('allow_late') == 'on'
    assignment.late_grace_minutes = int(request.form.get('late_grace_minutes', 0))
    
    db.session.commit()
    flash('作业信息已更新')
    return redirect(url_for('teacher'))


@app.route('/switch_assignment/<int:assignment_id>')
def switch_assignment(assignment_id):
    Assignment.query.update({Assignment.is_active: False})
    assignment = Assignment.query.get_or_404(assignment_id)
    assignment.is_active = True
    db.session.commit()
    flash(f'已切换到作业: {assignment.title}')
    return redirect(url_for('teacher'))


@app.route('/rate_submission/<int:submission_id>', methods=['POST'])
def rate_submission(submission_id):
    submission = Submission.query.get_or_404(submission_id)
    rating = request.form.get('rating', type=int)
    feedback = request.form.get('feedback', '')
    
    if rating is not None and 1 <= rating <= 5:
        submission.rating = rating
    submission.feedback = feedback
    
    db.session.commit()
    flash('评分已保存')
    return redirect(url_for('teacher'))


def generate_zip_stream(files_info):
    temp_dir = tempfile.mkdtemp()
    try:
        zip_filename = f"homework_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip"
        zip_path = os.path.join(temp_dir, zip_filename)
        
        with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_STORED) as zipf:
            for file_path, arcname in files_info:
                if os.path.exists(file_path):
                    zipf.write(file_path, arcname=arcname)
        
        with open(zip_path, 'rb') as f:
            while True:
                chunk = f.read(65536)
                if not chunk:
                    break
                yield chunk
    finally:
        try:
            shutil.rmtree(temp_dir)
        except:
            pass


@app.route('/download_all/<int:assignment_id>')
def download_all(assignment_id):
    assignment = Assignment.query.get_or_404(assignment_id)
    submissions = Submission.query.filter_by(
        assignment_id=assignment_id,
        is_submitted=True
    ).all()
    
    if not submissions:
        flash('没有已提交的作业')
        return redirect(url_for('teacher'))
    
    files_info = []
    name_counter = {}
    
    for submission in submissions:
        if os.path.exists(submission.file_path):
            student = submission.student
            ext = os.path.splitext(submission.original_filename)[1]
            if not ext:
                ext = '.file'
            
            late_tag = '_迟交' if submission.is_late else ''
            rating_tag = f'_{submission.rating}星' if submission.rating else ''
            
            base_name = f"{student.name}_{student.student_id}{late_tag}{rating_tag}"
            if base_name in name_counter:
                name_counter[base_name] += 1
                arcname = f"{base_name}_{name_counter[base_name]}{ext}"
            else:
                name_counter[base_name] = 0
                arcname = f"{base_name}{ext}"
            
            files_info.append((submission.file_path, arcname))
    
    if not files_info:
        flash('作业文件不存在')
        return redirect(url_for('teacher'))
    
    safe_title = re.sub(r'[^\w\-_\u4e00-\u9fa5]', '_', assignment.title)
    download_name = f"{safe_title}_已提交作业_{len(files_info)}份.zip"
    
    return Response(
        generate_zip_stream(files_info),
        mimetype='application/zip',
        headers={
            'Content-Disposition': f'attachment; filename*=UTF-8\'\'{download_name}',
            'Cache-Control': 'no-cache, must-revalidate',
            'Expires': '0'
        }
    )


@app.route('/download_submission/<int:submission_id>')
def download_submission(submission_id):
    submission = Submission.query.get_or_404(submission_id)
    
    if not submission.file_path or not os.path.exists(submission.file_path):
        flash('文件不存在')
        return redirect(url_for('teacher'))
    
    ext = os.path.splitext(submission.original_filename)[1]
    download_name = f"{submission.student.name}_{submission.student.student_id}{ext}"
    
    return send_file(submission.file_path, as_attachment=True, download_name=download_name)


@app.route('/clear_students', methods=['POST'])
def clear_students():
    Submission.query.delete()
    Student.query.delete()
    db.session.commit()
    flash('已清空所有学生数据')
    return redirect(url_for('teacher'))


@app.route('/api/submission_status/<int:assignment_id>')
def submission_status(assignment_id):
    submissions = Submission.query.filter_by(
        assignment_id=assignment_id,
        is_submitted=True
    ).all()
    
    result = []
    for s in submissions:
        result.append({
            'student_id': s.student.student_id,
            'name': s.student.name,
            'submitted_at': s.submitted_at.strftime('%Y-%m-%d %H:%M:%S'),
            'is_late': s.is_late,
            'rating': s.rating
        })
    
    return jsonify(result)


@app.route('/api/notifications')
def get_notifications():
    notifications = []
    
    active_assignment = Assignment.query.filter_by(is_active=True).first()
    if active_assignment and active_assignment.deadline:
        remaining = get_remaining_time(active_assignment)
        if remaining:
            hours = int(remaining.total_seconds() // 3600)
            minutes = int((remaining.total_seconds() % 3600) // 60)
            
            if hours < 24:
                if hours < 1:
                    notifications.append({
                        'type': 'urgent',
                        'message': f'⚠️ 作业《{active_assignment.title}》即将在 {minutes} 分钟后截止！'
                    })
                else:
                    notifications.append({
                        'type': 'warning',
                        'message': f'⏰ 作业《{active_assignment.title}》还有 {hours} 小时 {minutes} 分钟截止'
                    })
    
    return jsonify(notifications)


with app.app_context():
    db.create_all()

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)
