"""
app.py — School Activity Document Generator
Flask web app: teachers fill one form, download all documents as ZIP.
"""

import os
from datetime import datetime
from flask import Flask, render_template, request, send_file
import io

from fill_docs import generate_all_docs

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024


@app.route('/')
def index():
    today = datetime.today().strftime('%Y-%m-%d')
    return render_template('form.html', today=today)


@app.route('/generate', methods=['POST'])
def generate():
    form = request.form

    notice_type = form.get('notice_type', '1')

    if notice_type == '1':
        # Template 1 (single column): shared time/location, one or more dates
        t4_time = form.get('t4_time', '').strip()
        t4_location = form.get('t4_location', '').strip()
        t4_arrive = form.get('t4_arrive', '').strip()
        t4_leave = form.get('t4_leave', '').strip()
        sessions = [
            {'date': d.strip(), 'time': t4_time, 'location': t4_location,
             'arrive_time': t4_arrive, 'leave_time': t4_leave}
            for d in form.getlist('t4_date') if d.strip()
        ]
    else:
        # Template 2 (dual column): two independent activity columns
        t2_arrive = form.get('t2_arrive', '').strip()
        t2_leave = form.get('t2_leave', '').strip()
        sessions = []
        for prefix in ('sA', 'sB'):
            date = form.get(f'{prefix}_date', '').strip()
            if date:
                sessions.append({
                    'date': date,
                    'time': form.get(f'{prefix}_time', '').strip(),
                    'location': form.get(f'{prefix}_location', '').strip(),
                    'activity_name': form.get(f'{prefix}_name', '').strip(),
                    'arrive_time': t2_arrive,
                    'leave_time': t2_leave,
                })

    # Parse student table (arrays from JS table inputs)
    classes = form.getlist('student_class')
    ids = form.getlist('student_id')
    names = form.getlist('student_name')
    students = [
        {'class_name': c.strip(), 'student_id': i.strip(), 'name': n.strip()}
        for c, i, n in zip(classes, ids, names)
        if n.strip()
    ]

    data = {
        'activity_name': form.get('activity_name', '').strip(),
        'notice_num': form.get('notice_num', '').strip(),
        'issue_date': form.get('issue_date', '').strip(),
        'teacher': form.get('teacher', '').strip(),
        'tutor_type': form.get('tutor_type', 'school'),
        'org_name': form.get('org_name', '').strip(),
        'contact_tel': form.get('contact_tel', '2342-2954').strip(),
        'body_text': form.get('body_text', '').strip(),
        'notice_type': notice_type,
        'sessions': sessions,
        'students': students,
        'dept': form.get('dept', '電腦科').strip(),
        'fad8_category': form.get('fad8_category', '1'),
        'fad8_achievement': form.get('fad8_achievement', '積極參與/表現投入').strip(),
    }

    zip_bytes = generate_all_docs(data)

    activity_safe = data['activity_name'][:20].replace(' ', '_') if data['activity_name'] else 'activity'
    filename = f'{activity_safe}_文件.zip'

    return send_file(
        io.BytesIO(zip_bytes),
        mimetype='application/zip',
        as_attachment=True,
        download_name=filename,
    )


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5001))
    app.run(debug=False, host='0.0.0.0', port=port)
