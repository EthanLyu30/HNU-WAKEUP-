import os
import csv
import tempfile
import time
import subprocess
import sys
from datetime import datetime
from flask import Flask, request, render_template, send_file, flash, redirect, url_for
from werkzeug.utils import secure_filename

from hnu_timetable_converter import convert

app = Flask(__name__)
app.secret_key = 'dev-secret-key'  # 可按需修改

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = os.path.join(BASE_DIR, 'outputs')
os.makedirs(OUTPUT_DIR, exist_ok=True)

# 保留时长(小时)
RETENTION_HOURS = 24


def _cleanup_outputs():
    cutoff = time.time() - RETENTION_HOURS * 3600
    for name in os.listdir(OUTPUT_DIR):
        if not name.lower().endswith('.csv'):
            continue
        fp = os.path.join(OUTPUT_DIR, name)
        try:
            st = os.stat(fp)
        except OSError:
            continue
        if st.st_mtime < cutoff:
            try:
                os.remove(fp)
            except OSError:
                pass


@app.before_request
def _auto_clean():  # pragma: no cover - 简单轻量逻辑
    _cleanup_outputs()

ALLOWED_EXT = {'.xls', '.xlsx'}



def allowed_file(filename: str) -> bool:
    return os.path.splitext(filename)[1].lower() in ALLOWED_EXT


@app.route('/', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        file = request.files.get('file')
        header_scan_max = request.form.get('header_scan_max', type=int, default=15)
        week_offset = request.form.get('week_offset', type=int, default=1)
        skip_no_location = request.form.get('skip_no_location') == 'on'
        if not file or file.filename == '':
            flash('请选择文件')
            return redirect(url_for('index'))
        if not allowed_file(file.filename):
            flash('仅支持 .xls / .xlsx 文件')
            return redirect(url_for('index'))
        filename = secure_filename(file.filename)
        with tempfile.TemporaryDirectory() as td:
            in_path = os.path.join(td, filename)
            file.save(in_path)
            out_name = f"wakeup_schedule_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
            out_path = os.path.join(OUTPUT_DIR, out_name)
            try:
                convert(in_path, out_path, header_scan_max=header_scan_max, week_offset=week_offset, skip_no_location=skip_no_location)
            except Exception as e:  # noqa: BLE001
                flash(f'解析失败: {e}')
                return redirect(url_for('index'))
        preview_rows = []
        with open(out_path, 'r', encoding='utf-8') as f:
            reader = csv.reader(f)
            for idx, row in enumerate(reader):
                preview_rows.append(row)
                if idx >= 30:
                    break
        rel_path = os.path.relpath(out_path, BASE_DIR)
        return render_template(
            'index.html',
            preview=preview_rows,
            download_name=out_name,
            file_rel_path=rel_path,
            header_scan_max=header_scan_max,
            week_offset=week_offset,
            skip_no_location=skip_no_location,
            retention_hours=RETENTION_HOURS)
    # GET 请求
    return render_template('index.html', preview=None, download_name=None, file_rel_path=None, header_scan_max=15, week_offset=1, skip_no_location=False, retention_hours=RETENTION_HOURS)


@app.route('/download/<filename>')
def download(filename: str):
    safe_name = secure_filename(filename)
    target = os.path.join(OUTPUT_DIR, safe_name)
    if not os.path.exists(target):
        flash('文件不存在或已被清理')
        return redirect(url_for('index'))
    return send_file(target, as_attachment=True, download_name=safe_name, mimetype='text/csv')


@app.route('/open-folder/<filename>')
def open_folder(filename: str):
    safe_name = secure_filename(filename)
    target = os.path.join(OUTPUT_DIR, safe_name)
    if not os.path.exists(target):
        flash('文件不存在或已被清理')
        return redirect(url_for('index'))
    # Windows: 使用 explorer 选中文件
    try:
        if os.name == 'nt':
            subprocess.Popen(['explorer', '/select,', target])  # noqa: PLW1510
        else:  # mac / linux 打开目录
            subprocess.Popen(['open' if sys.platform == 'darwin' else 'xdg-open', OUTPUT_DIR])
    except Exception:  # noqa: BLE001
        flash('尝试打开文件夹失败，请手动前往 outputs 目录')
    return redirect(url_for('index'))


if __name__ == '__main__':
    app.run(host='127.0.0.1', port=5000, debug=True)
