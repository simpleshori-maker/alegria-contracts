#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Alegría Real Estate — Генератор договоров
Запустите: python3 app.py
Откроется браузер на http://localhost:5001
"""

import os
import tempfile
import threading
import webbrowser
from datetime import datetime
from functools import wraps

from docx import Document
from flask import Flask, render_template, request, send_file, session, redirect, url_for

app = Flask(__name__)
app.secret_key = os.environ.get('SECRET_KEY', 'alegria-secret-2024')

ACCESS_PASSWORD = os.environ.get('ACCESS_PASSWORD', 'alegria2024')

def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if not session.get('logged_in'):
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return decorated

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_PATH = os.path.join(BASE_DIR, 'Договор_ШАБЛОН.docx')

SERVICES = {
    'digital_nomad':        'ВНЖ цифрового кочевника',
    'no_lucrative':         'ВНЖ без права на работу (no lucrativa)',
    'student':              'Студенческое разрешение',
    'employee':             'ВНЖ высококвалифицированного сотрудника',
    'investor':             'ВНЖ инвестора (Golden Visa)',
    'family':               'Воссоединение семьи',
    'european':             'ВНЖ членов семьи европейцев',
    'notary_realty':        'Юридическое сопровождение недвижимости',
    'notary_gift':          'Дарения',
    'notary_will':          'Завещания',
    'notary_power':         'Доверенности',
    'document_recognition': 'Омологация документов',
    'car_customs':          'Растаможка авто',
    'school':               'Подбор школ',
    'insurance':            'Страховки',
}

MONTHS_ES = {
    1: 'enero', 2: 'febrero', 3: 'marzo', 4: 'abril',
    5: 'mayo', 6: 'junio', 7: 'julio', 8: 'agosto',
    9: 'septiembre', 10: 'octubre', 11: 'noviembre', 12: 'diciembre',
}

MONTHS_RU = {
    1: 'января', 2: 'февраля', 3: 'марта', 4: 'апреля',
    5: 'мая', 6: 'июня', 7: 'июля', 8: 'августа',
    9: 'сентября', 10: 'октября', 11: 'ноября', 12: 'декабря',
}

LOCATION_RU = {
    'Alicante': 'Аликанте',
    'Valencia': 'Валенсия',
    'Madrid':   'Мадрид',
}


def fill_contract(data: dict) -> tuple[str, str]:
    doc = Document(TEMPLATE_PATH)
    t   = doc.tables[0]  # основная таблица договора

    last_name    = data['last_name'].strip()
    first_name   = data['first_name'].strip()
    passport     = data['passport'].strip()
    service_type = data['service_type']
    applicants   = str(data['applicants'])
    price        = str(data['price'])
    phone        = data.get('phone', '').strip()
    email        = data.get('email', '').strip()
    location     = data.get('location', 'Alicante')

    date_str = data.get('contract_date', datetime.now().strftime('%Y-%m-%d'))
    date_obj = datetime.strptime(date_str, '%Y-%m-%d')
    day      = date_obj.day
    month    = date_obj.month
    year     = date_obj.year

    service_name = SERVICES.get(service_type, service_type)
    location_ru  = LOCATION_RU.get(location, location)

    # ── Строка 1: Дата ───────────────────────────────────────────────
    # Испанская: runs [0]='Alicante a ' [1]='__' [2]=' de ________ 2024'
    row1_es = t.rows[1].cells[0].paragraphs[0].runs
    row1_es[0].text = f'{location} a {day} de {MONTHS_ES[month]} {year}'
    row1_es[1].text = ''
    row1_es[2].text = ''

    # Русская: текст разбит на много runs — ставим всё в первый, остальные чистим
    row1_ru_runs = t.rows[1].cells[1].paragraphs[0].runs
    row1_ru_runs[0].text = f'{location_ru}, {day} {MONTHS_RU[month]} {year} г.'
    for run in row1_ru_runs[1:]:
        run.text = ''

    # ── Строка 2: Имя и паспорт ──────────────────────────────────────
    # Испанская: run[2]='...Sr. ________' run[3]=' con n' run[4]='ú' run[5]='mero de pasaporte ___'
    row2_es = t.rows[2].cells[0].paragraphs[0].runs
    row2_es[2].text = f' y por otro, el Cliente Sr. {last_name} {first_name}'
    row2_es[3].text = f' con número de pasaporte {passport}'
    row2_es[4].text = ''
    row2_es[5].text = ''

    # Русская: run[9]=' ___ ' run[10]='с номером паспорта ' run[11]='______'
    row2_ru = t.rows[2].cells[1].paragraphs[0].runs
    row2_ru[9].text  = f' {last_name} {first_name} '
    row2_ru[11].text = passport

    # ── Строка 4: Тип услуги ─────────────────────────────────────────
    # Испанская: run[0]='Tipo de residencia' run[1]=':'
    t.rows[4].cells[0].paragraphs[0].runs[1].text = f': {service_name}'

    # Русская: run[0]='Тип внж' run[1]=':'
    t.rows[4].cells[1].paragraphs[0].runs[1].text = f': {service_name}'

    # ── Строка 5: Количество заявителей ──────────────────────────────
    # Испанская: run[2]='nculos familiares:'
    t.rows[5].cells[0].paragraphs[0].runs[2].text = f'nculos familiares: {applicants}'

    # Русская: run[1]=':'
    t.rows[5].cells[1].paragraphs[0].runs[1].text = f': {applicants}'

    # ── Строка 6: Стоимость ───────────────────────────────────────────
    # Испанская: run[0]='Precio:'
    t.rows[6].cells[0].paragraphs[0].runs[0].text = f'Precio: {price} €'

    # Русская: run[2]=' '
    t.rows[6].cells[1].paragraphs[0].runs[2].text = f' {price} €'

    # ── Строка 7: Форма оплаты ────────────────────────────────────────
    # Испанская para[1]: run[0]='_______ '
    t.rows[7].cells[0].paragraphs[1].runs[0].text = f'{price} '

    # Русская para[1]: run[0]='________ '
    t.rows[7].cells[1].paragraphs[1].runs[0].text = f'{price} '

    # ── Строка 13: Контакты ───────────────────────────────────────────
    # Испанская: para[1] = Teléfono: run[2]='fono: '  para[2] = Email: run[0]='Email:'
    t.rows[13].cells[0].paragraphs[1].runs[2].text = f'fono: {phone}'
    t.rows[13].cells[0].paragraphs[2].runs[0].text = f'Email: {email}'
    for run in t.rows[13].cells[0].paragraphs[2].runs[1:]:
        run.text = ''

    # Русская: para[1] run[1]=': '  para[2] run[1]=': '
    t.rows[13].cells[1].paragraphs[1].runs[1].text = f': {phone}'
    t.rows[13].cells[1].paragraphs[2].runs[1].text = f': {email}'

    output_dir = tempfile.mkdtemp()
    filename   = f'Договор_{last_name}_{first_name}.docx'
    filepath   = os.path.join(output_dir, filename)
    doc.save(filepath)

    return filepath, filename


@app.route('/login', methods=['GET', 'POST'])
def login():
    error = None
    if request.method == 'POST':
        if request.form.get('password') == ACCESS_PASSWORD:
            session['logged_in'] = True
            return redirect(url_for('index'))
        error = 'Неверный пароль'
    return render_template('login.html', error=error)

@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))

@app.route('/')
@login_required
def index():
    return render_template('index.html')


@app.route('/generate', methods=['POST'])
@login_required
def generate():
    try:
        data = {
            'last_name':     request.form['last_name'],
            'first_name':    request.form['first_name'],
            'passport':      request.form['passport'],
            'service_type':  request.form['service_type'],
            'applicants':    int(request.form['applicants']),
            'price':         request.form['price'],
            'phone':         request.form.get('phone', ''),
            'email':         request.form.get('email', ''),
            'location':      request.form.get('location', 'Alicante'),
            'contract_date': request.form.get('contract_date', datetime.now().strftime('%Y-%m-%d')),
        }

        filepath, filename = fill_contract(data)

        return send_file(
            filepath,
            as_attachment=True,
            download_name=filename,
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        )

    except Exception as e:
        import traceback
        error_details = traceback.format_exc()
        return (
            f'<div style="font-family:sans-serif;padding:40px;color:red;">'
            f'<h2>Ошибка: {e}</h2>'
            f'<pre style="font-size:12px;color:#666">{error_details}</pre>'
            f'<a href="/" style="color:#2563eb">← Назад</a></div>',
            500,
        )


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5001))
    app.run(debug=False, host='0.0.0.0', port=port)
