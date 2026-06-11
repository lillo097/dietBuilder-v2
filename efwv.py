from flask import Flask, render_template, request, jsonify, send_file, session
from flask_cors import CORS
import os
import tempfile
import pandas as pd
import numpy as np
from werkzeug.utils import secure_filename
from datetime import datetime
import traceback
from pulp import *

app = Flask(__name__)
CORS(app)
app.secret_key = 'diet_builder_secret_key_dev'
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024
app.config['UPLOAD_FOLDER'] = tempfile.gettempdir()
app.config['OUTPUT_FOLDER'] = os.path.join(tempfile.gettempdir(), 'diet_builder_outputs')
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs(app.config['OUTPUT_FOLDER'], exist_ok=True)


def process_food_data(file_path_DB, file_path_diet, sheet_name_1, sheet_name_2):
    sheet_1 = pd.read_excel(file_path_DB, sheet_name=sheet_name_1)
    sheet_2 = pd.read_excel(file_path_diet, sheet_name=sheet_name_2)

    sheet_1_to_dict = sheet_1.to_dict(orient='records')
    daily_intake_list = sheet_2["Unnamed: 1"].dropna().tolist()
    min_q = sheet_2["Unnamed: 2"].dropna().tolist()[1:]
    max_q = sheet_2["Unnamed: 3"].dropna().tolist()[1:]

    DB_alimenti = {}
    for elemento in sheet_1_to_dict:
        alimento = elemento['Alimento']
        DB_alimenti[alimento] = {
            "proteine": elemento['Proteine'],
            "carboidrati": elemento['Carboidrati'],
            "grassi": elemento['Grassi'],
            "calorie": elemento['Calorie']
        }

    dizionario_alimenti_min = {}
    dizionario_alimenti_max = {}
    for alimento, minimo, massimo in zip(daily_intake_list, min_q, max_q):
        if alimento not in dizionario_alimenti_min and alimento not in dizionario_alimenti_max:
            dizionario_alimenti_min[alimento] = minimo / 100
            dizionario_alimenti_max[alimento] = massimo / 100
        else:
            dizionario_alimenti_min[alimento] += minimo / 100
            dizionario_alimenti_max[alimento] += massimo / 100

    final_daily_dict = {}
    for alimento in daily_intake_list:
        final_daily_dict[alimento] = DB_alimenti[alimento]

    sorted_alimenti_min = dict(sorted(dizionario_alimenti_min.items()))
    sorted_alimenti_max = dict(sorted(dizionario_alimenti_max.items()))
    return sorted_alimenti_min, sorted_alimenti_max, final_daily_dict, dizionario_alimenti_min, dizionario_alimenti_max


def pianificazione_pasti(alimenti, P_min, P_max, F_min, F_max, C_min, C_max, cal_min, cal_max,
                         peso_min_alimenti, peso_max_alimenti, sorted_alimenti_min, sorted_alimenti_max):
    problema = LpProblem("PianificazionePasti", LpMaximize)
    alimenti_vars = LpVariable.dicts("", alimenti, lowBound=0, cat='Continuous')

    proteine_tot = lpSum([alimenti[i]['proteine'] * alimenti_vars[i] for i in alimenti])
    grassi_tot = lpSum([alimenti[i]['grassi'] * alimenti_vars[i] for i in alimenti])
    carboidrati_tot = lpSum([alimenti[i]['carboidrati'] * alimenti_vars[i] for i in alimenti])
    calorie_tot = lpSum([alimenti[i]['calorie'] * alimenti_vars[i] for i in alimenti])

    problema += proteine_tot
    problema += proteine_tot >= P_min, "Proteine_min"
    problema += proteine_tot <= P_max, "Proteine_max"
    problema += grassi_tot >= F_min, "Grassi_min"
    problema += grassi_tot <= F_max, "Grassi_max"
    problema += carboidrati_tot >= C_min, "Carboidrati_min"
    problema += carboidrati_tot <= C_max, "Carboidrati_max"
    problema += calorie_tot >= cal_min, "Calorie_min"
    problema += calorie_tot <= cal_max, "Calorie_max"

    for alimento in alimenti:
        problema += alimenti_vars[alimento] >= peso_min_alimenti[alimento], f"Peso_min_{alimento}"
        problema += alimenti_vars[alimento] <= peso_max_alimenti[alimento], f"Peso_max_{alimento}"

    problema.solve()

    nomi_variabili = []
    valori_variabili = []
    for var in problema.variables():
        nomi_variabili.append(var.name.lstrip("_").replace("_", " "))
        valori_variabili.append(round(var.varValue * 100, 1))

    lista_combinata_ordinata = sorted(zip(nomi_variabili, valori_variabili))
    lista1_ordinata, lista2_ordinata = zip(*lista_combinata_ordinata)

    df_al = pd.DataFrame({
        'Alimento': lista1_ordinata,
        'Valore (g)': lista2_ordinata,
        'Range_min': list(np.array(list(sorted_alimenti_min.values())) * 100),
        'Range_max': list(np.array(list(sorted_alimenti_max.values())) * 100)
    })
    return df_al, proteine_tot, grassi_tot, carboidrati_tot, calorie_tot, problema


def check_range(row):
    return '<-' if not (row['Range_min'] <= row['Valore (g)'] <= row['Range_max']) else ''


def create_excel(day, df_al, cal, proteine_tot, grassi_tot, carboidrati_tot, calorie_tot, file_path):
    final_path = file_path + str(cal) + ".xlsx"
    days_of_week = ["Lunedi", "Martedi", "Mercoledi", "Giovedi", "Venerdi", "Sabato", "Domenica"]

    if not os.path.exists(final_path):
        with pd.ExcelWriter(final_path, engine='openpyxl') as writer:
            for day_name in days_of_week:
                pd.DataFrame().to_excel(writer, sheet_name=day_name)

    with pd.ExcelWriter(final_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
        try:
            df_al = df_al.copy()
            drop_cols = [c for c in ["Range_min", "Range_max", " Violed", "Violed"] if c in df_al.columns]
            if drop_cols:
                df_al.drop(drop_cols, axis=1, inplace=True)
        except Exception:
            pass

        df_al.to_excel(writer, sheet_name=day, index=False)
        workbook = writer.book
        worksheet = workbook[day]
        num_rows = df_al.shape[0]
        worksheet.cell(row=num_rows + 3, column=1).value = "Apporto proteico totale:"
        worksheet.cell(row=num_rows + 3, column=2).value = f"{round(value(proteine_tot), 1)} g"
        worksheet.cell(row=num_rows + 4, column=1).value = "Apporto di grassi totale:"
        worksheet.cell(row=num_rows + 4, column=2).value = f"{round(value(grassi_tot), 1)} g"
        worksheet.cell(row=num_rows + 5, column=1).value = "Apporto di carboidrati totale:"
        worksheet.cell(row=num_rows + 5, column=2).value = f"{round(value(carboidrati_tot), 1)} g"
        worksheet.cell(row=num_rows + 6, column=1).value = "Apporto di calorie totale:"
        worksheet.cell(row=num_rows + 6, column=2).value = f"{round(value(calorie_tot), 1)} kcal"

    return final_path


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/process_diet', methods=['POST'])
def process_diet():
    try:
        if 'food_db' not in request.files or 'diet_calculator' not in request.files:
            return jsonify({'error': 'Entrambi i file sono richiesti (food_DB e diet_calculator)'}), 400

        food_db_file = request.files['food_db']
        diet_calculator_file = request.files['diet_calculator']
        if food_db_file.filename == '' or diet_calculator_file.filename == '':
            return jsonify({'error': 'Nessun file selezionato'}), 400

        if not (food_db_file.filename.endswith('.xlsx') or food_db_file.filename.endswith('.xls')):
            return jsonify({'error': 'Il file food_DB deve essere in formato Excel (.xlsx o .xls)'}), 400
        if not (diet_calculator_file.filename.endswith('.xlsx') or diet_calculator_file.filename.endswith('.xls')):
            return jsonify({'error': 'Il file diet_calculator deve essere in formato Excel (.xlsx o .xls)'}), 400

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        user_name = request.form.get('name', 'user').replace(' ', '_')
        food_db_path = os.path.join(app.config['UPLOAD_FOLDER'], secure_filename(f"food_db_{user_name}_{timestamp}{os.path.splitext(food_db_file.filename)[1]}"))
        diet_calculator_path = os.path.join(app.config['UPLOAD_FOLDER'], secure_filename(f"diet_calc_{user_name}_{timestamp}{os.path.splitext(diet_calculator_file.filename)[1]}"))
        food_db_file.save(food_db_path)
        diet_calculator_file.save(diet_calculator_path)

        name = request.form.get('name', 'User')
        day = request.form.get('day', 'Lunedi')
        DB = request.form.get('DB', 'food_DB')
        save_xlsx = str(request.form.get('save_xlsx', 'True')).lower() == 'true'
        P_min = int(request.form.get('P_min', '200'))
        P_max = int(request.form.get('P_max', '230'))
        F_min = int(request.form.get('F_min', '0'))
        F_max = int(request.form.get('F_max', '54'))
        C_min = int(request.form.get('C_min', '0'))
        C_max = int(request.form.get('C_max', '1000'))
        cal_min = int(request.form.get('cal_min', '2000'))
        cal_max = int(request.form.get('cal_max', '2000'))

        sorted_alimenti_min, sorted_alimenti_max, final_daily_dict, dizionario_alimenti_min, dizionario_alimenti_max = process_food_data(
            food_db_path, diet_calculator_path, DB, day
        )

        alimenti = final_daily_dict
        peso_min_alimenti = dizionario_alimenti_min
        peso_max_alimenti = dizionario_alimenti_max

        df_al, proteine_tot, grassi_tot, carboidrati_tot, calorie_tot, problema = pianificazione_pasti(
            alimenti, P_min, P_max, F_min, F_max, C_min, C_max,
            cal_min, cal_max, peso_min_alimenti, peso_max_alimenti,
            sorted_alimenti_min, sorted_alimenti_max
        )

        df_al['Violed'] = df_al.apply(check_range, axis=1)
        proteine_tot_val = value(proteine_tot)
        grassi_tot_val = value(grassi_tot)
        carboidrati_tot_val = value(carboidrati_tot)
        calorie_tot_val = value(calorie_tot)

        output_path = None
        sheet_data = {}
        if save_xlsx:
            base_output = os.path.join(app.config['OUTPUT_FOLDER'], f"diet_plan_{name}_{timestamp}_")
            output_path = create_excel(day, df_al, cal_max, proteine_tot_val, grassi_tot_val, carboidrati_tot_val, calorie_tot_val, base_output)
            if os.path.exists(output_path):
                xls = pd.ExcelFile(output_path)
                for sheet_name in xls.sheet_names:
                    df_sheet = pd.read_excel(xls, sheet_name=sheet_name).fillna('')
                    if not df_sheet.empty:
                        sheet_data[sheet_name] = df_sheet.to_dict('records')
                session['last_output_path'] = output_path
                session['last_output_filename'] = os.path.basename(output_path)

        status = LpStatus[problema.status] if problema.status in LpStatus else 'Completato'
        violated_count = int((df_al['Violed'].astype(str).str.strip() != '').sum())

        return jsonify({
            'success': True,
            'totals': {
                'proteins': round(float(proteine_tot_val), 1),
                'fats': round(float(grassi_tot_val), 1),
                'carbs': round(float(carboidrati_tot_val), 1),
                'calories': round(float(calorie_tot_val), 1),
                'status': status,
                'violated_count': violated_count
            },
            'data': df_al.to_dict('records'),
            'columns': df_al.columns.tolist(),
            'ranges': {
                'protein': f"{P_min} - {P_max} g",
                'fat': f"{F_min} - {F_max} g",
                'carbs': f"{C_min} - {C_max} g",
                'calories': f"{cal_min} - {cal_max} kcal"
            },
            'excel_data': sheet_data,
            'excel_path': output_path,
            'message': f'Piano dietetico generato con successo per {name} ({day})'
        })
    except ValueError as ve:
        return jsonify({'error': f'Errore nei parametri: {str(ve)}'}), 400
    except Exception as e:
        return jsonify({'error': f"Errore durante l'elaborazione: {str(e)}", 'trace': traceback.format_exc()}), 500


@app.route('/download_excel')
def download_excel():
    try:
        output_path = session.get('last_output_path')
        filename = session.get('last_output_filename', 'diet_plan.xlsx')
        if output_path and os.path.exists(output_path):
            return send_file(output_path, as_attachment=True, download_name=filename,
                             mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
        return jsonify({'error': 'File non trovato. Genera prima una dieta.'}), 404
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/status', methods=['GET'])
def api_status():
    return jsonify({
        'status': 'online',
        'timestamp': datetime.now().isoformat(),
        'upload_folder': app.config['UPLOAD_FOLDER'],
        'output_folder': app.config['OUTPUT_FOLDER'],
        'inline_logic': True
    })


if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5001)