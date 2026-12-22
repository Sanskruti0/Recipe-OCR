from flask import Flask, request, jsonify, render_template
import os
from werkzeug.utils import secure_filename
import cv2
import pytesseract
import openpyxl
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

app = Flask(__name__)

# Path to the Excel file
excel_file = 'recipes.xlsx'

UPLOAD_FOLDER = 'uploads'
ALLOWED_EXTENSIONS = {'.png', '.jpg', '.jpeg', '.webp', '.bmp', '.tif', '.tiff'}
app.config['MAX_CONTENT_LENGTH'] = 5 * 1024 * 1024  # reject uploads over 5 MB
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

# Set TESSERACT_CMD if Tesseract is not on PATH
windows_tesseract = r'C:/Program Files/Tesseract-OCR/tesseract.exe'
if os.environ.get('TESSERACT_CMD'):
    pytesseract.pytesseract.tesseract_cmd = os.environ['TESSERACT_CMD']
elif os.path.exists(windows_tesseract):
    pytesseract.pytesseract.tesseract_cmd = windows_tesseract

# create the Excel file with its header if it is missing
def ensure_excel():
    if not os.path.exists(excel_file):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Recipes"
        ws.append(['Recipe'])
        wb.save(excel_file)

# save recipe to Excel
def save_recipe_to_excel(recipe, row=None):
    ensure_excel()
    wb = openpyxl.load_workbook(excel_file)
    ws = wb.active
    target = ws.max_row + 1 if row is None else row + 2
    cell = ws.cell(row=target, column=1, value=recipe)
    cell.data_type = 's'  # store as text, never as a formula
    wb.save(excel_file)

def recipe_count():
    ensure_excel()
    return openpyxl.load_workbook(excel_file).active.max_row - 1

@app.errorhandler(413)
def file_too_large(error):
    return jsonify({'error': 'Image must be under 5 MB'}), 413


# Home page
@app.route('/')
def home():
    return render_template('home.html')

# Recipe archive page
@app.route('/recipes')
def recipes():
    return render_template('recipes.html')

# Get recipes from Excel
@app.route('/get_recipes')
def get_recipes():
    recipes = []
    if os.path.exists(excel_file):
        wb = openpyxl.load_workbook(excel_file)
        ws = wb.active
        for row in ws.iter_rows(min_row=2, values_only=True):
            recipes.append({'recipe': row[0]})
    return jsonify(recipes)

# Upload page
@app.route('/upload')
def upload():
    return render_template('upload.html')

# Upload and process recipe image
@app.route('/upload', methods=['POST'])
def upload_recipe():
    if 'recipe-image' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400

    file = request.files['recipe-image']
    filename = secure_filename(file.filename or '')
    if os.path.splitext(filename)[1].lower() not in ALLOWED_EXTENSIONS:
        return jsonify({'error': 'Please upload an image file'}), 400
    filepath = os.path.join(UPLOAD_FOLDER, filename)
    file.save(filepath)

    # Perform OCR
    image = cv2.imread(filepath)
    if image is None:
        return jsonify({'error': 'Could not read that image'}), 400
    text = pytesseract.image_to_string(cv2.cvtColor(image, cv2.COLOR_BGR2RGB))

    return jsonify({'recipe': text})

# Save edited recipe
@app.route('/save_recipe', methods=['POST'])
def save_edited_recipe():
    data = request.get_json(silent=True)
    if not isinstance(data, dict) or not isinstance(data.get('recipe'), str):
        return jsonify({'error': 'Recipe text is required'}), 400
    recipe = ILLEGAL_CHARACTERS_RE.sub('', data['recipe']).strip()
    if not recipe:
        return jsonify({'error': 'Recipe text is required'}), 400
    row = data.get('row')
    if row is not None and (type(row) is not int or not 0 <= row < recipe_count()):
        return jsonify({'error': 'No recipe at that row number'}), 400
    save_recipe_to_excel(recipe, row)
    return jsonify({'status': 'success'})


if __name__ == '__main__':
    ensure_excel()
    app.run(debug=os.environ.get('FLASK_DEBUG') == '1')
