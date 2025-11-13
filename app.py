from flask import Flask, request, jsonify, render_template
import os
from werkzeug.utils import secure_filename
import cv2
import pytesseract
import openpyxl

app = Flask(__name__)

# Path to the Excel file
excel_file = 'recipes.xlsx'

# save recipe to Excel
def save_recipe_to_excel(recipe, row=None):
    if not os.path.exists(excel_file):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Recipes"
        ws.append(['Recipe'])
        wb.save(excel_file)
    wb = openpyxl.load_workbook(excel_file)
    ws = wb.active
    if row is not None and row < ws.max_row:
        ws.cell(row=row+2, column=1, value=recipe)  
    else:
        ws.append([recipe])
    wb.save(excel_file)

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
    filename = secure_filename(file.filename)
    filepath = os.path.join('uploads', filename)
    file.save(filepath)

    # Perform OCR
    image = cv2.imread(filepath)
    pytesseract.pytesseract.tesseract_cmd = r'C:/Program Files/Tesseract-OCR/tesseract.exe'
    text = pytesseract.image_to_string(image)

    return jsonify({'recipe': text})

# Save edited recipe
@app.route('/save_recipe', methods=['POST'])
def save_edited_recipe():
    data = request.get_json()
    recipe = data.get('recipe')
    row = data.get('row', None)
    if row is not None:
        row = int(row)
    save_recipe_to_excel(recipe, row)
    return jsonify({'status': 'success'})



if __name__ == '__main__':
    if not os.path.exists('uploads'):
        os.makedirs('uploads')
    if not os.path.exists(excel_file):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Recipes"
        ws.append(['Recipe'])
        wb.save(excel_file)
    app.run(debug=True)
