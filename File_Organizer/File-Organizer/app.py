from flask import Flask, render_template, request, redirect, url_for, flash, send_file
import os
import shutil
from collections import Counter
import matplotlib
matplotlib.use('Agg')  # Set non-interactive backend for Flask
import matplotlib.pyplot as plt
import nltk
from nltk.corpus import stopwords
import string
import comtypes.client
import pythoncom
from docx import Document  # Import Document for translation functionality

app = Flask(__name__)
app.secret_key = "supersecretkey"  # For flash messages

# Ensure the necessary NLTK stopwords corpus is downloaded
nltk.download('stopwords')

# Dictionary to map file extensions to folder names
FILE_CATEGORIES = {
    'Images': ['.jpg', '.jpeg', '.png', '.gif', '.bmp'],
    'Videos': ['.mp4', '.mkv', '.flv', '.avi', '.mov'],
    'Documents': ['.pdf', '.doc', '.docx', '.txt', '.ppt', '.pptx', '.xls', '.xlsx'],
    'Music': ['.mp3', '.wav', '.aac'],
    'Archives': ['.zip', '.rar', '.tar', '.gz'],
    'Programs': ['.py', '.java', '.cpp', '.js', '.html', '.css'],
    'Others': []  # Files that don't fit into other categories
}

# Create folders for each category in the specified directory
def create_category_folders(directory):
    for category in FILE_CATEGORIES:
        category_folder = os.path.join(directory, category)
        if not os.path.exists(category_folder):
            os.makedirs(category_folder)

# Organize files by moving them into categorized folders based on their file type
def organize_files(directory):
    for filename in os.listdir(directory):
        file_path = os.path.join(directory, filename)
        if os.path.isdir(file_path):  # Skip directories
            continue
        _, file_extension = os.path.splitext(filename)
        moved = False
        for category, extensions in FILE_CATEGORIES.items():
            if file_extension.lower() in extensions:
                shutil.move(file_path, os.path.join(directory, category, filename))
                moved = True
                break
        if not moved:  # Move to 'Others' if the file doesn't match any category
            shutil.move(file_path, os.path.join(directory, 'Others', filename))

# Count the total number of files in the directory (including subdirectories)
def count_files(directory):
    total_files = 0
    for root, dirs, files in os.walk(directory):
        total_files += len(files)
    return total_files

def count_file_content(file):
    # Read the file content
    file.seek(0)  # Ensure the file pointer is at the start
    lines = file.readlines()

    num_lines = len(lines)
    num_words = 0
    num_letters = 0

    for line in lines:
        # Decode if the file is in bytes
        words = line.decode('utf-8').split() if isinstance(line, bytes) else line.split()
        num_words += len(words)
        num_letters += sum(len(word) for word in words)

    return num_lines, num_words, num_letters

# Analyze word usage in a text file and generate a bar graph (excluding stopwords)
def word_usage_analysis(file):
    try:
        # Read the file content
        text = file.read().decode('utf-8')

        # Remove punctuation and convert the text to lowercase
        text = text.translate(str.maketrans('', '', string.punctuation)).lower()

        # Split the text into words
        words = text.split()

        # Remove stopwords
        stop_words = set(stopwords.words('english'))
        filtered_words = [word for word in words if word not in stop_words]

        # Count the frequency of each word
        word_count = Counter(filtered_words)

        # Get the 10 most common words
        most_common_words = word_count.most_common(10)
        words, counts = zip(*most_common_words)

        # Create a bar graph
        plt.clf()  # Clear previous figures
        plt.bar(words, counts)
        plt.xlabel('Words')
        plt.ylabel('Frequency')
        plt.title('Top 10 Word Usage (Without Stop Words)')
        plt.xticks(rotation=45)
        plt.tight_layout()

        # Save the plot as an image
        graph_path = os.path.join(app.root_path, 'static', 'word_usage.png')
        plt.savefig(graph_path)
        plt.close()

        return graph_path

    except Exception as e:
        flash(f"Error processing file: {str(e)}", 'error')
        return None

# Function to convert Word file to PDF
def convert_word_to_pdf(word_file_path, output_pdf_path):
    try:
        pythoncom.CoInitialize()  # Initialize COM library
        wdFormatPDF = 17  # Format code for PDF in Word
        word = comtypes.client.CreateObject('Word.Application')
        word.Visible = False  # Hide Word application window
        doc = word.Documents.Open(word_file_path)
        doc.SaveAs(output_pdf_path, FileFormat=wdFormatPDF)
        doc.Close()
        word.Quit()
    finally:
        pythoncom.CoUninitialize()  # Uninitialize COM library

# Flask Routes
@app.route('/')
def index():
    return render_template('index.html')

@app.route('/organize', methods=['POST'])
def organize():
    directory = request.form.get('directory')
    if os.path.isdir(directory):
        create_category_folders(directory)
        organize_files(directory)
        flash("Files have been organized successfully!", 'success')
    else:
        flash("Invalid directory!", 'error')
    return redirect(url_for('index'))

@app.route('/count_files', methods=['POST'])
def count():
    directory = request.form.get('directory')
    if os.path.isdir(directory):
        total_files = count_files(directory)
        flash(f"Total files in the directory: {total_files}", 'success')
    else:
        flash("Invalid directory!", 'error')
    return redirect(url_for('index'))

@app.route('/count', methods=['POST'])
def count_content():
    if 'file' not in request.files:
        flash("No file part", 'error')
        return redirect(url_for('index'))

    file = request.files['file']
    if file.filename == '':
        flash("No selected file", 'error')
        return redirect(url_for('index'))
    
    num_lines, num_words, num_letters = count_file_content(file)

    flash(f'Lines: {num_lines}, Words: {num_words}, Letters: {num_letters}', 'success')
    return redirect(url_for('index'))

@app.route('/word_usage', methods=['POST'])
def word_usage():
    if 'file' not in request.files:
        flash("No file part", 'error')
        return redirect(url_for('index'))

    file = request.files['file']
    if file.filename == '':
        flash("No selected file", 'error')
        return redirect(url_for('index'))

    graph_path = word_usage_analysis(file)  # Pass the file object directly
    if graph_path:
        return render_template('result.html', graph_path=graph_path)
    
    flash("Error processing file.", 'error')
    return redirect(url_for('index'))

# Route for Word-to-PDF conversion
@app.route('/convert_to_pdf', methods=['POST'])
def convert_to_pdf():
    if 'file' not in request.files:
        flash("No file part", 'error')
        return redirect(url_for('index'))

    file = request.files['file']
    if file.filename == '':
        flash("No selected file", 'error')
        return redirect(url_for('index'))

    # Ensure the 'uploads' directory exists
    upload_folder = os.path.join(app.root_path, 'uploads')
    if not os.path.exists(upload_folder):
        os.makedirs(upload_folder)

    # Save the uploaded file to the 'uploads' directory
    input_file_path = os.path.join(upload_folder, file.filename)
    file.save(input_file_path)

    # Define the output PDF path
    output_pdf_path = os.path.splitext(input_file_path)[0] + '.pdf'

    try:
        # Convert the Word file to PDF
        convert_word_to_pdf(input_file_path, output_pdf_path)
        flash("File has been converted to PDF successfully!", 'success')
        return send_file(output_pdf_path, as_attachment=True)

    except Exception as e:
        flash(f"Error converting file: {str(e)}", 'error')

    return redirect(url_for('index'))

# Route for translating Word files
@app.route('/translate', methods=['POST'])
def translate():
    if 'file' not in request.files:
        flash("No file part", 'error')
        return redirect(url_for('index'))

    file = request.files['file']
    if file.filename == '':
        flash("No selected file", 'error')
        return redirect(url_for('index'))

    # Ensure the 'uploads' directory exists
    upload_folder = os.path.join(app.root_path, 'uploads')
    if not os.path.exists(upload_folder):
        os.makedirs(upload_folder)

    # Save the uploaded file to the 'uploads' directory
    input_file_path = os.path.join(upload_folder, file.filename)
    file.save(input_file_path)

    # Check if the file exists
    if not os.path.isfile(input_file_path):
        flash("Uploaded file not found after saving.", 'error')
        return redirect(url_for('index'))

    # Define the output translated file path
    output_translated_path = os.path.splitext(input_file_path)[0] + '_translated.docx'

    try:
        # Translate the Word file
        translate_word_file(input_file_path, output_translated_path)
        if os.path.isfile(output_translated_path):
            flash("File has been translated to Tamil successfully!", 'success')
            return send_file(output_translated_path, as_attachment=True)
        else:
            flash("Translation failed; output file not found.", 'error')
    except Exception as e:
        flash(f"Error translating file: {str(e)}", 'error')

    return redirect(url_for('index'))

if __name__ == "__main__":
    app.run(debug=True)
