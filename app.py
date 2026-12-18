try:
    from flask import Flask, request, jsonify, render_template  # type: ignore[import-not-found]
except ImportError as exc:
    raise RuntimeError("Flask is required. Install it with: pip install flask") from exc

import pandas as pd
from collections import defaultdict as dd
import difflib as dl
import logging as log
import webbrowser
import os
import pickle
import re
from threading import Timer # <-- Import Timer to delay browser opening

# --- START: SETUP AND DATA LOADING ---
# Logging setup
log.basicConfig(filename='mentor_assignment.log', level=log.INFO, format='%(asctime)s-%(levelname)s-%(message)s')

# Flask app setup
app = Flask(__name__, static_folder="static", template_folder="templates")

# Get the absolute path of the directory where the script is located
basedir = os.path.abspath(os.path.dirname(__file__))

# --- START: DATA NORMALIZATION SETUP ---

# Dictionaries to map various forms to a standard canonical name.
# This handles abbreviations and different naming conventions.
DISCIPLINE_REPLACEMENTS = {
    r'\bB\.E\b\.?': 'BTECH',
    r'\bB\.TECH\b\.?': 'BTECH',
    r'BACHELOR OF ENGINEERING': 'BTECH',
    r'BACHELOR OF TECHNOLOGY': 'BTECH',
    r'\bB\.SC\b\.?': 'BSC',
    r'BACHELOR OF SCIENCE': 'BSC',
    r'\bM\.E\b\.?': 'MTECH',
    r'\bM\.TECH\b\.?': 'MTECH',
    r'MASTER OF ENGINEERING': 'MTECH',
    r'MASTER OF TECHNOLOGY': 'MTECH',
    r'\bM\.SC\b\.?': 'MSC',
    r'MASTER OF SCIENCE': 'MSC',
    r'ELECTRONICS AND COMMUNICATION( ENGINEERING)?': 'ELECTRONICS AND COMMUNICATION ENGINEERING',
    r'\bECE\b': 'ELECTRONICS AND COMMUNICATION ENGINEERING',
    r'COMPUTER SCIENCE( AND ENGINEERING)?': 'COMPUTER SCIENCE AND ENGINEERING',
    r'\bCSE\b': 'COMPUTER SCIENCE AND ENGINEERING',
    r'ELECTRICAL AND ELECTRONICS( ENGINEERING)?': 'ELECTRICAL AND ELECTRONICS ENGINEERING',
    r'\bEEE\b': 'ELECTRICAL AND ELECTRONICS ENGINEERING',
    r'INFORMATION TECHNOLOGY': 'IT',
    r'\bMECH\b': 'MECHANICAL ENGINEERING'
}

INSTITUTION_REPLACEMENTS = {
    # Map specific long names to a common form first
    r'INDIAN INSTITUTE OF TECHNOLOGY': 'IIT',
    r'DELHI TECHNOLOGICAL UNIVERSITY': 'DTU',
    r'BIRLA INSTITUTE OF TECHNOLOGY AND SCIENCE': 'BITS',
    r'INDIAN INSTITUTE OF SCIENCE': 'IISC',
    r'INDIAN INSTITUTE OF INFORMATION TECHNOLOGY': 'IIIT',
    r'NATIONAL INSTITUTE OF TECHNOLOGY': 'NIT',
    r'THAPAR INSTITUTE OF ENGINEERING AND TECHNOLOGY': 'TIET',
    r'PUNJAB ENGINEERING COLLEGE': 'PEC',
    r'NETAJI SUBHASH UNIVERSITY OF TECHNOLOGY': 'NSUT',
    r'SHIV NADAR UNIVERSITY': 'SNU',
    r'GURU GOBIND SINGH INDRAPRASTHA UNIVERSITY':'GGSIPU',
    r'VELLORE INSTITUTE OF TECHNOLOGY': 'VIT',
    r'SRM INSTITUTE OF SCIENCE AND TECHNOLOGY': 'SRM'
}

def clean_text(text, replacements):
    """Applies a series of regex replacements to clean and standardize text."""
    text = str(text).upper().strip()
    for old, new in replacements.items():
        text = re.sub(old, new, text)
    # Remove any resulting extra whitespace
    text = re.sub(r'\s+', ' ', text).strip()
    return text

# --- END: DATA NORMALIZATION SETUP ---


# Define the path for the persistence file
ASSIGNMENT_DATA_FILE = os.path.join(basedir, 'assignments.pkl')

# Function to save assignment data
def save_data(counts, history):
    with open(ASSIGNMENT_DATA_FILE, 'wb') as f:
        pickle.dump({'counts': counts, 'history': history}, f)
    log.info("Assignment data saved successfully.")

# Function to load assignment data
def load_data():
    if os.path.exists(ASSIGNMENT_DATA_FILE):
        try:
            with open(ASSIGNMENT_DATA_FILE, 'rb') as f:
                data = pickle.load(f)
                log.info("Assignment data loaded successfully.")
                return dd(int, data.get('counts', {})), data.get('history', [])
        except Exception as e:
            log.error(f"Error loading data: {e}. Starting fresh.")
            return dd(int), []
    else:
        return dd(int), []

# Load initial data
assign_count, assignment_history = load_data()


# Construct the full, reliable paths to the Excel files
intern_file_path = os.path.join(basedir, 'All Students Trg. List year 2025 on 30 May 2025.xlsx')
mentor_file_path = os.path.join(basedir, 'ANR 2025 LATEST on 02 Jun 2025.xlsx')

# Load data using the new, full paths
try:
    intern_all = pd.read_excel(intern_file_path, sheet_name=None)
    mentor_all = pd.read_excel(mentor_file_path, sheet_name=None)
except FileNotFoundError as e:
    log.error(f"Could not find a file. Please check the path and filename. Error: {e}")
    raise e
# --- END: SETUP AND DATA LOADING ---


interns_df = intern_all['Students List 2025'][['Unnamed: 2', 'Unnamed: 3', 'Unnamed: 4', 'Unnamed: 6']].copy()
interns_df.columns = ['Student_Name', 'Institution', 'Discipline', 'Mentor_Name']
interns_df.dropna(subset=['Discipline', 'Mentor_Name'], inplace=True)
interns_df['Mentor_Name'] = interns_df['Mentor_Name'].str.split(',').str[0]
interns_df['Mentor_Name'] = interns_df['Mentor_Name'].str.replace(r'^(Sh\\.|Mr\\.|Ms\\.|Dr\\.|Mrs\\.)\\s*', '', regex=True).str.strip().str.upper()

mentor_df = mentor_all['Sheet1'][['Unnamed: 5', 'Unnamed: 15', 'Unnamed: 6', 'Unnamed: 7']].copy()
mentor_df.columns = ['Mentor_Name', 'Mentor_Discipline', 'Mentor_Designation', 'Mentor_Group']
mentor_df.dropna(subset=['Mentor_Discipline'], inplace=True)
mentor_df['Mentor_Name'] = mentor_df['Mentor_Name'].str.strip().str.upper()


# --- START: APPLY DATA CLEANING ---
# Apply the cleaning function to the relevant DataFrame columns
log.info("Normalizing Discipline and Institution data...")
interns_df['Discipline'] = interns_df['Discipline'].apply(lambda x: clean_text(x, DISCIPLINE_REPLACEMENTS))
interns_df['Institution'] = interns_df['Institution'].apply(lambda x: clean_text(x, INSTITUTION_REPLACEMENTS))
mentor_df['Mentor_Discipline'] = mentor_df['Mentor_Discipline'].apply(lambda x: clean_text(x, DISCIPLINE_REPLACEMENTS))
log.info("Normalization complete.")
# --- END: APPLY DATA CLEANING ---


mentor_df_unique = mentor_df.drop_duplicates(subset=['Mentor_Name'])

dis_to_ment = mentor_df.groupby('Mentor_Discipline')['Mentor_Name'].apply(list).to_dict()
mentor_info = mentor_df_unique.set_index('Mentor_Name')[['Mentor_Designation', 'Mentor_Group']].to_dict(orient='index')
inst_to_mentor = interns_df.groupby('Institution')['Mentor_Name'].apply(list).to_dict()
all_discipline = list(dis_to_ment.keys())


@app.route('/')
def home():
    return render_template("recommendor.html")

@app.route('/assign', methods=['POST'])
def assign():
    global assign_count, assignment_history # Declare as global to modify them
    data = request.get_json()
    
    # Get raw input for logging and records
    name_raw = data.get('name', '').strip()
    inst_raw = data.get('institution', '').strip()
    disc_raw = data.get('discipline', '').strip()

    # Clean the input for matching purposes
    name = name_raw.upper()
    inst = clean_text(inst_raw, INSTITUTION_REPLACEMENTS)
    disc = clean_text(disc_raw, DISCIPLINE_REPLACEMENTS)

    matched_disc_list = dl.get_close_matches(disc, all_discipline, n=1, cutoff=0.5)
    if matched_disc_list:
        matched_disc = matched_disc_list[0]
        possible = dis_to_ment.get(matched_disc, [])
        preferred = [x for x in possible if x in inst_to_mentor.get(inst, set())]
        pool = preferred if preferred else possible
        
        if not pool:
            log.warning(f"No mentors found for discipline: {matched_disc}")
            return jsonify({'success': False, 'message': f'No mentors available for the discipline: {disc_raw}'})

        least_loaded = sorted(pool, key=lambda x: assign_count[x])[0]
        
        assign_count[least_loaded] += 1
        des = mentor_info.get(least_loaded, {}).get('Mentor_Designation', 'N/A')
        group = mentor_info.get(least_loaded, {}).get('Mentor_Group', 'N/A')
        
        assignment_record = {
            'student_name': name,
            'institution': inst_raw, 
            'discipline': disc_raw, 
            'assigned_mentor': least_loaded,
            'mentor_designation': des,
            'mentor_group': group
        }
        assignment_history.append(assignment_record)
        
        save_data(assign_count, assignment_history)

        log.info(f"{name} | {inst} | {disc} -> {least_loaded}")
        
        return jsonify({
            'success': True,
            'mentor': least_loaded,
            'designation': des,
            'group': group,
            'normalized_institution': inst,
            'normalized_discipline': disc
        })
    else:
        log.warning(f"Discipline not found: {disc}")
        return jsonify({'success': False, 'message': f'Discipline not found for: {disc_raw}'})
# --- START: MODIFIED MAIN BLOCK ---
def open_browser():
    """Function to open the web browser."""
    webbrowser.open_new("http://127.0.0.1:5000")

if __name__ == '__main__':
    # The reloader uses an environment variable to check if it's the main process.
    # We check for this variable and only open the browser if it's not present.
    if not os.environ.get("WERKZEUG_RUN_MAIN"):
        Timer(1, open_browser).start()
    app.run(debug=True)
# --- END: MODIFIED MAIN BLOCK ---
