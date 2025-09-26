from flask import Flask, render_template, request, jsonify, send_file, session, redirect, url_for, flash
import pandas as pd
import numpy as np
import os
import json
from datetime import datetime
import uuid
from werkzeug.utils import secure_filename
import sqlite3
from pathlib import Path
import warnings

# Suppress pandas warnings for cleaner output
warnings.filterwarnings('ignore', category=pd.errors.DtypeWarning)

app = Flask(__name__)
app.config['SECRET_KEY'] = 'your-secret-key-here'

# Set up directories with absolute paths
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
app.config['UPLOAD_FOLDER'] = os.path.join(BASE_DIR, 'uploads')
app.config['SCHEDULES_FOLDER'] = os.path.join(BASE_DIR, 'schedules')
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max file size

# Create necessary directories
for folder in [app.config['UPLOAD_FOLDER'], app.config['SCHEDULES_FOLDER']]:
    try:
        os.makedirs(folder, exist_ok=True)
        print(f"Created/verified directory: {folder}")
    except Exception as e:
        print(f"Error creating directory {folder}: {e}")


# Initialize database
def init_db():
    conn = sqlite3.connect('schedules.db')
    c = conn.cursor()

    # Create schedules table
    c.execute('''CREATE TABLE IF NOT EXISTS schedules
                 (
                     id
                     TEXT
                     PRIMARY
                     KEY,
                     name
                     TEXT
                     NOT
                     NULL,
                     description
                     TEXT,
                     created_date
                     TEXT,
                     last_modified
                     TEXT,
                     file_path
                     TEXT
                 )''')

    # Create schedule_items table for storing individual selected rows
    c.execute('''CREATE TABLE IF NOT EXISTS schedule_items
    (
        id
        INTEGER
        PRIMARY
        KEY
        AUTOINCREMENT,
        schedule_id
        TEXT,
        row_data
        TEXT,
        FOREIGN
        KEY
                 (
        schedule_id
                 ) REFERENCES schedules
                 (
                     id
                 ))''')

    conn.commit()
    conn.close()


init_db()

ALLOWED_EXTENSIONS = {'csv', 'xlsx', 'xls'}


def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


def clean_column_names(df):
    """Clean column names by removing newlines and extra spaces, and filter out empty columns"""
    try:
        # First clean the column names
        df.columns = [col.replace('\n', ' ').strip() if isinstance(col, str) else str(col) for col in df.columns]

        # Remove columns that are empty or have names like 'A', 'Unnamed', etc.
        columns_to_drop = []
        for col in df.columns:
            col_str = str(col).strip()
            try:
                # Check if column should be removed based on name
                if (col_str.lower() in ['a', 'unnamed', 'unnamed: 0'] or
                        col_str.startswith('Unnamed:') or
                        (len(col_str) <= 1 and col_str.isalpha())):
                    columns_to_drop.append(col)
                    continue

                # Check if column is empty (all NaN values)
                if df[col].isna().all():
                    columns_to_drop.append(col)
                    continue

                # Check if column contains only empty strings
                non_na_values = df[col].dropna()
                if not non_na_values.empty:
                    # Convert to string and check if all are empty after stripping
                    str_values = non_na_values.astype(str).str.strip()
                    if (str_values == '').all():
                        columns_to_drop.append(col)
                        continue

            except Exception as col_error:
                print(f"Error checking column {col}: {col_error}")
                # If there's an error checking the column, keep it to be safe
                continue

        if columns_to_drop:
            print(f"Removing empty/unnecessary columns: {columns_to_drop}")
            df = df.drop(columns=columns_to_drop)

        return df

    except Exception as e:
        print(f"Error in clean_column_names: {e}")
        # If there's any error, just clean the column names and return
        df.columns = [col.replace('\n', ' ').strip() if isinstance(col, str) else str(col) for col in df.columns]
        return df


def read_uploaded_file(file_path):
    """Read uploaded file and return DataFrame"""
    try:
        if file_path.endswith('.csv'):
            # Try different encodings and separators
            for encoding in ['utf-8', 'latin-1', 'cp1252']:
                for sep in [';', ',', '\t']:
                    try:
                        df = pd.read_csv(file_path, encoding=encoding, sep=sep, low_memory=False)
                        if len(df.columns) > 3:  # Reduced minimum columns requirement
                            try:
                                df = clean_column_names(df)
                                df = handle_datetime_columns(df)

                                # Ensure we have valid columns after cleaning
                                if df.empty or len(df.columns) == 0:
                                    print(
                                        f"DataFrame is empty after cleaning with encoding {encoding}, separator '{sep}'")
                                    continue

                                print(
                                    f"Successfully read CSV with encoding {encoding}, separator '{sep}': {len(df)} rows, {len(df.columns)} columns")
                                return df
                            except Exception as clean_error:
                                print(f"Error cleaning data with encoding {encoding}, separator '{sep}': {clean_error}")
                                continue

                    except Exception as e:
                        print(f"Failed to read CSV with encoding {encoding}, separator '{sep}': {e}")
                        continue
            raise Exception("Could not read CSV file with any encoding/separator combination")
        else:
            try:
                df = pd.read_excel(file_path)
                df = clean_column_names(df)
                df = handle_datetime_columns(df)

                # Ensure we have valid columns after cleaning
                if df.empty or len(df.columns) == 0:
                    raise Exception("DataFrame is empty after processing Excel file")

                print(f"Successfully read Excel file: {len(df)} rows, {len(df.columns)} columns")
                return df
            except Exception as excel_error:
                raise Exception(f"Error reading Excel file: {str(excel_error)}")

    except Exception as e:
        raise Exception(f"Error reading file: {str(e)}")


def handle_datetime_columns(df):
    """Handle datetime columns and convert NaT values to None"""
    try:
        for col in df.columns:
            try:
                # Check if column might contain dates
                if any(keyword in col.lower() for keyword in ['datum', 'date', 'time']):
                    try:
                        # Try to convert to datetime
                        df[col] = pd.to_datetime(df[col], errors='coerce')
                        # Replace NaT with None for JSON serialization
                        df[col] = df[col].where(pd.notna(df[col]), None)
                    except Exception as date_error:
                        # If conversion fails, keep as is
                        print(f"Could not convert column {col} to datetime: {date_error}")
                        pass

                # Handle any remaining NaT values in other columns
                if df[col].dtype == 'object':
                    try:
                        # Replace any NaT values that might exist
                        df[col] = df[col].where(pd.notna(df[col]), None)
                    except Exception as nat_error:
                        print(f"Error handling NaT values in column {col}: {nat_error}")
                        pass
            except Exception as col_error:
                print(f"Error processing column {col}: {col_error}")
                continue

        return df
    except Exception as e:
        print(f"Error in handle_datetime_columns: {e}")
        # If there's any error in datetime handling, just return the original df
        return df


@app.route('/check_schedule_name', methods=['POST'])
def check_schedule_name():
    """Check if a schedule name already exists"""
    try:
        data = request.json
        name = data.get('name', '').strip()
        exclude_id = data.get('exclude_id', None)  # For editing existing schedules

        if not name:
            return jsonify({'available': False, 'message': 'Name is required'})

        if len(name) < 2:
            return jsonify({'available': False, 'message': 'Name must be at least 2 characters'})

        conn = sqlite3.connect('schedules.db')
        c = conn.cursor()

        if exclude_id:
            # When editing, exclude current schedule from check
            c.execute('SELECT COUNT(*) FROM schedules WHERE LOWER(name) = LOWER(?) AND id != ?', (name, exclude_id))
        else:
            # When creating new schedule
            c.execute('SELECT COUNT(*) FROM schedules WHERE LOWER(name) = LOWER(?)', (name,))

        count = c.fetchone()[0]
        conn.close()

        if count > 0:
            return jsonify({'available': False, 'message': 'This name is already taken'})
        else:
            return jsonify({'available': True, 'message': 'Name is available'})

    except Exception as e:
        return jsonify({'available': False, 'message': 'Error checking name'}), 500


@app.route('/debug/columns/<schedule_id>')
def debug_columns(schedule_id):
    """Debug route to check column order in a schedule"""
    try:
        conn = sqlite3.connect('schedules.db')
        c = conn.cursor()

        c.execute('SELECT row_data FROM schedule_items WHERE schedule_id = ? ORDER BY id LIMIT 5', (schedule_id,))

        debug_info = {
            'schedule_id': schedule_id,
            'session_columns': session.get('original_columns', 'Not found'),
            'stored_records': []
        }

        for i, row in enumerate(c.fetchall()):
            data = json.loads(row[0])
            debug_info['stored_records'].append({
                'record_number': i + 1,
                'is_column_order': '__COLUMN_ORDER__' in data,
                'keys': list(data.keys())[:10],  # First 10 keys
                'data_preview': str(data)[:200] + '...' if len(str(data)) > 200 else str(data)
            })

        conn.close()

        return f"<pre>{json.dumps(debug_info, indent=2)}</pre>"
    except Exception as e:
        return f"<pre>Error: {str(e)}</pre>"


@app.route('/debug/directories')
def debug_directories():
    """Debug route to check directory status"""
    info = {
        'base_dir': BASE_DIR,
        'upload_folder': app.config['UPLOAD_FOLDER'],
        'schedules_folder': app.config['SCHEDULES_FOLDER'],
        'upload_exists': os.path.exists(app.config['UPLOAD_FOLDER']),
        'schedules_exists': os.path.exists(app.config['SCHEDULES_FOLDER']),
        'upload_writable': os.access(app.config['UPLOAD_FOLDER'], os.W_OK) if os.path.exists(
            app.config['UPLOAD_FOLDER']) else False,
        'schedules_writable': os.access(app.config['SCHEDULES_FOLDER'], os.W_OK) if os.path.exists(
            app.config['SCHEDULES_FOLDER']) else False,
        'current_dir_contents': os.listdir(BASE_DIR)
    }

    return f"<pre>{json.dumps(info, indent=2)}</pre>"


@app.route('/clear_session', methods=['POST'])
def clear_session():
    """Clear uploaded file session data"""
    session.pop('uploaded_file', None)
    session.pop('original_filename', None)
    session.pop('original_columns', None)  # Clear stored column order
    return jsonify({'success': True})


@app.route('/')
def index():
    # Check if there's already uploaded data in session
    uploaded_file = session.get('uploaded_file')
    if uploaded_file and os.path.exists(uploaded_file):
        try:
            # Load the existing file data with size limits for performance
            df = read_uploaded_file(uploaded_file)

            # Limit data for better performance - only load what's needed for UI
            total_rows = len(df)
            max_ui_rows = 1500  # Limit for UI performance

            if total_rows > max_ui_rows:
                # Take a sample for UI display but keep reference to full data
                display_df = df.head(max_ui_rows)
                session['full_data_available'] = True
                session['total_rows'] = total_rows
            else:
                display_df = df
                session['full_data_available'] = False
                session['total_rows'] = total_rows

            # Process data efficiently in smaller chunks
            cleaned_data = []
            chunk_size = 250  # Smaller chunks for faster processing

            try:
                for i in range(0, len(display_df), chunk_size):
                    chunk = display_df.iloc[i:i + chunk_size]

                    for _, row in chunk.iterrows():
                        cleaned_row = {}
                        for key, value in row.items():
                            try:
                                if pd.isna(value) or value is pd.NaT:
                                    cleaned_row[key] = ''
                                elif hasattr(value, 'isoformat'):  # datetime objects
                                    try:
                                        cleaned_row[key] = value.strftime('%d.%m.%Y') if value else ''
                                    except:
                                        cleaned_row[key] = str(value) if value else ''
                                else:
                                    cleaned_row[key] = str(value) if value is not None else ''
                            except Exception:
                                cleaned_row[key] = ''
                        cleaned_data.append(cleaned_row)

                columns = list(df.columns)
                original_filename = session.get('original_filename', 'Unknown file')

                return render_template('index.html',
                                       existing_data=cleaned_data,
                                       existing_columns=columns,
                                       existing_filename=original_filename,
                                       total_original_rows=total_rows,
                                       showing_limited=total_rows > max_ui_rows)

            except Exception as processing_error:
                print(f"Error processing data: {processing_error}")
                # Clear problematic session data
                session.pop('uploaded_file', None)
                session.pop('original_filename', None)

        except Exception as e:
            print(f"Error loading existing file: {e}")
            # If there's an error loading the existing file, clear the session
            session.pop('uploaded_file', None)
            session.pop('original_filename', None)

    return render_template('index.html')


@app.route('/upload', methods=['POST'])
def upload_file():
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400

    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': 'No file selected'}), 400

    if file and allowed_file(file.filename):
        try:
            filename = secure_filename(file.filename)
            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
            filename = f"{timestamp}_{filename}"
            file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
            file.save(file_path)

            # Read and process the file
            try:
                df = read_uploaded_file(file_path)

                # Validate DataFrame
                if df is None or df.empty:
                    raise Exception("File appears to be empty or could not be processed")

                # Get columns before processing
                columns = list(df.columns)

                if not columns:
                    raise Exception("No columns found in the file")

                print(f"Successfully read file with {len(df)} rows and {len(columns)} columns")
                print(f"Columns: {columns[:10]}...")  # Show first 10 columns for debugging

            except Exception as read_error:
                print(f"Error reading file: {read_error}")
                # Clean up the uploaded file
                if os.path.exists(file_path):
                    os.remove(file_path)
                return jsonify({'error': f'Error reading file: {str(read_error)}'}), 500

            # Store file info and original column order in session
            session['uploaded_file'] = file_path
            session['original_filename'] = file.filename
            session['original_columns'] = columns  # Store the original column order

            # Convert to JSON for frontend - handle all NaN/NaT values
            try:
                cleaned_data = []
                total_rows = len(df)

                # Process data in chunks for better performance
                chunk_size = 500
                for i in range(0, total_rows, chunk_size):
                    chunk = df.iloc[i:i + chunk_size]

                    for _, row in chunk.iterrows():
                        cleaned_row = {}
                        for key, value in row.items():
                            if pd.isna(value) or value is pd.NaT:
                                cleaned_row[key] = ''
                            elif hasattr(value, 'isoformat'):  # datetime objects
                                try:
                                    cleaned_row[key] = value.strftime('%d.%m.%Y') if value else ''
                                except:
                                    cleaned_row[key] = str(value) if value else ''
                            else:
                                cleaned_row[key] = str(value) if value is not None else ''
                        cleaned_data.append(cleaned_row)

                return jsonify({
                    'success': True,
                    'data': cleaned_data,
                    'columns': columns,
                    'total_rows': len(cleaned_data),
                    'filename': file.filename
                })

            except Exception as processing_error:
                print(f"Error processing data: {processing_error}")
                return jsonify({'error': f'Error processing data: {str(processing_error)}'}), 500

        except Exception as e:
            print(f"General upload error: {e}")
            return jsonify({'error': f'Error processing file: {str(e)}'}), 500

    return jsonify({'error': 'Invalid file type. Please upload CSV, XLS, or XLSX files.'}), 400


# Replace the existing create_schedule route in your app.py with this:

@app.route('/create_schedule', methods=['POST'])
def create_schedule():
    try:
        data = request.json
        schedule_name = data.get('name', '').strip()
        description = data.get('description', '').strip()
        selected_rows = data.get('selected_rows', [])
        selected_columns = data.get('selected_columns', [])  # NEW: get selected columns

        if not schedule_name:
            return jsonify({'error': 'Schedule name is required'}), 400

        if not selected_rows:
            return jsonify({'error': 'Please select at least one row'}), 400

        # Check for duplicate schedule names
        conn = sqlite3.connect('schedules.db')
        c = conn.cursor()

        c.execute('SELECT COUNT(*) FROM schedules WHERE LOWER(name) = LOWER(?)', (schedule_name,))
        if c.fetchone()[0] > 0:
            conn.close()
            return jsonify(
                {'error': f'A schedule named "{schedule_name}" already exists. Please choose a different name.'}), 400

        # Generate unique ID
        schedule_id = str(uuid.uuid4())
        current_time = datetime.now().isoformat()

        # Get original column order from session (from uploaded file)
        original_columns = session.get('original_columns', [])
        if not original_columns and selected_rows:
            # Fallback to first row keys if session doesn't have columns
            original_columns = list(selected_rows[0].keys())

        # Filter columns based on selection
        if selected_columns:
            # Use selected columns, but maintain the order from original file
            final_columns = []
            for col in original_columns:
                # Check if this column should be included (exact match or fuzzy match)
                for selected_col in selected_columns:
                    if (col.lower() == selected_col.lower() or
                            col.lower().replace(' ', '') == selected_col.lower().replace(' ', '') or
                            selected_col.lower() in col.lower() or
                            col.lower() in selected_col.lower()):
                        if col not in final_columns:  # Avoid duplicates
                            final_columns.append(col)
                        break

            # If no matches found, fall back to mandatory columns that exist
            if not final_columns:
                mandatory_columns = [
                    'Kunde', 'Messstelle', 'Zapfstelle', 'Zapfstelle Option',
                    'Parameter', 'Proben Gesamt', 'Häufigkeit', 'Aktuell Gesamt'
                ]

                for col in original_columns:
                    for mandatory in mandatory_columns:
                        if (mandatory.lower() in col.lower() or
                                col.lower() in mandatory.lower()):
                            if col not in final_columns:
                                final_columns.append(col)
                            break

            print(f"Selected columns: {selected_columns}")
            print(f"Final filtered columns: {final_columns}")
        else:
            # No column selection provided, use all columns (backward compatibility)
            final_columns = original_columns

        # Insert schedule with column order
        c.execute('''INSERT INTO schedules
                         (id, name, description, created_date, last_modified, file_path)
                     VALUES (?, ?, ?, ?, ?, ?)''',
                  (schedule_id, schedule_name, description, current_time, current_time,
                   session.get('uploaded_file', '')))

        # Store column order as the first record
        c.execute('''INSERT INTO schedule_items (schedule_id, row_data)
                     VALUES (?, ?)''', (schedule_id, json.dumps({'__COLUMN_ORDER__': final_columns})))

        # Insert schedule items with only the selected columns
        for row in selected_rows:
            # Filter row data to include only selected columns
            filtered_row = {}
            for col in final_columns:
                filtered_row[col] = row.get(col, '')

            c.execute('''INSERT INTO schedule_items (schedule_id, row_data)
                         VALUES (?, ?)''', (schedule_id, json.dumps(filtered_row)))

        conn.commit()
        conn.close()

        return jsonify({
            'success': True,
            'schedule_id': schedule_id,
            'message': f'Schedule "{schedule_name}" created successfully with {len(final_columns)} columns!',
            'columns_included': len(final_columns)
        })

    except Exception as e:
        print(f"Error creating schedule: {e}")
        return jsonify({'error': f'Error creating schedule: {str(e)}'}), 500


@app.route('/schedules')
def list_schedules():
    try:
        conn = sqlite3.connect('schedules.db')
        c = conn.cursor()

        c.execute('''SELECT id, name, description, created_date, last_modified
                     FROM schedules
                     ORDER BY last_modified DESC''')

        schedules = []
        for row in c.fetchall():
            schedules.append({
                'id': row[0],
                'name': row[1],
                'description': row[2],
                'created_date': row[3],
                'last_modified': row[4]
            })

        conn.close()
        return render_template('schedules.html', schedules=schedules)

    except Exception as e:
        flash(f'Error loading schedules: {str(e)}', 'error')
        return redirect(url_for('index'))


@app.route('/schedule/<schedule_id>')
def view_schedule(schedule_id):
    try:
        conn = sqlite3.connect('schedules.db')
        c = conn.cursor()

        # Get schedule info
        c.execute('SELECT * FROM schedules WHERE id = ?', (schedule_id,))
        schedule_row = c.fetchone()

        if not schedule_row:
            flash('Schedule not found', 'error')
            return redirect(url_for('list_schedules'))

        schedule = {
            'id': schedule_row[0],
            'name': schedule_row[1],
            'description': schedule_row[2],
            'created_date': schedule_row[3],
            'last_modified': schedule_row[4],
            'file_path': schedule_row[5]
        }

        # Get schedule items
        c.execute('SELECT row_data FROM schedule_items WHERE schedule_id = ? ORDER BY id', (schedule_id,))
        items = []
        columns = []

        for row in c.fetchall():
            try:
                data = json.loads(row[0])

                # Check if this is the column order record
                if '__COLUMN_ORDER__' in data:
                    columns = data['__COLUMN_ORDER__']
                    continue

                # Clean the data for display
                cleaned_item = {}
                for key, value in data.items():
                    if isinstance(value, str) and 'NaT' in str(value):
                        cleaned_item[key] = ''
                    elif value is None or str(value) == 'nan':
                        cleaned_item[key] = ''
                    else:
                        cleaned_item[key] = str(value) if value is not None else ''
                items.append(cleaned_item)

            except (json.JSONDecodeError, Exception) as e:
                print(f"Error processing schedule item: {e}")
                continue

        conn.close()

        # If no column order was stored (legacy schedules), try to get from first item
        if not columns and items:
            columns = list(items[0].keys())

        # Ensure all items have the same column structure
        for item in items:
            for col in columns:
                if col not in item:
                    item[col] = ''

        return render_template('schedule_view.html',
                               schedule=schedule,
                               items=items,
                               columns=columns)

    except Exception as e:
        flash(f'Error loading schedule: {str(e)}', 'error')
        return redirect(url_for('list_schedules'))


# Replace the existing edit_schedule route in your app.py with this updated version

@app.route('/schedule/<schedule_id>/edit', methods=['GET', 'POST'])
def edit_schedule(schedule_id):
    try:
        conn = sqlite3.connect('schedules.db')
        c = conn.cursor()

        if request.method == 'POST':
            # Update schedule
            data = request.json
            name = data.get('name', '').strip()
            description = data.get('description', '').strip()
            selected_rows = data.get('selected_rows', [])
            selected_columns = data.get('selected_columns', [])  # New: get selected columns

            if not name:
                return jsonify({'error': 'Schedule name is required'}), 400

            # Check for duplicate schedule names (excluding current schedule)
            c.execute('SELECT COUNT(*) FROM schedules WHERE LOWER(name) = LOWER(?) AND id != ?', (name, schedule_id))
            if c.fetchone()[0] > 0:
                conn.close()
                return jsonify(
                    {'error': f'A schedule named "{name}" already exists. Please choose a different name.'}), 400

            current_time = datetime.now().isoformat()

            # Get schedule info to check original file path
            c.execute('SELECT file_path FROM schedules WHERE id = ?', (schedule_id,))
            schedule_row = c.fetchone()
            if not schedule_row:
                conn.close()
                return jsonify({'error': 'Schedule not found'}), 404

            original_file_path = schedule_row[0]

            # Get original column order from session or from the original file
            original_columns = session.get('original_columns', [])

            # If we don't have it in session, try to get it from the original file
            if not original_columns and original_file_path and os.path.exists(original_file_path):
                try:
                    df = read_uploaded_file(original_file_path)
                    original_columns = list(df.columns)
                except Exception as e:
                    print(f"Error reading original file for columns: {e}")

            # Fallback to first row columns if nothing else works
            if not original_columns and selected_rows:
                original_columns = list(selected_rows[0].keys())

            # Filter columns based on selection (similar to create_schedule)
            if selected_columns:
                final_columns = []
                for col in original_columns:
                    # Check if this column should be included
                    for selected_col in selected_columns:
                        if (col.lower() == selected_col.lower() or
                                col.lower().replace(' ', '') == selected_col.lower().replace(' ', '') or
                                selected_col.lower() in col.lower() or
                                col.lower() in selected_col.lower()):
                            if col not in final_columns:
                                final_columns.append(col)
                            break

                # If no matches found, fall back to mandatory columns that exist
                if not final_columns:
                    mandatory_columns = [
                        'Kunde', 'Messstelle', 'Zapfstelle', 'Zapfstelle Option',
                        'Parameter', 'Proben Gesamt', 'Häufigkeit', 'Aktuell Gesamt'
                    ]

                    for col in original_columns:
                        for mandatory in mandatory_columns:
                            if (mandatory.lower() in col.lower() or
                                    col.lower() in mandatory.lower()):
                                if col not in final_columns:
                                    final_columns.append(col)
                                break

                print(f"Edit - Selected columns: {selected_columns}")
                print(f"Edit - Final filtered columns: {final_columns}")
            else:
                # No column selection provided, use all original columns (backward compatibility)
                final_columns = original_columns

            # Update schedule info
            c.execute('''UPDATE schedules
                         SET name          = ?,
                             description   = ?,
                             last_modified = ?
                         WHERE id = ?''', (name, description, current_time, schedule_id))

            # Delete old items and insert new ones
            c.execute('DELETE FROM schedule_items WHERE schedule_id = ?', (schedule_id,))

            # Store column order first
            c.execute('''INSERT INTO schedule_items (schedule_id, row_data)
                         VALUES (?, ?)''', (schedule_id, json.dumps({'__COLUMN_ORDER__': final_columns})))

            # Then store the actual data in the correct order with only selected columns
            for row in selected_rows:
                # Filter row data to include only selected columns
                filtered_row = {}
                for col in final_columns:
                    filtered_row[col] = row.get(col, '')

                c.execute('''INSERT INTO schedule_items (schedule_id, row_data)
                             VALUES (?, ?)''', (schedule_id, json.dumps(filtered_row)))

            conn.commit()
            conn.close()

            return jsonify({
                'success': True,
                'message': f'Schedule updated successfully with {len(final_columns)} columns!',
                'columns_included': len(final_columns)
            })

        # GET request - show edit form
        c.execute('SELECT * FROM schedules WHERE id = ?', (schedule_id,))
        schedule_row = c.fetchone()

        if not schedule_row:
            flash('Schedule not found', 'error')
            return redirect(url_for('list_schedules'))

        schedule = {
            'id': schedule_row[0],
            'name': schedule_row[1],
            'description': schedule_row[2],
            'created_date': schedule_row[3],
            'last_modified': schedule_row[4],
            'file_path': schedule_row[5]
        }

        # Get current items
        c.execute('SELECT row_data FROM schedule_items WHERE schedule_id = ? ORDER BY id', (schedule_id,))
        current_items = []
        current_columns = []

        for row in c.fetchall():
            try:
                item_data = json.loads(row[0])

                # Check if this is the column order record
                if '__COLUMN_ORDER__' in item_data:
                    current_columns = item_data['__COLUMN_ORDER__']
                    continue

                # Clean any NaT or problematic datetime values
                cleaned_item = {}
                for key, value in item_data.items():
                    if isinstance(value, str) and 'NaT' in str(value):
                        cleaned_item[key] = ''
                    elif value is None or str(value) == 'nan':
                        cleaned_item[key] = ''
                    else:
                        cleaned_item[key] = str(value) if value is not None else ''
                current_items.append(cleaned_item)
            except (json.JSONDecodeError, Exception) as e:
                print(f"Error processing schedule item: {e}")
                continue

        conn.close()

        # Load original file data for re-selection
        original_data = []
        all_columns = []
        if schedule['file_path'] and os.path.exists(schedule['file_path']):
            try:
                df = read_uploaded_file(schedule['file_path'])
                # Clean the data similar to upload process
                cleaned_data = []
                for _, row in df.iterrows():
                    cleaned_row = {}
                    for key, value in row.items():
                        if pd.isna(value) or value is pd.NaT:
                            cleaned_row[key] = ''
                        elif hasattr(value, 'isoformat'):  # datetime objects
                            try:
                                cleaned_row[key] = value.strftime('%d.%m.%Y') if value else ''
                            except:
                                cleaned_row[key] = str(value) if value else ''
                        else:
                            cleaned_row[key] = str(value) if value is not None else ''
                    cleaned_data.append(cleaned_row)
                original_data = cleaned_data
                all_columns = list(df.columns)
            except Exception as e:
                print(f"Error loading original file: {e}")
                original_data = []
                all_columns = []

        return render_template('schedule_edit.html',
                               schedule=schedule,
                               current_items=current_items,
                               original_data=original_data,
                               columns=all_columns)

    except Exception as e:
        print(f"Edit schedule error: {e}")
        flash(f'Error: {str(e)}', 'error')
        return redirect(url_for('list_schedules'))


@app.route('/schedule/<schedule_id>/delete', methods=['POST'])
def delete_schedule(schedule_id):
    try:
        conn = sqlite3.connect('schedules.db')
        c = conn.cursor()

        # Delete schedule items first
        c.execute('DELETE FROM schedule_items WHERE schedule_id = ?', (schedule_id,))
        # Delete schedule
        c.execute('DELETE FROM schedules WHERE id = ?', (schedule_id,))

        conn.commit()
        conn.close()

        flash('Schedule deleted successfully!', 'success')
        return jsonify({'success': True})

    except Exception as e:
        return jsonify({'error': f'Error deleting schedule: {str(e)}'}), 500


@app.route('/schedule/<schedule_id>/export')
def export_schedule(schedule_id):
    try:
        conn = sqlite3.connect('schedules.db')
        c = conn.cursor()

        # Get schedule info
        c.execute('SELECT name FROM schedules WHERE id = ?', (schedule_id,))
        result = c.fetchone()
        if not result:
            flash('Schedule not found', 'error')
            return redirect(url_for('list_schedules'))

        schedule_name = result[0]

        # Get schedule items
        c.execute('SELECT row_data FROM schedule_items WHERE schedule_id = ? ORDER BY id', (schedule_id,))
        items = []
        columns = []

        for row in c.fetchall():
            try:
                item_data = json.loads(row[0])

                # Check if this is the column order record
                if '__COLUMN_ORDER__' in item_data:
                    columns = item_data['__COLUMN_ORDER__']
                    continue

                # Clean any problematic values for export
                cleaned_item = {}
                for key, value in item_data.items():
                    if value is None or str(value).lower() in ['nan', 'nat', 'none']:
                        cleaned_item[key] = ''
                    elif isinstance(value, (int, float)) and pd.isna(value):
                        cleaned_item[key] = ''
                    else:
                        cleaned_item[key] = str(value) if value is not None else ''
                items.append(cleaned_item)
            except (json.JSONDecodeError, Exception) as e:
                print(f"Error processing item: {e}")
                continue

        conn.close()

        if not items:
            flash('No data to export', 'error')
            return redirect(url_for('view_schedule', schedule_id=schedule_id))

        # Ensure schedules directory exists with absolute path
        current_dir = os.path.dirname(os.path.abspath(__file__))
        schedules_dir = os.path.join(current_dir, 'schedules')

        try:
            os.makedirs(schedules_dir, exist_ok=True)
            print(f"Schedules directory: {schedules_dir}")
        except Exception as dir_error:
            print(f"Error creating directory: {dir_error}")
            # Use temp directory as fallback
            import tempfile
            schedules_dir = tempfile.gettempdir()
            print(f"Using temp directory: {schedules_dir}")

        # Convert to DataFrame and save as Excel
        try:
            # Create DataFrame with proper column order
            if columns and items:
                # Ensure all items have all columns in the right order
                ordered_items = []
                for item in items:
                    ordered_item = {}
                    for col in columns:
                        ordered_item[col] = item.get(col, '')
                    ordered_items.append(ordered_item)
                df = pd.DataFrame(ordered_items, columns=columns)
            else:
                # Fallback if no column order is stored
                df = pd.DataFrame(items)
                columns = list(df.columns) if not df.empty else []

            # Clean the schedule name for filename - be more restrictive
            safe_name = "".join(c for c in schedule_name if c.isalnum() or c == ' ').strip().replace(' ', '_')
            if not safe_name or len(safe_name) < 1:
                safe_name = "Schedule"

            # Limit filename length
            if len(safe_name) > 20:
                safe_name = safe_name[:20]

            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')

            # Try Excel export first
            try:
                filename = f"{safe_name}_{schedule_id[:8]}_{timestamp}.xlsx"
                file_path = os.path.join(schedules_dir, filename)

                print(f"Attempting to create Excel file: {file_path}")

                with pd.ExcelWriter(file_path, engine='openpyxl') as writer:
                    df.to_excel(writer, index=False, sheet_name='Schedule Data')

                    # Add metadata sheet
                    metadata = pd.DataFrame({
                        'Property': ['Schedule Name', 'Export Date', 'Total Records', 'Schedule ID'],
                        'Value': [schedule_name, datetime.now().strftime('%Y-%m-%d %H:%M:%S'), len(items), schedule_id]
                    })
                    metadata.to_excel(writer, index=False, sheet_name='Info')

                if os.path.exists(file_path):
                    print(f"Excel export successful: {file_path}")
                    return send_file(file_path,
                                     as_attachment=True,
                                     download_name=filename,
                                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                else:
                    raise Exception("Excel file was not created")

            except Exception as excel_error:
                print(f"Excel export failed: {excel_error}")

                # Fallback to CSV export
                csv_filename = f"{safe_name}_{schedule_id[:8]}_{timestamp}.csv"
                csv_path = os.path.join(schedules_dir, csv_filename)

                print(f"Attempting to create CSV file: {csv_path}")

                df.to_csv(csv_path, index=False, encoding='utf-8')

                if os.path.exists(csv_path):
                    print(f"CSV export successful: {csv_path}")
                    return send_file(csv_path,
                                     as_attachment=True,
                                     download_name=csv_filename,
                                     mimetype='text/csv')
                else:
                    raise Exception("CSV file was not created")

        except Exception as df_error:
            print(f"DataFrame creation error: {df_error}")
            flash(f'Error creating export file: {str(df_error)}', 'error')
            return redirect(url_for('view_schedule', schedule_id=schedule_id))

    except Exception as e:
        print(f"Export error: {e}")
        flash(f'Error exporting schedule: {str(e)}', 'error')
        return redirect(url_for('view_schedule', schedule_id=schedule_id))


if __name__ == '__main__':
    app.run(debug=True)