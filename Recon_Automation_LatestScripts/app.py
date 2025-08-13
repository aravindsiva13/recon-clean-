from flask import Flask, request, jsonify, send_from_directory
from flask_cors import CORS
import mysql.connector
from mysql.connector import Error
import os
import subprocess
import json
from datetime import datetime
from werkzeug.utils import secure_filename
import threading
import time
from dotenv import load_dotenv

app = Flask(__name__)
load_dotenv()
CORS(app)

# Configuration
DB_CONFIG = {
    'host': os.getenv('DB_HOST'),
    'user': os.getenv('DB_USER'),
    'password': os.getenv('DB_PASSWORD'),
    'database': os.getenv('DB_DATABASE')
}

# File upload configuration
# UPLOAD_FOLDER = r'C:\Users\Arvind Siva\Downloads\Recon_Automation_LatestScripts\Input_Files'
# HOME_DIR = r'C:\Users\Arvind Siva\Downloads\Recon_Automation_LatestScripts'

script_dir = os.path.dirname(os.path.abspath(__file__))
UPLOAD_FOLDER = os.path.join(script_dir, 'Input_Files')
HOME_DIR = script_dir
ALLOWED_EXTENSIONS = {'zip', 'xlsx', 'xls', 'csv'}

app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['MAX_CONTENT_LENGTH'] = 100 * 1024 * 1024  # 100MB max file size

# Global variable to track processing status
processing_status = {
    'is_processing': False,
    'completed': False,
    'progress': 0,
    'message': '',
    'start_time': None,
    'end_time': None
}

def get_db_connection():
    """Create database connection"""
    try:
        connection = mysql.connector.connect(**DB_CONFIG)
        return connection
    except Error as e:
        print(f"Database connection error: {e}")
        return None

def allowed_file(filename):
    """Check if file extension is allowed"""
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

# # ==================== API 1: Recon Summary Display ====================
@app.route('/recon-summary', methods=['GET'])
def get_recon_summary():
    """
    Fetch data from Recon_Summary table
    Returns JSON formatted data for frontend table display
    """
    try:
        connection = get_db_connection()
        if not connection:
            return jsonify({'status': 'error', 'error': 'Database connection failed'}), 500
        
        cursor = connection.cursor(dictionary=True)
        
        # Query to get all data from Recon_Summary table with calculated fields
        query = """
        SELECT 
            Txn_Source,
            Txn_Type,
            Txn_RefNo,
            Txn_Machine,
            Txn_MID,
            Txn_Date,
            Cloud_Payment,
            Cloud_Refund,
            Cloud_MRefund,
            Paytm_Payment,
            Paytm_Refund,
            Phonepe_Payment,
            Phonepe_Refund,
            VMSMoney_Payment,
            VMSMoney_Refund,
            Card_Payment,
            Card_Refund,
            Sodexo_Payment,
            Sodexo_Refund,
            HDFC_Payment,
            HDFC_Refund,
            Cash_Payment,
            -- Calculate Cloud Total (CORRECTED: Cloud_Payment + Cloud_Refund, NOT minus)
            (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) AS Cloud_Total,
            -- Calculate Gateway Total (CORRECTED: using exact logic from Generate_Recon_Summary.py)
            (COALESCE(Paytm_Payment, 0) + COALESCE(Paytm_Refund, 0) + 
             COALESCE(Phonepe_Payment, 0) + COALESCE(Phonepe_Refund, 0) + 
             COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
             COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
             COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
             COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
             COALESCE(Cash_Payment, 0)) AS Gateway_Total,
            -- Calculate Reconciliation Status (CORRECTED: using exact logic from Generate_Recon_Summary.py)
            CASE 
                WHEN (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) = 
                     (COALESCE(Paytm_Payment, 0) + COALESCE(Paytm_Refund, 0) + 
                      COALESCE(Phonepe_Payment, 0) + COALESCE(Phonepe_Refund, 0) + 
                      COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
                      COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
                      COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
                      COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
                      COALESCE(Cash_Payment, 0))
                THEN 'PERFECT_MATCH'
                ELSE 'INVESTIGATE'
            END AS Reconciliation_Status
        FROM Recon_Summary
        ORDER BY Txn_Date DESC, Txn_RefNo
        """
        
        cursor.execute(query)
        results = cursor.fetchall()
        
        # Convert date objects to strings for JSON serialization
        for record in results:
            if record['Txn_Date']:
                record['Txn_Date'] = record['Txn_Date'].strftime('%Y-%m-%d') if hasattr(record['Txn_Date'], 'strftime') else str(record['Txn_Date'])
        
        cursor.close()
        connection.close()
        
        return jsonify({
            'status': 'success',
            'data': results,
            'count': len(results)
        })
        
    except Error as e:
        return jsonify({'status': 'error', 'error': f'Database error: {str(e)}'}), 500
    except Exception as e:
        return jsonify({'status': 'error', 'error': f'Server error: {str(e)}'}), 500

# ==================== API 2: Filtering API ====================
@app.route('/recon-summary/filter', methods=['GET'])
def filter_recon_summary():
    """
    Filter Recon_Summary data based on query parameters
    Supports filtering by date, transaction type, status, amount range, etc.
    """
    try:
        connection = get_db_connection()
        if not connection:
            return jsonify({'status': 'error', 'error': 'Database connection failed'}), 500
        
        cursor = connection.cursor(dictionary=True)
        
        # Base query with calculated fields
        base_query = """
        SELECT 
            Txn_Source,
            Txn_Type,
            Txn_RefNo,
            Txn_Machine,
            Txn_MID,
            Txn_Date,
            Cloud_Payment,
            Cloud_Refund,
            Cloud_MRefund,
            Paytm_Payment,
            Paytm_Refund,
            Phonepe_Payment,
            Phonepe_Refund,
            VMSMoney_Payment,
            VMSMoney_Refund,
            Card_Payment,
            Card_Refund,
            Sodexo_Payment,
            Sodexo_Refund,
            HDFC_Payment,
            HDFC_Refund,
            CASH_Payment,
            (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) AS Cloud_Total,
            (COALESCE(Paytm_Payment, 0) + COALESCE(Paytm_Refund, 0) + 
             COALESCE(Phonepe_Payment, 0) + COALESCE(Phonepe_Refund, 0) + 
             COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
             COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
             COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
             COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
             COALESCE(CASH_Payment, 0)) AS Gateway_Total,
            CASE 
                WHEN (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) = 
                     (COALESCE(Paytm_Payment, 0) + COALESCE(Paytm_Refund, 0) + 
                      COALESCE(Phonepe_Payment, 0) + COALESCE(Phonepe_Refund, 0) + 
                      COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
                      COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
                      COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
                      COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
                      COALESCE(CASH_Payment, 0))
                THEN 'PERFECT_MATCH'
                ELSE 'INVESTIGATE'
            END AS Reconciliation_Status
        FROM Recon_Summary
        WHERE 1=1
        """
        
        # Build filter conditions
        where_conditions = []
        params = []
        
        # Date range filter
        start_date = request.args.get('start_date')
        end_date = request.args.get('end_date')
        if start_date:
            where_conditions.append("Txn_Date >= %s")
            params.append(start_date)
        if end_date:
            where_conditions.append("Txn_Date <= %s")
            params.append(end_date)
        
        # Transaction type filter
        txn_type = request.args.get('txn_type')
        if txn_type and txn_type.lower() != 'all':
            where_conditions.append("Txn_Type LIKE %s")
            params.append(f"%{txn_type}%")
        
        # Transaction source filter
        txn_source = request.args.get('txn_source')
        if txn_source and txn_source.lower() != 'all':
            where_conditions.append("Txn_Source LIKE %s")
            params.append(f"%{txn_source}%")
        
        # Transaction reference number filter
        txn_refno = request.args.get('txn_refno')
        if txn_refno:
            where_conditions.append("Txn_RefNo LIKE %s")
            params.append(f"%{txn_refno}%")
        
        # Transaction machine filter
        txn_machine = request.args.get('txn_machine')
        if txn_machine:
            where_conditions.append("Txn_Machine LIKE %s")
            params.append(f"%{txn_machine}%")
        
        # Transaction MID filter
        txn_mid = request.args.get('txn_mid')
        if txn_mid:
            where_conditions.append("Txn_MID LIKE %s")
            params.append(f"%{txn_mid}%")
        
        # Amount range filter (CORRECTED: using Cloud_Total logic)
        min_amount = request.args.get('min_amount')
        max_amount = request.args.get('max_amount')
        if min_amount:
            where_conditions.append("(COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) >= %s")
            params.append(float(min_amount))
        if max_amount:
            where_conditions.append("(COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) <= %s")
            params.append(float(max_amount))
        
        # General search filter
        search_query = request.args.get('search')
        if search_query:
            search_condition = """(Txn_RefNo LIKE %s OR 
                                 Txn_Machine LIKE %s OR 
                                 Txn_MID LIKE %s OR 
                                 Txn_Source LIKE %s OR 
                                 Txn_Type LIKE %s)"""
            where_conditions.append(search_condition)
            search_param = f"%{search_query}%"
            params.extend([search_param] * 5)
        
        # Payment method filter
        payment_method = request.args.get('payment_method')
        if payment_method and payment_method.lower() != 'all':
            if payment_method == 'Paytm':
                where_conditions.append("(Paytm_Payment > 0 OR Paytm_Refund > 0)")
            elif payment_method == 'Phonepe':
                where_conditions.append("(Phonepe_Payment > 0 OR Phonepe_Refund > 0)")
            elif payment_method == 'VMSMoney':
                where_conditions.append("(VMSMoney_Payment > 0 OR VMSMoney_Refund > 0)")
            elif payment_method == 'Card':
                where_conditions.append("(Card_Payment > 0 OR Card_Refund > 0)")
            elif payment_method == 'Sodexo':
                where_conditions.append("(Sodexo_Payment > 0 OR Sodexo_Refund > 0)")
            elif payment_method == 'HDFC':
                where_conditions.append("(HDFC_Payment > 0 OR HDFC_Refund > 0)")
            elif payment_method == 'CASH':
                where_conditions.append("Cash_Payment > 0")
        
        # Apply where conditions
        if where_conditions:
            base_query += " AND " + " AND ".join(where_conditions)
        
        # Add ordering
        base_query += " ORDER BY Txn_Date DESC, Txn_RefNo"
        
        # Execute query
        cursor.execute(base_query, params)
        results = cursor.fetchall()
        
        # Convert date objects to strings
        for record in results:
            if record['Txn_Date']:
                record['Txn_Date'] = record['Txn_Date'].strftime('%Y-%m-%d') if hasattr(record['Txn_Date'], 'strftime') else str(record['Txn_Date'])
        
        cursor.close()
        connection.close()
        
        return jsonify({
            'status': 'success',
            'data': results,
            'count': len(results),
            'filters_applied': dict(request.args)
        })
        
    except Error as e:
        return jsonify({'status': 'error', 'error': f'Database error: {str(e)}'}), 500
    except Exception as e:
        return jsonify({'status': 'error', 'error': f'Server error: {str(e)}'}), 500



# ==================== API 3: File Upload API ====================
@app.route('/upload', methods=['POST'])
def upload_files():
    """
    Handle file uploads from frontend
    Store files in the Input_Files directory without modifying existing backend scripts
    """
    try:
        # Check if the post request has the file part
        if 'file' not in request.files:
            return jsonify({'status': 'error', 'error': 'No file provided'}), 400
        
        file = request.files['file']
        
        # If user does not select file, browser also submits empty part without filename
        if file.filename == '':
            return jsonify({'status': 'error', 'error': 'No file selected'}), 400
        
        if file and allowed_file(file.filename):
            # Create upload directory if it doesn't exist
            os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
            
            # Secure the filename
            filename = secure_filename(file.filename)
            
            # Check if file already exists and create unique name if needed
            file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
            counter = 1
            base_name, extension = os.path.splitext(filename)
            
            while os.path.exists(file_path):
                new_filename = f"{base_name}_{counter}{extension}"
                file_path = os.path.join(app.config['UPLOAD_FOLDER'], new_filename)
                filename = new_filename
                counter += 1
            
            # Save the file
            file.save(file_path)
            
            file_size = os.path.getsize(file_path)
            
            return jsonify({
                'status': 'success',
                'message': 'File uploaded successfully',
                'filename': filename,
                'file_path': file_path,
                'file_size': file_size,
                'upload_time': datetime.now().isoformat()
            })
        else:
            return jsonify({'status': 'error', 'error': 'File type not allowed. Allowed types: zip, xlsx, xls, csv'}), 400
            
    except Exception as e:
        return jsonify({'status': 'error', 'error': f'Upload failed: {str(e)}'}), 500

# ==================== API 4: Start Processing API ====================
@app.route('/start-processing', methods=['POST'])
def start_processing():
    """
    Trigger batch file execution in sequence:
    1. 1_Prepare_Input_Files.bat
    2. 2_PayTm_PhonePe_Recon.bat  
    3. 3_LoadDB_ReconDailyExtract.bat
    """
    try:
        global processing_status
        
        # Check if already processing
        if processing_status['is_processing']:
            return jsonify({
                'success': False,
                'error': 'Processing is already in progress'
            }), 400
        
        # Reset processing status
        processing_status = {
            'is_processing': True,
            'completed': False,
            'progress': 0,
            'message': 'Starting processing...',
            'start_time': datetime.now().isoformat(),
            'end_time': None
        }
        
        # Start processing in a separate thread
        def run_processing():
            try:
                batch_files = [
                    '1_Prepare_Input_Files.bat',
                    '2_PayTm_PhonePe_Recon.bat',
                    '3_LoadDB_ReconDailyExtract.bat'
                ]
                
                total_steps = len(batch_files)
                
                for i, batch_file in enumerate(batch_files):
                    batch_path = os.path.join(HOME_DIR, batch_file)
                    
                    if not os.path.exists(batch_path):
                        processing_status['message'] = f'Batch file not found: {batch_file}'
                        processing_status['is_processing'] = False
                        return
                    
                    processing_status['message'] = f'Running {batch_file}...'
                    processing_status['progress'] = int((i / total_steps) * 100)
                    
                    # Execute batch file
                    result = subprocess.run(
                        [batch_path],
                        cwd=HOME_DIR,
                        capture_output=True,
                        text=True,
                        shell=True
                    )
                    
                    if result.returncode != 0:
                        processing_status['message'] = f'Error in {batch_file}: {result.stderr}'
                        processing_status['is_processing'] = False
                        return
                
                # All batch files completed successfully
                processing_status['progress'] = 100
                processing_status['message'] = 'All processing completed successfully'
                processing_status['completed'] = True
                processing_status['is_processing'] = False
                processing_status['end_time'] = datetime.now().isoformat()
                
            except Exception as e:
                processing_status['message'] = f'Processing error: {str(e)}'
                processing_status['is_processing'] = False
        
        # Start the processing thread
        processing_thread = threading.Thread(target=run_processing)
        processing_thread.daemon = True
        processing_thread.start()
        
        return jsonify({
            'success': True,
            'message': 'Processing started successfully',
            'processing_id': processing_status['start_time']
        })
        
    except Exception as e:
        processing_status['is_processing'] = False
        return jsonify({'success': False, 'error': f'Failed to start processing: {str(e)}'}), 500

# ==================== API 5: Refresh API ====================
@app.route('/refresh', methods=['GET'])
def refresh_data():
    """
    Re-fetch and return updated Recon_Summary data after processing is done
    """
    try:
        # Check if processing is still running
        if processing_status['is_processing']:
            return jsonify({
                'status': 'processing',
                'message': 'Processing is still in progress. Please wait.',
                'progress': processing_status['progress']
            })
        
        # Use the same logic as get_recon_summary but with refresh timestamp
        connection = get_db_connection()
        if not connection:
            return jsonify({'status': 'error', 'error': 'Database connection failed'}), 500
        
        cursor = connection.cursor(dictionary=True)
        
        # Query to get fresh data from Recon_Summary table
        query = """
        SELECT 
            Txn_Source,
            Txn_Type,
            Txn_RefNo,
            Txn_Machine,
            Txn_MID,
            Txn_Date,
            Cloud_Payment,
            Cloud_Refund,
            Cloud_MRefund,
            Paytm_Payment,
            Paytm_Refund,
            Phonepe_Payment,
            Phonepe_Refund,
            VMSMoney_Payment,
            VMSMoney_Refund,
            Card_Payment,
            Card_Refund,
            Sodexo_Payment,
            Sodexo_Refund,
            HDFC_Payment,
            HDFC_Refund,
            CASH_Payment,
            (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) AS Cloud_Total,
            (COALESCE(Paytm_Payment, 0) + COALESCE(Paytm_Refund, 0) + 
             COALESCE(Phonepe_Payment, 0) + COALESCE(Phonepe_Refund, 0) + 
             COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
             COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
             COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
             COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
             COALESCE(CASH_Payment, 0)) AS Gateway_Total,
            CASE 
                WHEN (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) = 
                     (COALESCE(Paytm_Payment, 0) + COALESCE(Paytm_Refund, 0) + 
                      COALESCE(Phonepe_Payment, 0) + COALESCE(Phonepe_Refund, 0) + 
                      COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
                      COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
                      COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
                      COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
                      COALESCE(CASH_Payment, 0))
                THEN 'PERFECT_MATCH'
                ELSE 'INVESTIGATE'
            END AS Reconciliation_Status
        FROM Recon_Summary
        ORDER BY Txn_Date DESC, Txn_RefNo
        """
        
        cursor.execute(query)
        results = cursor.fetchall()
        
        # Convert date objects to strings
        for record in results:
            if record['Txn_Date']:
                record['Txn_Date'] = record['Txn_Date'].strftime('%Y-%m-%d') if hasattr(record['Txn_Date'], 'strftime') else str(record['Txn_Date'])
        
        cursor.close()
        connection.close()
        
        return jsonify({
            'status': 'success',
            'data': results,
            'count': len(results),
            'refreshed_at': datetime.now().isoformat(),
            'last_processing': processing_status.get('end_time', 'Never')
        })
        
    except Error as e:
        return jsonify({'status': 'error', 'error': f'Database error: {str(e)}'}), 500
    except Exception as e:
        return jsonify({'status': 'error', 'error': f'Server error: {str(e)}'}), 500

# ==================== Additional Helper APIs ====================

@app.route('/processing-status', methods=['GET'])
def get_processing_status():
    """
    Get current processing status - matches Flutter frontend expectations
    """
    return jsonify({
        'status': processing_status
    })

@app.route('/health', methods=['GET'])
def health_check():
    """
    Health check endpoint
    """
    try:
        connection = get_db_connection()
        if connection:
            connection.close()
            db_status = 'connected'
        else:
            db_status = 'disconnected'
        
        return jsonify({
            'status': 'healthy',
            'database': db_status,
            'upload_folder': os.path.exists(UPLOAD_FOLDER),
            'home_directory': os.path.exists(HOME_DIR),
            'timestamp': datetime.now().isoformat()
        })
    except Exception as e:
        return jsonify({
            'status': 'unhealthy',
            'error': str(e),
            'timestamp': datetime.now().isoformat()
        }), 500

@app.route('/api/reconciliation/data', methods=['GET'])
def get_reconciliation_data():
    """
    Alternative endpoint for reconciliation data (matches Flutter ReconProvider)
    """
    try:
        sheet = request.args.get('sheet', 'RECON_SUMMARY')
        search = request.args.get('search', '')
        
        connection = get_db_connection()
        if not connection:
            return jsonify({'status': 'error', 'error': 'Database connection failed'}), 500
        
        cursor = connection.cursor(dictionary=True)
        
        if sheet == 'RECON_SUMMARY' or sheet == 'SUMMARY':
            # Use the same query as get_recon_summary
            query = """
            SELECT 
                Txn_Source,
                Txn_Type,
                Txn_RefNo,
                Txn_Machine,
                Txn_MID,
                Txn_Date,
                Cloud_Payment,
                Cloud_Refund,
                Cloud_MRefund,
                Paytm_Payment,
                Paytm_Refund,
                Phonepe_Payment,
                Phonepe_Refund,
                VMSMoney_Payment,
                VMSMoney_Refund,
                Card_Payment,
                Card_Refund,
                Sodexo_Payment,
                Sodexo_Refund,
                HDFC_Payment,
                HDFC_Refund,
                CASH_Payment,
                (Cloud_Payment - COALESCE(Cloud_Refund, 0) - COALESCE(Cloud_MRefund, 0)) AS Cloud_Total,
                (COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0) + 
                 COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0) + 
                 COALESCE(VMSMoney_Payment, 0) - COALESCE(VMSMoney_Refund, 0) + 
                 COALESCE(Card_Payment, 0) - COALESCE(Card_Refund, 0) + 
                 COALESCE(Sodexo_Payment, 0) - COALESCE(Sodexo_Refund, 0) + 
                 COALESCE(HDFC_Payment, 0) - COALESCE(HDFC_Refund, 0) + 
                 COALESCE(CASH_Payment, 0)) AS Gateway_Total,
                CASE 
                    WHEN (Cloud_Payment - COALESCE(Cloud_Refund, 0) - COALESCE(Cloud_MRefund, 0)) = 
                         (COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0) + 
                          COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0) + 
                          COALESCE(VMSMoney_Payment, 0) - COALESCE(VMSMoney_Refund, 0) + 
                          COALESCE(Card_Payment, 0) - COALESCE(Card_Refund, 0) + 
                          COALESCE(Sodexo_Payment, 0) - COALESCE(Sodexo_Refund, 0) + 
                          COALESCE(HDFC_Payment, 0) - COALESCE(HDFC_Refund, 0) + 
                          COALESCE(CASH_Payment, 0))
                    THEN 'PERFECT_MATCH'
                    ELSE 'INVESTIGATE'
                END AS Reconciliation_Status
            FROM Recon_Summary
            """
            
            # Add search functionality if provided
            if search:
                query += """
                WHERE (Txn_RefNo LIKE %s OR 
                       Txn_Machine LIKE %s OR 
                       Txn_MID LIKE %s OR 
                       Txn_Source LIKE %s OR 
                       Txn_Type LIKE %s)
                """
                search_param = f"%{search}%"
                cursor.execute(query + " ORDER BY Txn_Date DESC, Txn_RefNo", 
                              [search_param] * 5)
            else:
                cursor.execute(query + " ORDER BY Txn_Date DESC, Txn_RefNo")
            
            results = cursor.fetchall()
            
        else:
            # For other sheet types, return empty for now
            results = []
        
        # Convert date objects to strings
        for record in results:
            if 'Txn_Date' in record and record['Txn_Date']:
                record['Txn_Date'] = record['Txn_Date'].strftime('%Y-%m-%d') if hasattr(record['Txn_Date'], 'strftime') else str(record['Txn_Date'])
        
        cursor.close()
        connection.close()
        
        return jsonify(results)  # Return data directly as array (matches Flutter expectation)
        
    except Error as e:
        return jsonify({'status': 'error', 'error': f'Database error: {str(e)}'}), 500
    except Exception as e:
        return jsonify({'status': 'error', 'error': f'Server error: {str(e)}'}), 500

@app.route('/api/reconciliation/stats', methods=['GET'])
def get_reconciliation_stats():
    """
    Get reconciliation statistics (matches Flutter ReconProvider)
    """
    try:
        connection = get_db_connection()
        if not connection:
            return jsonify({'status': 'error', 'error': 'Database connection failed'}), 500
        
        cursor = connection.cursor(dictionary=True)
        
        # Get summary statistics (CORRECTED: using exact logic from Generate_Recon_Summary.py)
        stats_query = """
        SELECT 
            COUNT(*) as total_records,
            SUM(CASE 
                WHEN (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) = 
                     (COALESCE(Paytm_Payment, 0) + COALESCE(Paytm_Refund, 0) + 
                      COALESCE(Phonepe_Payment, 0) + COALESCE(Phonepe_Refund, 0) + 
                      COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
                      COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
                      COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
                      COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
                      COALESCE(CASH_Payment, 0))
                THEN 1 ELSE 0 
            END) as perfect_matches,
            SUM(CASE 
                WHEN (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) != 
                     (COALESCE(Paytm_Payment, 0) + COALESCE(Paytm_Refund, 0) + 
                      COALESCE(Phonepe_Payment, 0) + COALESCE(Phonepe_Refund, 0) + 
                      COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
                      COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
                      COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
                      COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
                      COALESCE(CASH_Payment, 0))
                THEN 1 ELSE 0 
            END) as investigate_records,
            SUM(COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) as total_cloud_amount,
            SUM(COALESCE(Paytm_Payment, 0) + COALESCE(Paytm_Refund, 0) + 
                COALESCE(Phonepe_Payment, 0) + COALESCE(Phonepe_Refund, 0) + 
                COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
                COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
                COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
                COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
                COALESCE(CASH_Payment, 0)) as total_gateway_amount
        FROM Recon_Summary
        """
        
        cursor.execute(stats_query)
        stats = cursor.fetchone()
        
        cursor.close()
        connection.close()
        
        # Calculate match percentage
        match_percentage = 0
        if stats['total_records'] > 0:
            match_percentage = (stats['perfect_matches'] / stats['total_records']) * 100
        
        return jsonify({
            'status': 'success',
            'stats': {
                'total_records': stats['total_records'] or 0,
                'perfect_matches': stats['perfect_matches'] or 0,
                'investigate_records': stats['investigate_records'] or 0,
                'match_percentage': round(match_percentage, 2),
                'total_cloud_amount': float(stats['total_cloud_amount'] or 0),
                'total_gateway_amount': float(stats['total_gateway_amount'] or 0),
                'amount_difference': float((stats['total_cloud_amount'] or 0) - (stats['total_gateway_amount'] or 0))
            }
        })
        
    except Error as e:
        return jsonify({'status': 'error', 'error': f'Database error: {str(e)}'}), 500
    except Exception as e:
        return jsonify({'status': 'error', 'error': f'Server error: {str(e)}'}), 500



# ==================== Additional Endpoints for Flutter Compatibility ====================

@app.route('/delete-file', methods=['DELETE'])
def delete_file():
    """
    Delete uploaded file (optional functionality)
    """
    try:
        filename = request.json.get('filename')
        if not filename:
            return jsonify({'status': 'error', 'error': 'Filename required'}), 400
        
        file_path = os.path.join(app.config['UPLOAD_FOLDER'], secure_filename(filename))
        
        if os.path.exists(file_path):
            os.remove(file_path)
            return jsonify({
                'status': 'success',
                'message': f'File {filename} deleted successfully'
            })
        else:
            return jsonify({'status': 'error', 'error': 'File not found'}), 404
            
    except Exception as e:
        return jsonify({'status': 'error', 'error': f'Delete failed: {str(e)}'}), 500

@app.route('/run_all_script', methods=['POST'])
def run_all_script():
    """
    Alternative endpoint name for starting processing
    """
    return start_processing()

# Error handlers
@app.errorhandler(413)
def too_large(e):
    return jsonify({'status': 'error', 'error': 'File too large. Maximum size is 100MB.'}), 413

@app.errorhandler(404)
def not_found(e):
    return jsonify({'status': 'error', 'error': 'Endpoint not found'}), 404

@app.errorhandler(500)
def internal_error(e):
    return jsonify({'status': 'error', 'error': 'Internal server error'}), 500

if __name__ == '__main__':
    # Ensure upload directory exists
    os.makedirs(UPLOAD_FOLDER, exist_ok=True)
    
    # Run the Flask app
    app.run(
        host='0.0.0.0',
        port=5000,
        debug=True,
        threaded=True
    )

#2



# from flask import Flask, make_response, request, jsonify, send_from_directory
# from flask_cors import CORS
# import mysql.connector
# from mysql.connector import Error
# import os
# import subprocess
# import json
# from datetime import datetime
# from werkzeug.utils import secure_filename
# import threading
# import time

# app = Flask(__name__)
# CORS(app)

# # Configuration
# DB_CONFIG = {
#     'host': 'localhost',
#     'user': 'root',
#     'password': 'root',
#     'database': 'reconciliation'
# }

# # File upload configuration
# UPLOAD_FOLDER = r'C:\Users\Arvind Siva\Downloads\Recon_Automation_LatestScripts\Input_Files'
# HOME_DIR = r'C:\Users\Arvind Siva\Downloads\Recon_Automation_LatestScripts'
# ALLOWED_EXTENSIONS = {'zip', 'xlsx', 'xls', 'csv'}

# app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
# app.config['MAX_CONTENT_LENGTH'] = 100 * 1024 * 1024  # 100MB max file size

# # Global variable to track processing status
# processing_status = {
#     'is_processing': False,
#     'completed': False,
#     'progress': 0,
#     'message': '',
#     'start_time': None,
#     'end_time': None
# }

# def get_db_connection():
#     """Create database connection"""
#     try:
#         connection = mysql.connector.connect(**DB_CONFIG)
#         return connection
#     except Error as e:
#         print(f"Database connection error: {e}")
#         return None

# def allowed_file(filename):
#     """Check if file extension is allowed"""
#     return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

# # ==================== API 1: Recon Summary Display ====================
# @app.route('/recon-summary', methods=['GET'])
# def get_recon_summary():
#     """
#     Fetch data from Recon_Summary table
#     Returns JSON formatted data for frontend table display
#     """
#     try:
#         connection = get_db_connection()
#         if not connection:
#             return jsonify({'status': 'error', 'error': 'Database connection failed'}), 500
        
#         cursor = connection.cursor(dictionary=True)
        
#         # Query to get all data from Recon_Summary table with calculated fields
#         query = """
#         SELECT 
#             Txn_Source,
#             Txn_Type,
#             Txn_RefNo,
#             Txn_Machine,
#             Txn_MID,
#             Txn_Date,
#             Cloud_Payment,
#             Cloud_Refund,
#             Cloud_MRefund,
#             Paytm_Payment,
#             Paytm_Refund,
#             Phonepe_Payment,
#             Phonepe_Refund,
#             VMSMoney_Payment,
#             VMSMoney_Refund,
#             Card_Payment,
#             Card_Refund,
#             Sodexo_Payment,
#             Sodexo_Refund,
#             HDFC_Payment,
#             HDFC_Refund,
#             Cash_Payment,
#             -- Calculate Cloud Total (CORRECTED: Cloud_Payment + Cloud_Refund, NOT minus)
#             (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) AS Cloud_Total,
#             -- Calculate Gateway Total (CORRECTED: using exact logic from Generate_Recon_Summary.py)
#             (COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0) + 
#              COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0) + 
#              COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
#              COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
#              COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
#              COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
#              COALESCE(Cash_Payment, 0)) AS Gateway_Total,
#             -- Calculate Reconciliation Status (CORRECTED: using exact logic from Generate_Recon_Summary.py)
#             CASE 
#                 WHEN (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) = 
#                      (COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0) + 
#                       COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0) + 
#                       COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
#                       COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
#                       COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
#                       COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
#                       COALESCE(Cash_Payment, 0))
#                 THEN 'PERFECT_MATCH'
#                 ELSE 'INVESTIGATE'
#             END AS Reconciliation_Status
#         FROM Recon_Summary
#         ORDER BY Txn_Date DESC, Txn_RefNo
#         """
        
#         cursor.execute(query)
#         results = cursor.fetchall()
        
#         # Convert date objects to strings for JSON serialization
#         for record in results:
#             if record['Txn_Date']:
#                 record['Txn_Date'] = record['Txn_Date'].strftime('%Y-%m-%d') if hasattr(record['Txn_Date'], 'strftime') else str(record['Txn_Date'])
        
#         cursor.close()
#         connection.close()
        
#         return jsonify({
#             'status': 'success',
#             'data': results,
#             'count': len(results)
#         })
        
#     except Error as e:
#         return jsonify({'status': 'error', 'error': f'Database error: {str(e)}'}), 500
#     except Exception as e:
#         return jsonify({'status': 'error', 'error': f'Server error: {str(e)}'}), 500

# # ==================== API 2: Filtering API ====================
# @app.route('/recon-summary/filter', methods=['GET'])
# def filter_recon_summary():
#     """
#     Filter Recon_Summary data based on query parameters
#     Supports filtering by date, transaction type, status, amount range, etc.
#     """
#     try:
#         connection = get_db_connection()
#         if not connection:
#             return jsonify({'status': 'error', 'error': 'Database connection failed'}), 500
        
#         cursor = connection.cursor(dictionary=True)
        
#         # Base query with calculated fields
#         base_query = """
#         SELECT 
#             Txn_Source,
#             Txn_Type,
#             Txn_RefNo,
#             Txn_Machine,
#             Txn_MID,
#             Txn_Date,
#             Cloud_Payment,
#             Cloud_Refund,
#             Cloud_MRefund,
#             Paytm_Payment,
#             Paytm_Refund,
#             Phonepe_Payment,
#             Phonepe_Refund,
#             VMSMoney_Payment,
#             VMSMoney_Refund,
#             Card_Payment,
#             Card_Refund,
#             Sodexo_Payment,
#             Sodexo_Refund,
#             HDFC_Payment,
#             HDFC_Refund,
#             CASH_Payment,
#             (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) AS Cloud_Total,
#             (COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0) + 
#              COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0) + 
#              COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
#              COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
#              COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
#              COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
#              COALESCE(CASH_Payment, 0)) AS Gateway_Total,
#             CASE 
#                 WHEN (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) = 
#                      (COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0) + 
#                       COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0) + 
#                       COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
#                       COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
#                       COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
#                       COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
#                       COALESCE(CASH_Payment, 0))
#                 THEN 'PERFECT_MATCH'
#                 ELSE 'INVESTIGATE'
#             END AS Reconciliation_Status
#         FROM Recon_Summary
#         WHERE 1=1
#         """
        
#         # Build filter conditions
#         where_conditions = []
#         params = []
        
#         # Date range filter
#         start_date = request.args.get('start_date')
#         end_date = request.args.get('end_date')
#         if start_date:
#             where_conditions.append("Txn_Date >= %s")
#             params.append(start_date)
#         if end_date:
#             where_conditions.append("Txn_Date <= %s")
#             params.append(end_date)
        
#         # Transaction type filter
#         txn_type = request.args.get('txn_type')
#         if txn_type and txn_type.lower() != 'all':
#             where_conditions.append("Txn_Type LIKE %s")
#             params.append(f"%{txn_type}%")
        
#         # Transaction source filter
#         txn_source = request.args.get('txn_source')
#         if txn_source and txn_source.lower() != 'all':
#             where_conditions.append("Txn_Source LIKE %s")
#             params.append(f"%{txn_source}%")
        
#         # Transaction reference number filter
#         txn_refno = request.args.get('txn_refno')
#         if txn_refno:
#             where_conditions.append("Txn_RefNo LIKE %s")
#             params.append(f"%{txn_refno}%")
        
#         # Transaction machine filter
#         txn_machine = request.args.get('txn_machine')
#         if txn_machine:
#             where_conditions.append("Txn_Machine LIKE %s")
#             params.append(f"%{txn_machine}%")
        
#         # Transaction MID filter
#         txn_mid = request.args.get('txn_mid')
#         if txn_mid:
#             where_conditions.append("Txn_MID LIKE %s")
#             params.append(f"%{txn_mid}%")
        
#         # Amount range filter (CORRECTED: using Cloud_Total logic)
#         min_amount = request.args.get('min_amount')
#         max_amount = request.args.get('max_amount')
#         if min_amount:
#             where_conditions.append("(COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) >= %s")
#             params.append(float(min_amount))
#         if max_amount:
#             where_conditions.append("(COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) <= %s")
#             params.append(float(max_amount))
        
#         # General search filter
#         search_query = request.args.get('search')
#         if search_query:
#             search_condition = """(Txn_RefNo LIKE %s OR 
#                                  Txn_Machine LIKE %s OR 
#                                  Txn_MID LIKE %s OR 
#                                  Txn_Source LIKE %s OR 
#                                  Txn_Type LIKE %s)"""
#             where_conditions.append(search_condition)
#             search_param = f"%{search_query}%"
#             params.extend([search_param] * 5)
        
#         # Payment method filter
#         payment_method = request.args.get('payment_method')
#         if payment_method and payment_method.lower() != 'all':
#             if payment_method == 'Paytm':
#                 where_conditions.append("(Paytm_Payment > 0 OR Paytm_Refund > 0)")
#             elif payment_method == 'Phonepe':
#                 where_conditions.append("(Phonepe_Payment > 0 OR Phonepe_Refund > 0)")
#             elif payment_method == 'VMSMoney':
#                 where_conditions.append("(VMSMoney_Payment > 0 OR VMSMoney_Refund > 0)")
#             elif payment_method == 'Card':
#                 where_conditions.append("(Card_Payment > 0 OR Card_Refund > 0)")
#             elif payment_method == 'Sodexo':
#                 where_conditions.append("(Sodexo_Payment > 0 OR Sodexo_Refund > 0)")
#             elif payment_method == 'HDFC':
#                 where_conditions.append("(HDFC_Payment > 0 OR HDFC_Refund > 0)")
#             elif payment_method == 'CASH':
#                 where_conditions.append("Cash_Payment > 0")
        
#         # Apply where conditions
#         if where_conditions:
#             base_query += " AND " + " AND ".join(where_conditions)
        
#         # Add ordering
#         base_query += " ORDER BY Txn_Date DESC, Txn_RefNo"
        
#         # Execute query
#         cursor.execute(base_query, params)
#         results = cursor.fetchall()
        
#         # Convert date objects to strings
#         for record in results:
#             if record['Txn_Date']:
#                 record['Txn_Date'] = record['Txn_Date'].strftime('%Y-%m-%d') if hasattr(record['Txn_Date'], 'strftime') else str(record['Txn_Date'])
        
#         cursor.close()
#         connection.close()
        
#         return jsonify({
#             'status': 'success',
#             'data': results,
#             'count': len(results),
#             'filters_applied': dict(request.args)
#         })
        
#     except Error as e:
#         return jsonify({'status': 'error', 'error': f'Database error: {str(e)}'}), 500
#     except Exception as e:
#         return jsonify({'status': 'error', 'error': f'Server error: {str(e)}'}), 500

# # ==================== API 3: File Upload API ====================
# @app.route('/upload', methods=['POST'])
# def upload_files():
#     """
#     Handle file uploads from frontend
#     Store files in the Input_Files directory without modifying existing backend scripts
#     """
#     try:
#         # Check if the post request has the file part
#         if 'file' not in request.files:
#             return jsonify({'status': 'error', 'error': 'No file provided'}), 400
        
#         file = request.files['file']
        
#         # If user does not select file, browser also submits empty part without filename
#         if file.filename == '':
#             return jsonify({'status': 'error', 'error': 'No file selected'}), 400
        
#         if file and allowed_file(file.filename):
#             # Create upload directory if it doesn't exist
#             os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
            
#             # Secure the filename
#             filename = secure_filename(file.filename)
            
#             # Check if file already exists and create unique name if needed
#             file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
#             counter = 1
#             base_name, extension = os.path.splitext(filename)
            
#             while os.path.exists(file_path):
#                 new_filename = f"{base_name}_{counter}{extension}"
#                 file_path = os.path.join(app.config['UPLOAD_FOLDER'], new_filename)
#                 filename = new_filename
#                 counter += 1
            
#             # Save the file
#             file.save(file_path)
            
#             file_size = os.path.getsize(file_path)
            
#             return jsonify({
#                 'status': 'success',
#                 'message': 'File uploaded successfully',
#                 'filename': filename,
#                 'file_path': file_path,
#                 'file_size': file_size,
#                 'upload_time': datetime.now().isoformat()
#             })
#         else:
#             return jsonify({'status': 'error', 'error': 'File type not allowed. Allowed types: zip, xlsx, xls, csv'}), 400
            
#     except Exception as e:
#         return jsonify({'status': 'error', 'error': f'Upload failed: {str(e)}'}), 500

# # ==================== API 4: Start Processing API ====================
# @app.route('/start-processing', methods=['POST'])
# def start_processing():
#     """
#     Trigger batch file execution in sequence:
#     1. 1_Prepare_Input_Files.bat
#     2. 2_PayTm_PhonePe_Recon.bat  
#     3. 3_LoadDB_ReconDailyExtract.bat
#     """
#     try:
#         global processing_status
        
#         # Check if already processing
#         if processing_status['is_processing']:
#             return jsonify({
#                 'success': False,
#                 'error': 'Processing is already in progress'
#             }), 400
        
#         # Reset processing status
#         processing_status = {
#             'is_processing': True,
#             'completed': False,
#             'progress': 0,
#             'message': 'Starting processing...',
#             'start_time': datetime.now().isoformat(),
#             'end_time': None
#         }
        
#         # Start processing in a separate thread
#         def run_processing():
#             try:
#                 # Create Output_Files directory if it doesn't exist
#                 output_dir = os.path.join(HOME_DIR, 'Output_Files')
#                 os.makedirs(output_dir, exist_ok=True)
                
#                 batch_files = [
#                     '1_Prepare_Input_Files_Local.bat',
#                     '2_PayTm_PhonePe_Recon_Local.bat',
#                     '3_LoadDB_ReconDailyExtract_Local.bat'
#                 ]
                
#                 total_steps = len(batch_files)
                
#                 for i, batch_file in enumerate(batch_files):
#                     batch_path = os.path.join(HOME_DIR, batch_file)
                    
#                     if not os.path.exists(batch_path):
#                         processing_status['message'] = f'Batch file not found: {batch_file}'
#                         processing_status['is_processing'] = False
#                         return
                    
#                     processing_status['message'] = f'Running {batch_file}...'
#                     processing_status['progress'] = int((i / total_steps) * 100)
                    
#                     # Execute batch file with proper working directory
#                     result = subprocess.run(
#                         [batch_path],
#                         cwd=HOME_DIR,
#                         capture_output=True,
#                         text=True,
#                         shell=True,
#                         timeout=3600  # 1 hour timeout
#                     )
                    
#                     if result.returncode != 0:
#                         processing_status['message'] = f'Error in {batch_file}: {result.stderr}'
#                         processing_status['is_processing'] = False
#                         return
                
#                 # All batch files completed successfully
#                 processing_status['progress'] = 100
#                 processing_status['message'] = 'All processing completed successfully'
#                 processing_status['completed'] = True
#                 processing_status['is_processing'] = False
#                 processing_status['end_time'] = datetime.now().isoformat()
                
#             except Exception as e:
#                 processing_status['message'] = f'Processing error: {str(e)}'
#                 processing_status['is_processing'] = False
        
#         # Start the processing thread
#         processing_thread = threading.Thread(target=run_processing)
#         processing_thread.daemon = True
#         processing_thread.start()
        
#         return jsonify({
#             'success': True,
#             'message': 'Processing started successfully',
#             'processing_id': processing_status['start_time']
#         })
        
#     except Exception as e:
#         processing_status['is_processing'] = False
#         return jsonify({'success': False, 'error': f'Failed to start processing: {str(e)}'}), 500

# # ==================== API 5: Refresh API ====================
# @app.route('/refresh', methods=['GET'])
# def refresh_data():
#     """
#     Re-fetch and return updated Recon_Summary data after processing is done
#     """
#     try:
#         # Check if processing is still running
#         if processing_status['is_processing']:
#             return jsonify({
#                 'status': 'processing',
#                 'message': 'Processing is still in progress. Please wait.',
#                 'progress': processing_status['progress']
#             })
        
#         # Use the same logic as get_recon_summary but with refresh timestamp
#         connection = get_db_connection()
#         if not connection:
#             return jsonify({'status': 'error', 'error': 'Database connection failed'}), 500
        
#         cursor = connection.cursor(dictionary=True)
        
#         # Query to get fresh data from Recon_Summary table
#         query = """
#         SELECT 
#             Txn_Source,
#             Txn_Type,
#             Txn_RefNo,
#             Txn_Machine,
#             Txn_MID,
#             Txn_Date,
#             Cloud_Payment,
#             Cloud_Refund,
#             Cloud_MRefund,
#             Paytm_Payment,
#             Paytm_Refund,
#             Phonepe_Payment,
#             Phonepe_Refund,
#             VMSMoney_Payment,
#             VMSMoney_Refund,
#             Card_Payment,
#             Card_Refund,
#             Sodexo_Payment,
#             Sodexo_Refund,
#             HDFC_Payment,
#             HDFC_Refund,
#             CASH_Payment,
#             (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) AS Cloud_Total,
#             (COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0) + 
#              COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0) + 
#              COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
#              COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
#              COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
#              COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
#              COALESCE(CASH_Payment, 0)) AS Gateway_Total,
#             CASE 
#                 WHEN (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) = 
#                      (COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0) + 
#                       COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0) + 
#                       COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
#                       COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
#                       COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
#                       COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
#                       COALESCE(CASH_Payment, 0))
#                 THEN 'PERFECT_MATCH'
#                 ELSE 'INVESTIGATE'
#             END AS Reconciliation_Status
#         FROM Recon_Summary
#         ORDER BY Txn_Date DESC, Txn_RefNo
#         """
        
#         cursor.execute(query)
#         results = cursor.fetchall()
        
#         # Convert date objects to strings
#         for record in results:
#             if record['Txn_Date']:
#                 record['Txn_Date'] = record['Txn_Date'].strftime('%Y-%m-%d') if hasattr(record['Txn_Date'], 'strftime') else str(record['Txn_Date'])
        
#         cursor.close()
#         connection.close()
        
#         return jsonify({
#             'status': 'success',
#             'data': results,
#             'count': len(results),
#             'refreshed_at': datetime.now().isoformat(),
#             'last_processing': processing_status.get('end_time', 'Never')
#         })
        
#     except Error as e:
#         return jsonify({'status': 'error', 'error': f'Database error: {str(e)}'}), 500
#     except Exception as e:
#         return jsonify({'status': 'error', 'error': f'Server error: {str(e)}'}), 500

# # ==================== Additional Helper APIs ====================

# @app.route('/processing-status', methods=['GET'])
# def get_processing_status():
#     """
#     Get current processing status - matches Flutter frontend expectations
#     """
#     return jsonify({
#         'status': processing_status
#     })

# @app.route('/health', methods=['GET'])
# def health_check():
#     """
#     Health check endpoint
#     """
#     try:
#         connection = get_db_connection()
#         if connection:
#             connection.close()
#             db_status = 'connected'
#         else:
#             db_status = 'disconnected'
        
#         return jsonify({
#             'status': 'healthy',
#             'database': db_status,
#             'upload_folder': os.path.exists(UPLOAD_FOLDER),
#             'home_directory': os.path.exists(HOME_DIR),
#             'timestamp': datetime.now().isoformat()
#         })
#     except Exception as e:
#         return jsonify({
#             'status': 'unhealthy',
#             'error': str(e),
#             'timestamp': datetime.now().isoformat()
#         }), 500

# @app.route('/api/reconciliation/data', methods=['GET'])
# def get_reconciliation_data():
#     """
#     Alternative endpoint for reconciliation data (matches Flutter ReconProvider)
#     """
#     try:
#         sheet = request.args.get('sheet', 'RECON_SUMMARY')
#         search = request.args.get('search', '')
        
#         connection = get_db_connection()
#         if not connection:
#             return jsonify({'status': 'error', 'error': 'Database connection failed'}), 500
        
#         cursor = connection.cursor(dictionary=True)
        
#         if sheet == 'RECON_SUMMARY' or sheet == 'SUMMARY':
#             # Use the same query as get_recon_summary
#             query = """
#             SELECT 
#                 Txn_Source,
#                 Txn_Type,
#                 Txn_RefNo,
#                 Txn_Machine,
#                 Txn_MID,
#                 Txn_Date,
#                 Cloud_Payment,
#                 Cloud_Refund,
#                 Cloud_MRefund,
#                 Paytm_Payment,
#                 Paytm_Refund,
#                 Phonepe_Payment,
#                 Phonepe_Refund,
#                 VMSMoney_Payment,
#                 VMSMoney_Refund,
#                 Card_Payment,
#                 Card_Refund,
#                 Sodexo_Payment,
#                 Sodexo_Refund,
#                 HDFC_Payment,
#                 HDFC_Refund,
#                 CASH_Payment,
#                 (Cloud_Payment - COALESCE(Cloud_Refund, 0) - COALESCE(Cloud_MRefund, 0)) AS Cloud_Total,
#                 (COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0) + 
#                  COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0) + 
#                  COALESCE(VMSMoney_Payment, 0) - COALESCE(VMSMoney_Refund, 0) + 
#                  COALESCE(Card_Payment, 0) - COALESCE(Card_Refund, 0) + 
#                  COALESCE(Sodexo_Payment, 0) - COALESCE(Sodexo_Refund, 0) + 
#                  COALESCE(HDFC_Payment, 0) - COALESCE(HDFC_Refund, 0) + 
#                  COALESCE(CASH_Payment, 0)) AS Gateway_Total,
#                 CASE 
#                     WHEN (Cloud_Payment - COALESCE(Cloud_Refund, 0) - COALESCE(Cloud_MRefund, 0)) = 
#                          (COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0) + 
#                           COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0) + 
#                           COALESCE(VMSMoney_Payment, 0) - COALESCE(VMSMoney_Refund, 0) + 
#                           COALESCE(Card_Payment, 0) - COALESCE(Card_Refund, 0) + 
#                           COALESCE(Sodexo_Payment, 0) - COALESCE(Sodexo_Refund, 0) + 
#                           COALESCE(HDFC_Payment, 0) - COALESCE(HDFC_Refund, 0) + 
#                           COALESCE(CASH_Payment, 0))
#                     THEN 'PERFECT_MATCH'
#                     ELSE 'INVESTIGATE'
#                 END AS Reconciliation_Status
#             FROM Recon_Summary
#             """
            
#             # Add search functionality if provided
#             if search:
#                 query += """
#                 WHERE (Txn_RefNo LIKE %s OR 
#                        Txn_Machine LIKE %s OR 
#                        Txn_MID LIKE %s OR 
#                        Txn_Source LIKE %s OR 
#                        Txn_Type LIKE %s)
#                 """
#                 search_param = f"%{search}%"
#                 cursor.execute(query + " ORDER BY Txn_Date DESC, Txn_RefNo", 
#                               [search_param] * 5)
#             else:
#                 cursor.execute(query + " ORDER BY Txn_Date DESC, Txn_RefNo")
            
#             results = cursor.fetchall()
            
#         else:
#             # For other sheet types, return empty for now
#             results = []
        
#         # Convert date objects to strings
#         for record in results:
#             if 'Txn_Date' in record and record['Txn_Date']:
#                 record['Txn_Date'] = record['Txn_Date'].strftime('%Y-%m-%d') if hasattr(record['Txn_Date'], 'strftime') else str(record['Txn_Date'])
        
#         cursor.close()
#         connection.close()
        
#         return jsonify(results)  # Return data directly as array (matches Flutter expectation)
        
#     except Error as e:
#         return jsonify({'status': 'error', 'error': f'Database error: {str(e)}'}), 500
#     except Exception as e:
#         return jsonify({'status': 'error', 'error': f'Server error: {str(e)}'}), 500

# @app.route('/api/reconciliation/stats', methods=['GET'])
# def get_reconciliation_stats():
#     """
#     Get reconciliation statistics (matches Flutter ReconProvider)
#     """
#     try:
#         connection = get_db_connection()
#         if not connection:
#             return jsonify({'status': 'error', 'error': 'Database connection failed'}), 500
        
#         cursor = connection.cursor(dictionary=True)
        
#         # Get summary statistics (CORRECTED: using exact logic from Generate_Recon_Summary.py)
#         stats_query = """
#         SELECT 
#             COUNT(*) as total_records,
#             SUM(CASE 
#                 WHEN (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) = 
#                      (COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0) + 
#                       COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0) + 
#                       COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
#                       COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
#                       COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
#                       COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
#                       COALESCE(CASH_Payment, 0))
#                 THEN 1 ELSE 0 
#             END) as perfect_matches,
#             SUM(CASE 
#                 WHEN (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) != 
#                      (COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0) + 
#                       COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0) + 
#                       COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
#                       COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
#                       COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
#                       COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
#                       COALESCE(CASH_Payment, 0))
#                 THEN 1 ELSE 0 
#             END) as investigate_records,
#             SUM(COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) as total_cloud_amount,
#             SUM(COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0) + 
#                 COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0) + 
#                 COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
#                 COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
#                 COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
#                 COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
#                 COALESCE(CASH_Payment, 0)) as total_gateway_amount
#         FROM Recon_Summary
#         """
        
#         cursor.execute(stats_query)
#         stats = cursor.fetchone()
        
#         cursor.close()
#         connection.close()
        
#         # Calculate match percentage
#         match_percentage = 0
#         if stats['total_records'] > 0:
#             match_percentage = (stats['perfect_matches'] / stats['total_records']) * 100
        
#         return jsonify({
#             'status': 'success',
#             'stats': {
#                 'total_records': stats['total_records'] or 0,
#                 'perfect_matches': stats['perfect_matches'] or 0,
#                 'investigate_records': stats['investigate_records'] or 0,
#                 'match_percentage': round(match_percentage, 2),
#                 'total_cloud_amount': float(stats['total_cloud_amount'] or 0),
#                 'total_gateway_amount': float(stats['total_gateway_amount'] or 0),
#                 'amount_difference': float((stats['total_cloud_amount'] or 0) - (stats['total_gateway_amount'] or 0))
#             }
#         })
        
#     except Error as e:
#         return jsonify({'status': 'error', 'error': f'Database error: {str(e)}'}), 500
#     except Exception as e:
#         return jsonify({'status': 'error', 'error': f'Server error: {str(e)}'}), 500






# @app.route('/recon-summary/aggregates', methods=['GET'])
# def get_recon_aggregates():
#     """
#     Get pre-calculated aggregates for the entire dataset or filtered data
#     Returns totals, counts, and percentages calculated in backend
#     """
#     try:
#         connection = get_db_connection()
#         if not connection:
#             return jsonify({'status': 'error', 'error': 'Database connection failed'}), 500
        
#         cursor = connection.cursor(dictionary=True)
        
#         # Build the same filter conditions as in filter API
#         where_conditions = []
#         params = []
        
#         # Apply same filters as filter API
#         start_date = request.args.get('start_date')
#         end_date = request.args.get('end_date')
#         if start_date:
#             where_conditions.append("Txn_Date >= %s")
#             params.append(start_date)
#         if end_date:
#             where_conditions.append("Txn_Date <= %s")
#             params.append(end_date)
        
#         # Add other filters (same logic as filter API)
#         txn_type = request.args.get('txn_type')
#         if txn_type and txn_type.lower() != 'all':
#             where_conditions.append("Txn_Type LIKE %s")
#             params.append(f"%{txn_type}%")
        
#         # ... (include all other filter logic)
        
#         # Build WHERE clause
#         where_clause = ""
#         if where_conditions:
#             where_clause = " WHERE " + " AND ".join(where_conditions)
        
#         # Get aggregated results - ALL CALCULATIONS IN BACKEND
#         aggregate_query = f"""
#         SELECT 
#             COUNT(*) as total_records,
#             SUM(COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) as total_cloud_amount,
#             SUM(COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0) + 
#                 COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0) + 
#                 COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
#                 COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
#                 COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
#                 COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
#                 COALESCE(CASH_Payment, 0)) as total_gateway_amount,
#             SUM(CASE 
#                 WHEN (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) = 
#                      (COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0) + 
#                       COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0) + 
#                       COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
#                       COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
#                       COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
#                       COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
#                       COALESCE(CASH_Payment, 0))
#                 THEN 1 ELSE 0 
#             END) as matched_records,
#             SUM(CASE 
#                 WHEN (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) != 
#                      (COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0) + 
#                       COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0) + 
#                       COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
#                       COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
#                       COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
#                       COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
#                       COALESCE(CASH_Payment, 0))
#                 THEN 1 ELSE 0 
#             END) as mismatched_records,
#             -- Calculate amount difference in backend
#             (SUM(COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) - 
#              SUM(COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0) + 
#                  COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0) + 
#                  COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
#                  COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
#                  COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
#                  COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
#                  COALESCE(CASH_Payment, 0))) as amount_difference
#         FROM Recon_Summary{where_clause}
#         """
        
#         cursor.execute(aggregate_query, params)
#         aggregates = cursor.fetchone()
        
#         # Calculate match percentage in backend
#         match_percentage = 0
#         if aggregates['total_records'] > 0:
#             match_percentage = (aggregates['matched_records'] / aggregates['total_records']) * 100
        
#         cursor.close()
#         connection.close()
        
#         return jsonify({
#             'status': 'success',
#             'aggregates': {
#                 'total_records': aggregates['total_records'] or 0,
#                 'total_cloud_amount': float(aggregates['total_cloud_amount'] or 0),
#                 'total_gateway_amount': float(aggregates['total_gateway_amount'] or 0),
#                 'matched_records': aggregates['matched_records'] or 0,
#                 'mismatched_records': aggregates['mismatched_records'] or 0,
#                 'match_percentage': round(match_percentage, 2),
#                 'amount_difference': float(aggregates['amount_difference'] or 0)
#             },
#             'filters_applied': dict(request.args)
#         })
        
#     except Error as e:
#         return jsonify({'status': 'error', 'error': f'Database error: {str(e)}'}), 500
#     except Exception as e:
#         return jsonify({'status': 'error', 'error': f'Server error: {str(e)}'}), 500


# @app.route('/recon-summary/gateway-breakdown', methods=['GET'])
# def get_gateway_breakdown():
#     """
#     Get payment gateway breakdown with all calculations in backend
#     """
#     try:
#         connection = get_db_connection()
#         if not connection:
#             return jsonify({'status': 'error', 'error': 'Database connection failed'}), 500
        
#         cursor = connection.cursor(dictionary=True)
        
#         # Apply same filters as other APIs
#         where_conditions = []
#         params = []
        
#         # ... (same filter logic as other APIs)
        
#         where_clause = ""
#         if where_conditions:
#             where_clause = " WHERE " + " AND ".join(where_conditions)
        
#         # Get gateway breakdown - ALL CALCULATIONS IN BACKEND
#         breakdown_query = f"""
#         SELECT 
#             'Paytm' as gateway,
#             SUM(COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0)) as net_amount,
#             COUNT(CASE WHEN (COALESCE(Paytm_Payment, 0) > 0 OR COALESCE(Paytm_Refund, 0) > 0) THEN 1 END) as transaction_count
#         FROM Recon_Summary{where_clause}
#         UNION ALL
#         SELECT 
#             'PhonePe' as gateway,
#             SUM(COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0)) as net_amount,
#             COUNT(CASE WHEN (COALESCE(Phonepe_Payment, 0) > 0 OR COALESCE(Phonepe_Refund, 0) > 0) THEN 1 END) as transaction_count
#         FROM Recon_Summary{where_clause}
#         UNION ALL
#         SELECT 
#             'VMSMoney' as gateway,
#             SUM(COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0)) as net_amount,
#             COUNT(CASE WHEN (COALESCE(VMSMoney_Payment, 0) > 0 OR COALESCE(VMSMoney_Refund, 0) > 0) THEN 1 END) as transaction_count
#         FROM Recon_Summary{where_clause}
#         UNION ALL
#         SELECT 
#             'Card' as gateway,
#             SUM(COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0)) as net_amount,
#             COUNT(CASE WHEN (COALESCE(Card_Payment, 0) > 0 OR COALESCE(Card_Refund, 0) > 0) THEN 1 END) as transaction_count
#         FROM Recon_Summary{where_clause}
#         UNION ALL
#         SELECT 
#             'Sodexo' as gateway,
#             SUM(COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0)) as net_amount,
#             COUNT(CASE WHEN (COALESCE(Sodexo_Payment, 0) > 0 OR COALESCE(Sodexo_Refund, 0) > 0) THEN 1 END) as transaction_count
#         FROM Recon_Summary{where_clause}
#         UNION ALL
#         SELECT 
#             'HDFC' as gateway,
#             SUM(COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0)) as net_amount,
#             COUNT(CASE WHEN (COALESCE(HDFC_Payment, 0) > 0 OR COALESCE(HDFC_Refund, 0) > 0) THEN 1 END) as transaction_count
#         FROM Recon_Summary{where_clause}
#         UNION ALL
#         SELECT 
#             'CASH' as gateway,
#             SUM(COALESCE(CASH_Payment, 0)) as net_amount,
#             COUNT(CASE WHEN COALESCE(CASH_Payment, 0) > 0 THEN 1 END) as transaction_count
#         FROM Recon_Summary{where_clause}
#         ORDER BY net_amount DESC
#         """
        
#         cursor.execute(breakdown_query, params * 7)  # 7 UNION queries
#         breakdown = cursor.fetchall()
        
#         cursor.close()
#         connection.close()
        
#         return jsonify({
#             'status': 'success',
#             'gateway_breakdown': breakdown,
#             'filters_applied': dict(request.args)
#         })
        
#     except Error as e:
#         return jsonify({'status': 'error', 'error': f'Database error: {str(e)}'}), 500
#     except Exception as e:
#         return jsonify({'status': 'error', 'error': f'Server error: {str(e)}'}), 500

# @app.route('/api/filter/instant', methods=['GET', 'POST', 'OPTIONS'])
# def instant_filter():
#     """
#     INSTANT FILTER API - Returns filtered data + aggregates in one call
#     Handles all filtering logic in backend, returns processed data + aggregates
#     """
#     # Handle CORS preflight request
#     if request.method == 'OPTIONS':
#         response = make_response()
#         response.headers.add('Access-Control-Allow-Origin', '*')
#         response.headers.add('Access-Control-Allow-Headers', 'Content-Type')
#         response.headers.add('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
#         return response
    
#     try:
#         # Get filters from request (support both GET and POST)
#         if request.method == 'POST':
#             filters = request.get_json() or {}
#         else:
#             filters = dict(request.args)
        
#         print(f"📥 Received filters: {filters}")
        
#         connection = get_db_connection()
#         if not connection:
#             return jsonify({
#                 'success': False,
#                 'error': 'Database connection failed'
#             }), 500
        
#         cursor = connection.cursor(dictionary=True)
        
#         # Build dynamic WHERE clause based on filters
#         where_clause, filter_params = _build_filter_conditions(filters)
        
#         # MAIN QUERY: Get filtered data with all calculations
#         main_query = f"""
#         SELECT 
#             Txn_Source,
#             Txn_Type,
#             Txn_RefNo,
#             Txn_Machine,
#             Txn_MID,
#             Txn_Date,
#             Cloud_Payment,
#             Cloud_Refund,
#             Cloud_MRefund,
#             Paytm_Payment,
#             Paytm_Refund,
#             Phonepe_Payment,
#             Phonepe_Refund,
#             VMSMoney_Payment,
#             VMSMoney_Refund,
#             Card_Payment,
#             Card_Refund,
#             Sodexo_Payment,
#             Sodexo_Refund,
#             HDFC_Payment,
#             HDFC_Refund,
#             CASH_Payment,
#             -- Backend-calculated totals
#             (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) AS Cloud_Total,
#             (COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0) + 
#              COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0) + 
#              COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
#              COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
#              COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
#              COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
#              COALESCE(CASH_Payment, 0)) AS Gateway_Total,
#             -- Backend-calculated status
#             CASE 
#                 WHEN (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) = 
#                      (COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0) + 
#                       COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0) + 
#                       COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
#                       COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
#                       COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
#                       COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
#                       COALESCE(CASH_Payment, 0))
#                 THEN 'PERFECT_MATCH'
#                 ELSE 'INVESTIGATE'
#             END AS Reconciliation_Status
#         FROM Recon_Summary
#         {where_clause}
#         ORDER BY Txn_Date DESC, Txn_RefNo
#         LIMIT 1000
#         """
        
#         print(f"🔍 Executing query: {main_query}")
#         print(f"📊 With parameters: {filter_params}")
        
#         # Execute main query
#         cursor.execute(main_query, filter_params)
#         filtered_data = cursor.fetchall()
        
#         print(f"✅ Found {len(filtered_data)} records")
        
#         # AGGREGATES QUERY: Get summary statistics
#         aggregates_query = f"""
#         SELECT 
#             COUNT(*) as total_records,
#             SUM(COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) as total_cloud_amount,
#             SUM(COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0) + 
#                 COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0) + 
#                 COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
#                 COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
#                 COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
#                 COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
#                 COALESCE(CASH_Payment, 0)) as total_gateway_amount,
#             SUM(CASE 
#                 WHEN (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) = 
#                      (COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0) + 
#                       COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0) + 
#                       COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
#                       COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
#                       COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
#                       COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
#                       COALESCE(CASH_Payment, 0))
#                 THEN 1 ELSE 0 
#             END) as matched_records,
#             SUM(CASE 
#                 WHEN (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) != 
#                      (COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0) + 
#                       COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0) + 
#                       COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
#                       COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
#                       COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
#                       COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
#                       COALESCE(CASH_Payment, 0))
#                 THEN 1 ELSE 0 
#             END) as mismatched_records
#         FROM Recon_Summary
#         {where_clause}
#         """
        
#         cursor.execute(aggregates_query, filter_params)
#         aggregates_result = cursor.fetchone()
        
#         # Calculate derived metrics
#         total_records = aggregates_result['total_records'] or 0
#         matched_records = aggregates_result['matched_records'] or 0
#         total_cloud = float(aggregates_result['total_cloud_amount'] or 0)
#         total_gateway = float(aggregates_result['total_gateway_amount'] or 0)
        
#         match_percentage = (matched_records / total_records * 100) if total_records > 0 else 0
#         amount_difference = total_cloud - total_gateway
        
#         print(f"📈 Aggregates: {total_records} records, {matched_records} matches, {match_percentage:.1f}% match rate")
        
#         # Convert dates for JSON serialization
#         for record in filtered_data:
#             if record.get('Txn_Date'):
#                 if hasattr(record['Txn_Date'], 'strftime'):
#                     record['Txn_Date'] = record['Txn_Date'].strftime('%Y-%m-%d')
#                 else:
#                     record['Txn_Date'] = str(record['Txn_Date'])
        
#         cursor.close()
#         connection.close()
        
#         # Return everything the frontend needs
#         response_data = {
#             'success': True,
#             'data': {
#                 'filtered_records': filtered_data,
#                 'aggregates': {
#                     'total_records': total_records,
#                     'total_cloud_amount': total_cloud,
#                     'total_gateway_amount': total_gateway,
#                     'matched_records': matched_records,
#                     'mismatched_records': aggregates_result['mismatched_records'] or 0,
#                     'match_percentage': round(match_percentage, 2),
#                     'amount_difference': amount_difference
#                 },
#                 'filters_applied': filters,
#                 'timestamp': datetime.now().isoformat()
#             }
#         }
        
#         print(f"✅ Returning response with {len(filtered_data)} records")
#         return jsonify(response_data)
        
#     except Error as e:
#         print(f"❌ Database error: {e}")
#         return jsonify({
#             'success': False,
#             'error': f'Database error: {str(e)}'
#         }), 500
#     except Exception as e:
#         print(f"❌ Server error: {e}")
#         return jsonify({
#             'success': False,
#             'error': f'Server error: {str(e)}'
#         }), 500
# # ====================================================================
# # 2. HELPER FUNCTION: Build filter conditions
# # ====================================================================

# def _build_filter_conditions(filters):
#     """Build WHERE clause and parameters from filter dictionary"""
#     where_conditions = []
#     params = []
    
#     # Date range filters
#     if filters.get('start_date'):
#         where_conditions.append("Txn_Date >= %s")
#         params.append(filters['start_date'])
    
#     if filters.get('end_date'):
#         where_conditions.append("Txn_Date <= %s")
#         params.append(filters['end_date'])
    
#     # Text search filters
#     if filters.get('search'):
#         search_condition = """(
#             Txn_RefNo LIKE %s OR 
#             Txn_Machine LIKE %s OR 
#             Txn_MID LIKE %s OR 
#             Txn_Source LIKE %s OR 
#             Txn_Type LIKE %s
#         )"""
#         where_conditions.append(search_condition)
#         search_param = f"%{filters['search']}%"
#         params.extend([search_param] * 5)
    
#     # Specific field filters
#     if filters.get('txn_refno'):
#         where_conditions.append("Txn_RefNo LIKE %s")
#         params.append(f"%{filters['txn_refno']}%")
    
#     if filters.get('txn_machine'):
#         where_conditions.append("Txn_Machine LIKE %s")
#         params.append(f"%{filters['txn_machine']}%")
    
#     if filters.get('txn_mid'):
#         where_conditions.append("Txn_MID LIKE %s")
#         params.append(f"%{filters['txn_mid']}%")
    
#     if filters.get('txn_source'):
#         where_conditions.append("Txn_Source LIKE %s")
#         params.append(f"%{filters['txn_source']}%")
    
#     # Dropdown filters
#     if filters.get('txn_type') and filters['txn_type'].lower() not in ['all', '']:
#         where_conditions.append("Txn_Type = %s")
#         params.append(filters['txn_type'])
    
#     # Reconciliation status filter
#     if filters.get('status'):
#         if filters['status'].lower() == 'perfect match':
#             where_conditions.append("""
#                 (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) = 
#                 (COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0) + 
#                  COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0) + 
#                  COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
#                  COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
#                  COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
#                  COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
#                  COALESCE(CASH_Payment, 0))
#             """)
#         elif filters['status'].lower() == 'mismatch':
#             where_conditions.append("""
#                 (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) != 
#                 (COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0) + 
#                  COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0) + 
#                  COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
#                  COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
#                  COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
#                  COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
#                  COALESCE(CASH_Payment, 0))
#             """)
    
#     # Amount range filters
#     if filters.get('min_amount'):
#         where_conditions.append("""
#             (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) >= %s
#         """)
#         params.append(float(filters['min_amount']))
    
#     if filters.get('max_amount'):
#         where_conditions.append("""
#             (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) <= %s
#         """)
#         params.append(float(filters['max_amount']))
    
#     # Payment method filters
#     if filters.get('payment_method') and filters['payment_method'].lower() not in ['all', '']:
#         method = filters['payment_method']
#         if method == 'Paytm':
#             where_conditions.append("(Paytm_Payment > 0 OR Paytm_Refund > 0)")
#         elif method == 'PhonePe':
#             where_conditions.append("(Phonepe_Payment > 0 OR Phonepe_Refund > 0)")
#         elif method == 'VMSMoney':
#             where_conditions.append("(VMSMoney_Payment > 0 OR VMSMoney_Refund > 0)")
#         elif method == 'Card':
#             where_conditions.append("(Card_Payment > 0 OR Card_Refund > 0)")
#         elif method == 'Sodexo':
#             where_conditions.append("(Sodexo_Payment > 0 OR Sodexo_Refund > 0)")
#         elif method == 'HDFC':
#             where_conditions.append("(HDFC_Payment > 0 OR HDFC_Refund > 0)")
#         elif method == 'Cash':
#             where_conditions.append("CASH_Payment > 0")
    
#     # Build final WHERE clause
#     if where_conditions:
#         where_clause = " WHERE " + " AND ".join(where_conditions)
#     else:
#         where_clause = ""
    
#     return where_clause, params

# # ====================================================================
# # 3. QUICK STATUS CHECK API
# # ====================================================================

# @app.route('/api/filter/status', methods=['GET'])
# def filter_status():
#     """Quick API to get basic counts without full data"""
#     try:
#         connection = get_db_connection()
#         if not connection:
#             return jsonify({'success': False, 'error': 'Database connection failed'}), 500
        
#         cursor = connection.cursor(dictionary=True)
        
#         # Quick count query
#         status_query = """
#         SELECT 
#             COUNT(*) as total_records,
#             SUM(CASE 
#                 WHEN (COALESCE(Cloud_Payment, 0) + COALESCE(Cloud_Refund, 0)) = 
#                      (COALESCE(Paytm_Payment, 0) - COALESCE(Paytm_Refund, 0) + 
#                       COALESCE(Phonepe_Payment, 0) - COALESCE(Phonepe_Refund, 0) + 
#                       COALESCE(VMSMoney_Payment, 0) + COALESCE(VMSMoney_Refund, 0) + 
#                       COALESCE(Card_Payment, 0) + COALESCE(Card_Refund, 0) + 
#                       COALESCE(Sodexo_Payment, 0) + COALESCE(Sodexo_Refund, 0) + 
#                       COALESCE(HDFC_Payment, 0) + COALESCE(HDFC_Refund, 0) + 
#                       COALESCE(CASH_Payment, 0))
#                 THEN 1 ELSE 0 
#             END) as matched_records
#         FROM Recon_Summary
#         """
        
#         cursor.execute(status_query)
#         result = cursor.fetchone()
        
#         total = result['total_records'] or 0
#         matched = result['matched_records'] or 0
#         match_percentage = (matched / total * 100) if total > 0 else 0
        
#         cursor.close()
#         connection.close()
        
#         return jsonify({
#             'success': True,
#             'status': {
#                 'total_records': total,
#                 'matched_records': matched,
#                 'mismatched_records': total - matched,
#                 'match_percentage': round(match_percentage, 2)
#             }
#         })
        
#     except Exception as e:
#         return jsonify({'success': False, 'error': str(e)}), 500

# # ==================== Additional Endpoints for Flutter Compatibility ====================

# @app.route('/delete-file', methods=['DELETE'])
# def delete_file():
#     """
#     Delete uploaded file (optional functionality)
#     """
#     try:
#         filename = request.json.get('filename')
#         if not filename:
#             return jsonify({'status': 'error', 'error': 'Filename required'}), 400
        
#         file_path = os.path.join(app.config['UPLOAD_FOLDER'], secure_filename(filename))
        
#         if os.path.exists(file_path):
#             os.remove(file_path)
#             return jsonify({
#                 'status': 'success',
#                 'message': f'File {filename} deleted successfully'
#             })
#         else:
#             return jsonify({'status': 'error', 'error': 'File not found'}), 404
            
#     except Exception as e:
#         return jsonify({'status': 'error', 'error': f'Delete failed: {str(e)}'}), 500

# @app.route('/run_all_script', methods=['POST'])
# def run_all_script():
#     """
#     Alternative endpoint name for starting processing
#     """
#     return start_processing()

# # Error handlers
# @app.errorhandler(413)
# def too_large(e):
#     return jsonify({'status': 'error', 'error': 'File too large. Maximum size is 100MB.'}), 413

# @app.errorhandler(404)
# def not_found(e):
#     return jsonify({'status': 'error', 'error': 'Endpoint not found'}), 404

# @app.errorhandler(500)
# def internal_error(e):
#     return jsonify({'status': 'error', 'error': 'Internal server error'}), 500

# if __name__ == '__main__':
#     # Ensure upload directory exists
#     os.makedirs(UPLOAD_FOLDER, exist_ok=True)
    
#     # Run the Flask app
#     app.run(
#         host='0.0.0.0',
#         port=5000,
#         debug=True,
#         threaded=True
#     )
