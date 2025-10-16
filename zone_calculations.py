import pandas as pd
from datetime import datetime, timedelta
from flask import jsonify

class ZoneCalculator:
    def __init__(self, excel_path='rfid_log.xlsx', repair_excel_path='C:/Users/TANSAM-2/Downloads/kitkart/kitkart/REPAIR_LOG_LOCAL.xlsx'):
        self.excel_path = excel_path
        self.repair_excel_path = repair_excel_path
        self.zone_mapping = {
            'DOOR SUB': 'DS', 'TRIM B LH': 'TBLH', 'TRIM B RH': 'TBRH',
            'TRIM A LH': 'TALH', 'TRIM A RH': 'TARH', 'CHASSIS TRIM': 'CT'
        }
    
    def load_and_prepare_data(self):
        """Load and prepare data from both Excel files"""
        try:
            # Load main data
            df = pd.read_excel(self.excel_path)
            
            # Load repair data
            df_repair_extra = pd.read_excel(self.repair_excel_path)
            df_repair_extra.columns = [col.strip() for col in df_repair_extra.columns]
            
            # Process repair data
            df_repair_extra['zone'] = df_repair_extra['zone'].str.strip().map(self.zone_mapping)
            df_repair_extra = df_repair_extra.dropna(subset=['zone'])
            df_repair_extra['trolley number'] = df_repair_extra['trolley number'].astype(str).str.zfill(2)
            df_repair_extra['Trolley Name'] = df_repair_extra['zone'] + df_repair_extra['trolley number']
            df_repair_extra.rename(columns={'concern': 'Check Point'}, inplace=True)
            df_repair_extra['TPM Category'] = 'Repair'
            
            # Handle completion time
            if 'completion time' in df_repair_extra.columns:
                df_repair_extra['completion time'] = pd.to_datetime(df_repair_extra['completion time'], errors='coerce')
                df_repair_extra['Exit Date'] = df_repair_extra['completion time'].dt.normalize()
                df_repair_extra['Exit Time'] = df_repair_extra['completion time'].dt.time
            
            # Add missing columns
            for col in ['Previous Completed Date', 'Due Date', 'Entry Date', 'Entry Time', 'Exit Date', 'Exit Time', 'UID', 'Concern']:
                if col not in df_repair_extra.columns:
                    df_repair_extra[col] = pd.NaT if 'Date' in col or 'Time' in col else None
            
            # Merge data
            df = pd.concat([df, df_repair_extra], ignore_index=True)
            
            # Clean date columns
            date_columns = ['Previous Completed Date', 'Due Date', 'Entry Date', 'Exit Date']
            for col in date_columns:
                df[col] = pd.to_datetime(df[col], errors='coerce')
            
            # Extract trolley type (zone)
            df['Trolley Type'] = df['Trolley Name'].str.replace(r'\d+', '', regex=True).str.strip()
            
            return df
            
        except Exception as e:
            raise Exception(f"Error loading data: {str(e)}")
    
    def get_all_zones(self):
        """Get list of all zones with basic info"""
        try:
            df = self.load_and_prepare_data()
            zones = df['Trolley Type'].unique().tolist()
            zones = [zone for zone in zones if zone and pd.notna(zone)]
            
            zones_info = []
            for zone in zones:
                zone_data = df[df['Trolley Type'] == zone]
                total_trolleys = zone_data['Trolley Name'].nunique()
                
                zones_info.append({
                    'name': zone,
                    'total_trolleys': total_trolleys
                })
            
            return zones_info
            
        except Exception as e:
            print(f"Error in get_all_zones: {str(e)}")
            return []
    
    def get_zone_trolley_history(self, zone):
    
        try:
            df = self.load_and_prepare_data()
            
            # Filter for the specific zone
            zone_data = df[df['Trolley Type'] == zone].copy()
            
            # Get all trolleys in this zone
            all_trolleys = zone_data['Trolley Name'].unique().tolist()
            all_trolleys.sort()
            
            trolley_history = []
            
            for trolley in all_trolleys:
                trolley_data = zone_data[zone_data['Trolley Name'] == trolley].copy()
                
                # EXCLUDE REPAIR RECORDS
                trolley_data = trolley_data[trolley_data['TPM Category'].str.lower() != 'repair']
                
                # If no records left after filtering, skip this trolley or handle accordingly
                if trolley_data.empty:
                    continue
                    
                # Sort by Exit Date to get chronological history
                trolley_data = trolley_data.sort_values('Exit Date', na_position='first')
                
                # Get the latest complete check
                complete_checks = trolley_data[trolley_data['TPM Category'].str.lower() == 'complete check']
                latest_complete_check = complete_checks['Exit Date'].max() if not complete_checks.empty else None
                
                # Get the latest primary check
                primary_checks = trolley_data[trolley_data['TPM Category'].str.lower() == 'primary check']
                latest_primary_check = primary_checks['Exit Date'].max() if not primary_checks.empty else None
                
                # GET THE DUE DATE FROM EXCEL DATA
                if 'Due Date' in trolley_data.columns:
                    # Get the due date from the latest record, handle NaT values
                    next_due_date = trolley_data['Due Date'].iloc[-1] if not trolley_data.empty else None
                else:
                    # Fallback to calculation if Due Date column doesn't exist
                    next_due_date = self._calculate_next_due_date(latest_complete_check, latest_primary_check)
                
                # Determine current status
                current_status = self._get_current_status(latest_complete_check, latest_primary_check)
                
                # Prepare history records
                history_records = []
                for _, record in trolley_data.iterrows():
                    # Safe date formatting function
                    def safe_strftime(date_value):
                        if pd.isna(date_value) or date_value is None:
                            return 'N/A'
                        try:
                            return date_value.strftime('%Y-%m-%d')
                        except:
                            return 'N/A'
                    
                    history_records.append({
                        'check_type': record['TPM Category'],
                        'check_date': safe_strftime(record['Exit Date']),
                        'check_point': record['Check Point'] if pd.notna(record['Check Point']) else 'N/A',
                        'due_date': safe_strftime(record.get('Due Date')) if 'Due Date' in record else 'N/A',
                        'status': 'Completed' if pd.notna(record['Exit Date']) else 'Pending'
                    })
                
                # Safe formatting for the main trolley info
                def safe_date_format(date_value, default='Never'):
                    if pd.isna(date_value) or date_value is None:
                        return default
                    try:
                        return date_value.strftime('%Y-%m-%d')
                    except:
                        return default
                
                trolley_history.append({
                    'trolley_name': trolley,
                    'current_status': current_status,
                    'last_complete_check': safe_date_format(latest_complete_check),
                    'last_primary_check': safe_date_format(latest_primary_check),
                    'next_due_date': safe_date_format(next_due_date, 'N/A'),
                    'history': history_records,
                    'total_checks': len(history_records)
                })
            
            return {
                'zone': zone,
                'total_trolleys': len(all_trolleys),
                'trolley_history': trolley_history,
                'generated_date': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
            }
            
        except Exception as e:
            return {'error': f"Error getting zone trolley history: {str(e)}"}
        
    def _get_current_status(self, latest_complete_check, latest_primary_check):
        """Determine current status based on completion dates"""
        current_date = datetime.now()
        
        if latest_complete_check:
            # Check if complete check was within 90 days ±7 days
            days_since_complete = (current_date - latest_complete_check).days
            if 83 <= days_since_complete <= 97:  # 90 days ±7 days
                return "Complete Check Due"
            elif days_since_complete > 97:
                return "Overdue - Complete Check"
            else:
                return "Completed"
        
        elif latest_primary_check:
            # Check if primary check was within 90 days ±7 days
            days_since_primary = (current_date - latest_primary_check).days
            if 83 <= days_since_primary <= 97:  # 90 days ±7 days
                return "Primary Check Due"
            elif days_since_primary > 97:
                return "Overdue - Primary Check"
            else:
                return "Primary Completed"
        
        else:
            return "No Checks Completed"
    
    def _calculate_next_due_date(self, latest_complete_check, latest_primary_check):
        """Calculate next due date based on last completion"""
        if latest_complete_check:
            return latest_complete_check + timedelta(days=90)
        elif latest_primary_check:
            return latest_primary_check + timedelta(days=90)
        else:
            return None
    
    
    def get_trolley_detailed_history(self, zone, trolley_name):
    
        try:
            df = self.load_and_prepare_data()
            
            # Filter for specific trolley
            trolley_data = df[
                (df['Trolley Type'] == zone) & 
                (df['Trolley Name'] == trolley_name)
            ].copy()
            
            # Sort by date (oldest first for proper calculation)
            trolley_data = trolley_data.sort_values('Exit Date', ascending=True)
            
            detailed_history = []
            previous_date = None
            
            for _, record in trolley_data.iterrows():
                check_date = record['Exit Date']
                
                # Calculate days difference from previous check
                if previous_date is not None and pd.notna(check_date) and pd.notna(previous_date):
                    days_difference = (check_date - previous_date).days
                else:
                    days_difference = None
                
                # Update previous_date for next iteration
                if pd.notna(check_date):
                    previous_date = check_date
                
                # Safely handle time conversion
                exit_time = record.get('Exit Time')
                if pd.notna(exit_time):
                    try:
                        if isinstance(exit_time, str):
                            time_str = exit_time
                        else:
                            time_str = exit_time.strftime('%H:%M:%S')
                    except:
                        time_str = 'N/A'
                else:
                    time_str = 'N/A'
                
                # Safely handle other fields
                check_point = record.get('Check Point', 'N/A')
                technician = record.get('UID', 'N/A')
                concern = record.get('Concern', 'N/A')
                
                detailed_history.append({
                    'check_type': record['TPM Category'] if pd.notna(record['TPM Category']) else 'Unknown',
                    'check_date': check_date.strftime('%Y-%m-%d') if pd.notna(check_date) else 'N/A',
                    'check_time': time_str,
                    'check_point': str(check_point) if pd.notna(check_point) else 'N/A',
                    'days_difference': days_difference,
                    'technician': str(technician) if pd.notna(technician) else 'N/A',
                    'concern': str(concern) if pd.notna(concern) else 'N/A'
                })
            
            # Don't reverse - keep oldest first so "First Check" appears at the bottom
            return {
                'zone': zone,
                'trolley_name': trolley_name,
                'detailed_history': detailed_history,
                'total_records': len(detailed_history)
            }
            
        except Exception as e:
            print(f"Detailed error in get_trolley_detailed_history: {str(e)}")
            return {'error': f"Error getting trolley detailed history: {str(e)}"}
            
        
    def _get_check_status(self, check_date, check_type):
        
        if pd.isna(check_date):
            return {'status': 'Pending', 'days_difference': None}
        
        current_date = datetime.now()
        
        try:
            days_difference = (current_date - check_date).days
        except:
            days_difference = None
        
        if days_difference is None:
            return {'status': 'Completed', 'days_difference': None}
        
        # Convert check_type to string and lowercase for comparison
        check_type_str = str(check_type).lower() if check_type else ''
        
        # Calculate how many days have passed since the check
        days_since_check = days_difference
        
        # For display, we show days since check
        display_days = days_since_check
        
        # Determine status based on days since check and check type
        if 'complete check' in check_type_str:
            if days_since_check <= 82:
                return {'status': 'Completed', 'days_difference': display_days}
            elif 83 <= days_since_check <= 97:
                return {'status': 'Complete Check Due', 'days_difference': display_days}
            else:  # days_since_check > 97
                return {'status': 'Complete Check Overdue', 'days_difference': display_days}
        
        elif 'primary check' in check_type_str:
            if days_since_check <= 82:
                return {'status': 'Primary Completed', 'days_difference': display_days}
            elif 83 <= days_since_check <= 97:
                return {'status': 'Primary Check Due', 'days_difference': display_days}
            else:  # days_since_check > 97
                return {'status': 'Primary Check Overdue', 'days_difference': display_days}
        
        else:  # For repair or other types
            return {'status': 'Completed', 'days_difference': display_days}
# Create global instance
zone_calculator = ZoneCalculator()

# Flask route examples (add these to your Flask app)
"""
@app.route('/zones')
def get_zones():
    zones = zone_calculator.get_all_zones()
    return jsonify(zones)

@app.route('/zone/<zone_name>')
def get_zone_history(zone_name):
    history = zone_calculator.get_zone_trolley_history(zone_name)
    return jsonify(history)

@app.route('/zone/<zone_name>/trolley/<trolley_name>')
def get_trolley_history(zone_name, trolley_name):
    history = zone_calculator.get_trolley_detailed_history(zone_name, trolley_name)
    return jsonify(history)
"""