import streamlit as st
from snowflake.snowpark.context import get_active_session
from snowflake.snowpark.functions import col
import pandas as pd
import os
from pathlib import Path
import uuid
import json

# Page configuration
st.set_page_config(
    page_title="Surgeon Roster Dashboard",
    page_icon="",
    layout="wide"
)

# Function to clean column names for display
def clean_column_names(df):
    """Convert column names from SPECIALTY_MAJOR to 'Specialty Major' format"""
    column_mapping = {
        'PROVIDER_PROPER': 'Provider Proper',
        'NPI': 'NPI',
        'EE_TYPE': 'EE Type',
        'PRACTICE': 'Practice',
        'STATUS': 'Status',
        'INSTITUTE_LEVEL': 'Institute Level',
        'SPECIALTY_MAJOR': 'Specialty Major',
        'SPECIALTY_MINOR': 'Specialty Minor',
        'CORE_PHYSICIAN': 'Core Physician',
        'RAMPING_PHYSICIANS': 'Ramping Physician',
        'BD_WATCH_LIST': 'BD Watch List',
        'RG_WATCH_LIST': 'RG Watch List',
        'CP_WATCH_LIST': 'CP Watch List',
        'CAJR_FLAG': 'CAJR Flag',
        'GROWTH_PRIORITY_FLAG': 'Growth Priority Flag',
        'ONBOARDING_FLAG': 'Onboarding Flag',
        'Created_DT_TM': 'Created Date',
        'Updated_DT_TM': 'Updated Date'
    }
    
    df_display = df.copy()
    df_display.columns = [column_mapping.get(col, col.replace('_', ' ').title()) for col in df_display.columns]
    return df_display

# Load dropdown options from Excel file
@st.cache_data
def load_dropdown_options():
    """Load dropdown options from Excel file"""
    excel_file = Path("GLR_Surgeon_Roster 11 1.xlsx")
    if not excel_file.exists():
        return {}
    
    try:
        df = pd.read_excel(excel_file)
        return {
            'EE_TYPE': sorted([str(x).strip() for x in df['EE Type'].dropna().unique() if pd.notna(x) and str(x).strip() != '']),
            'PRACTICE': sorted([str(x).strip() for x in df['Practice'].dropna().unique() if pd.notna(x) and str(x).strip() != '']),
            'STATUS': sorted([str(x).strip() for x in df['Status'].dropna().unique() if pd.notna(x) and str(x).strip() != '']),
            'INSTITUTE_LEVEL': sorted([str(x).strip() for x in df['Institute Level'].dropna().unique() if pd.notna(x) and str(x).strip() != '']),
            'SPECIALTY_MAJOR': sorted([str(x).strip() for x in df['Specialty Major'].dropna().unique() if pd.notna(x) and str(x).strip() != '']),
            'SPECIALTY_MINOR': sorted([str(x).strip() for x in df['Specialty Minor'].dropna().unique() if pd.notna(x) and str(x).strip() != '']),
            'RAMPING_PHYSICIANS': sorted([str(x).strip() for x in df['Ramping Physicians'].dropna().unique() if pd.notna(x) and str(x).strip() != ''])
        }
    except Exception as e:
        st.warning(f"Could not load dropdown options from Excel: {e}")
        return {}

FORM_COLUMNS = [
    'PROVIDER_PROPER',
    'NPI',
    'EE_TYPE',
    'PRACTICE',
    'STATUS',
    'INSTITUTE_LEVEL',
    'SPECIALTY_MAJOR',
    'SPECIALTY_MINOR',
    'CORE_PHYSICIAN',
    'RAMPING_PHYSICIANS',
    'BD_WATCH_LIST',
    'RG_WATCH_LIST',
    'CP_WATCH_LIST',
    'CAJR_FLAG',
    'GROWTH_PRIORITY_FLAG',
    'ONBOARDING_FLAG'
]

TIMESTAMP_COLUMNS = ['CREATED_DT_TM', 'UPDATED_DT_TM']
DISPLAY_COLUMNS = FORM_COLUMNS + TIMESTAMP_COLUMNS

# Columns to explicitly exclude from display
EXCLUDED_COLUMNS = [
    'SUBSPECIALTY',
    'SPECIALTY',
    'FOURPLUS1',
    'INSTITUTE_FOURPLUS1',
    'SPECIALTY_BD_REMAP',
    'Q',
    'HIN',
    'LAG',
    'FUTURE_STATUS',
    'FUTURE_STATUS_2',
    'BD_WATCH_LIST'
]

# Initialize session
@st.cache_resource
def get_session():
    try:
        return get_active_session()
    except:
        st.error("Unable to establish Snowflake session. Please ensure you're running this in Snowflake.")
        st.stop()

session = get_session()

# Table names
TABLE_NAME = "ACCESS.CAFACGLR.FAC_GLR_SURGEONROSTER"
AUDIT_EVENT_TABLE = "ACCESS.CAFACGLR.SURGEON_ROSTER_AUDIT_EVENT"
AUDIT_FIELD_TABLE = "ACCESS.CAFACGLR.SURGEON_ROSTER_AUDIT_FIELD"

# Institute to Specialty Mapping
# Maps each institute to the valid specialties that can be selected for that institute
INSTITUTE_SPECIALTY_MAPPING = {
    'Cardiovascular': ['Cardiology', 'Open Heart', 'Other', 'Thoracic', 'Vascular'],
    'Digestive': ['Bariatrics', 'Digestive', 'Gastroenterology'],
    'General Surgery': ['General Surgery'],
    'Neurosciences': ['Neuro / Spine'],
    'Oncology': ['Breast', 'Gyn/Onc', 'Melanoma / Breast', 'Oncology', 'Surg Onc'],
    'Orthopedics': ['Ortho / Spine', 'Orthopedics', 'Podiatry', 'Sports Medicine'],
    'Other': ['ENT', 'Ophthalmology', 'Oral/Dental', 'Other', 'Pediatrics', 'Physician Medicine & Rehab', 'Plastic', 'Pulmonary', 'Wound'],
    'Pain Management': ['Pain Mgmt'],
    'Urology': ['Urology'],
    'Womans': ['Gynecology', 'OBGYN', 'Urogynecology']
}

# Helper function to get current user
def get_current_user():
    """Get the current Snowflake user OPID"""
    try:
        result = session.sql("SELECT CURRENT_USER()").collect()
        return result[0][0] if result else "UNKNOWN"
    except Exception as e:
        st.error(f"Error getting current user: {str(e)}")
        return "UNKNOWN"

# Helper function to get Streamlit session ID
def get_streamlit_session_id():
    """Get Streamlit session ID"""
    try:
        # Streamlit doesn't expose session ID directly, so we'll use a hash of the session state
        return str(hash(str(st.session_state.get('_session_id', id(st.session_state)))))
    except:
        return None

# Helper function to generate unique audit event ID
def generate_audit_event_id():
    """Generate a unique audit event ID"""
    return str(uuid.uuid4())

# Helper function to get value type for audit
def get_value_type(value):
    """Determine the type of a value for audit purposes"""
    if value is None:
        return "NULL"
    elif isinstance(value, bool):
        return "BOOLEAN"
    elif isinstance(value, (int, float)):
        return "NUMBER"
    else:
        return "STRING"

# Helper function to create audit event
def create_audit_event(action_type, target_npi, target_provider_proper, changed_by, session_id=None):
    """
    Create an audit event record in SURGEON_ROSTER_AUDIT_EVENT.
    
    This must be called FIRST before creating any audit field records.
    Returns the AUDIT_EVENT_ID which is used to link field records via foreign key.
    
    RELATIONSHIP:
    - One event per save/change (INSERT/UPDATE/DELETE)
    - Multiple field records can reference the same event via AUDIT_EVENT_ID
    - Foreign key constraint (FK_AUDIT_FIELD_EVENT) enforces referential integrity
    """
    try:
        audit_event_id = generate_audit_event_id()
        app_name = 'surgeon_roster_streamlit'
        
        target_npi_str = str(target_npi) if target_npi else None
        target_provider_escaped = target_provider_proper.replace("'", "''") if target_provider_proper else None
        
        session.sql(f"""
            INSERT INTO {AUDIT_EVENT_TABLE} (
                AUDIT_EVENT_ID,
                EVENT_TS,
                ACTION_TYPE,
                TARGET_NPI,
                TARGET_PROVIDER_PROPER,
                CHANGED_BY,
                APP_NAME,
                SESSION_ID
            ) VALUES (
                '{audit_event_id}',
                CURRENT_TIMESTAMP(),
                '{action_type}',
                {f"'{target_npi_str}'" if target_npi_str else "NULL"},
                {f"'{target_provider_escaped}'" if target_provider_escaped else "NULL"},
                '{changed_by}',
                '{app_name}',
                {f"'{session_id}'" if session_id else "NULL"}
            )
        """).collect()
        
        return audit_event_id
    except Exception as e:
        st.error(f"Error creating audit event: {str(e)}")
        return None

# Helper function to create audit field record
def create_audit_field(audit_event_id, field_name, old_value, new_value):
    """
    Create an audit field record in SURGEON_ROSTER_AUDIT_FIELD.
    
    This must be called AFTER create_audit_event() with the returned AUDIT_EVENT_ID.
    
    RELATIONSHIP:
    - Links to SURGEON_ROSTER_AUDIT_EVENT via AUDIT_EVENT_ID (foreign key)
    - One field record per changed field
    - All fields from the same save use the same AUDIT_EVENT_ID
    - Composite primary key (AUDIT_EVENT_ID, FIELD_NAME) ensures uniqueness
    
    Example: Changing Practice & Status in one save = 1 event + 2 field records
    """
    try:
        if not audit_event_id:
            st.warning(f"Skipping audit field creation for {field_name}: No audit_event_id provided")
            return
        
        # Verify the audit event exists (foreign key constraint will enforce this, but we check first for better error messages)
        try:
            event_check = session.sql(f"""
                SELECT AUDIT_EVENT_ID 
                FROM {AUDIT_EVENT_TABLE} 
                WHERE AUDIT_EVENT_ID = '{audit_event_id}'
            """).to_pandas()
            if event_check.empty:
                st.error(f"Cannot create audit field for {field_name}: Audit event {audit_event_id} does not exist. Event must be created first.")
                return
        except Exception as check_error:
            st.warning(f"Could not verify audit event exists: {str(check_error)}. Proceeding anyway - foreign key constraint will enforce.")
        
        value_type = get_value_type(new_value if new_value is not None else old_value)
        
        # Escape field_name in case it contains special characters
        field_name_escaped = str(field_name).replace("'", "''")
        
        # Handle VARIANT type for OLD_VALUE and NEW_VALUE
        # Snowflake doesn't allow CAST/::VARIANT in VALUES clauses
        # Solution: Use INSERT...SELECT with PARSE_JSON (works in SELECT, not VALUES)
        def format_variant_value_for_select(value):
            """Format a value for PARSE_JSON in SELECT statement"""
            if value is None:
                return "NULL"
            else:
                # Use json.dumps() to properly serialize the value to JSON string
                json_str = json.dumps(value)
                # Escape single quotes for SQL string literal (double them)
                sql_safe_json = json_str.replace("'", "''")
                # Use PARSE_JSON in SELECT (allowed, unlike in VALUES)
                return f"PARSE_JSON('{sql_safe_json}')"
        
        old_value_formatted = format_variant_value_for_select(old_value)
        new_value_formatted = format_variant_value_for_select(new_value)
        
        # Insert into the audit_field table using SELECT instead of VALUES
        # This allows us to use PARSE_JSON which works in SELECT but not VALUES
        # 
        # RELATIONSHIP ENFORCEMENT:
        # - Foreign key constraint (FK_AUDIT_FIELD_EVENT) ensures AUDIT_EVENT_ID exists in SURGEON_ROSTER_AUDIT_EVENT
        # - Composite primary key (AUDIT_EVENT_ID, FIELD_NAME) ensures uniqueness per field per event
        # - All fields from the same save/change use the same AUDIT_EVENT_ID
        # - Flow: 1) Create event first, 2) Then create field records using the same event_id
        query = f"""
            INSERT INTO {AUDIT_FIELD_TABLE} (
                AUDIT_EVENT_ID,
                FIELD_NAME,
                OLD_VALUE,
                NEW_VALUE,
                VALUE_TYPE
            )
            SELECT
                '{audit_event_id}',
                '{field_name_escaped}',
                {old_value_formatted},
                {new_value_formatted},
                '{value_type}'
        """
        
        try:
            result = session.sql(query).collect()
            # Verify the insert was successful
            if result is None:
                st.warning(f"Warning: Audit field insert for {field_name} returned no result")
        except Exception as insert_error:
            error_msg = f"Failed to insert audit field for {field_name} with event_id {audit_event_id}: {str(insert_error)}"
            # Check if it's a foreign key constraint violation
            error_str = str(insert_error).lower()
            if "foreign key" in error_str or "fk_audit_field_event" in error_str or "does not exist" in error_str:
                st.error(f"Foreign key violation: {error_msg}")
                st.error(f"The audit event {audit_event_id} must exist in {AUDIT_EVENT_TABLE} before creating field records.")
                st.error("This indicates the event was not created successfully. Check audit event creation.")
            else:
                st.error(error_msg)
            # Don't raise - allow other fields to be created
            return
    except Exception as e:
        st.error(f"Error creating audit field for {field_name}: {str(e)}")
        import traceback
        st.error(f"Traceback: {traceback.format_exc()}")

# Helper function to normalize institute name for matching
def normalize_institute_name(institute_name):
    """Normalize institute name for matching (case-insensitive, strip whitespace)"""
    if not institute_name:
        return ""
    return institute_name.strip()

# Helper function to get specialties for an institute
def get_specialties_for_institute(institute_level):
    """Get list of specialties that belong to the selected institute"""
    if not institute_level or institute_level.strip() == "":
        return []
    
    # Normalize the institute name: strip whitespace
    institute_clean = normalize_institute_name(institute_level)
    
    # First try exact match
    if institute_clean in INSTITUTE_SPECIALTY_MAPPING:
        return INSTITUTE_SPECIALTY_MAPPING[institute_clean]
    
    # Try case-insensitive match
    institute_clean_lower = institute_clean.lower()
    for key in INSTITUTE_SPECIALTY_MAPPING.keys():
        if key.lower() == institute_clean_lower:
            return INSTITUTE_SPECIALTY_MAPPING[key]
    
    # If no match found, return empty list
    return []

# Helper function to validate specialty against institute
def validate_specialty_for_institute(institute_level, specialty_major):
    """Validate that the selected specialty belongs to the selected institute"""
    if not institute_level or not specialty_major:
        return True  # Let other validations handle empty values
    
    valid_specialties = get_specialties_for_institute(institute_level)
    return specialty_major.strip() in valid_specialties

# Helper function to get all surgeons
@st.cache_data(ttl=60)
def get_all_surgeons():
    """Fetch all surgeons from the table"""
    try:
        df = session.table(TABLE_NAME).to_pandas()
        return df
    except Exception as e:
        st.error(f"Error fetching data: {str(e)}")
        return pd.DataFrame()

# Helper function to get existing NPIs
def get_existing_npis():
    """Get list of existing NPIs for validation"""
    try:
        df = session.table(TABLE_NAME).select(col("NPI")).to_pandas()
        return set(df["NPI"].dropna().astype(int).tolist())
    except Exception as e:
        st.error(f"Error fetching NPIs: {str(e)}")
        return set()

# Helper function to get unique values for dropdowns
def get_unique_values(column_name):
    """Get unique non-null values from a column for dropdown options"""
    # First try to get from Excel file
    dropdown_options = load_dropdown_options()
    base_options = []
    if column_name in dropdown_options and dropdown_options[column_name]:
        base_options = dropdown_options[column_name]
    
    # Fallback to database values if not in Excel
    if not base_options:
        try:
            df = get_all_surgeons()
            if not df.empty and column_name in df.columns:
                values = df[column_name].dropna().astype(str).unique().tolist()
                base_options = sorted([v for v in values if v and v.strip()])
        except Exception as e:
            pass
    
    # For PRACTICE column, also include newly added practices from session state
    if column_name == "PRACTICE":
        if 'new_practices' not in st.session_state:
            st.session_state.new_practices = []
        # Combine base options with newly added practices
        all_options = list(set(base_options + st.session_state.new_practices))
        return sorted([opt for opt in all_options if opt and opt.strip()])
    
    return base_options

# Helper function to add surgeon
def add_surgeon(surgeon_data):
    """Add a new surgeon to the table"""
    try:
        # Check for duplicate NPI before inserting
        existing_npis = get_existing_npis()
        if surgeon_data["NPI"] in existing_npis:
            st.error(f"NPI {surgeon_data['NPI']} already exists! Cannot add duplicate NPI.")
            return False
        
        # Get current user and session ID for auditing
        current_user = get_current_user()
        session_id = get_streamlit_session_id()
        
        # Get and validate NPI first
        npi_value = surgeon_data.get("NPI")
        if not npi_value:
            st.error("NPI is required and cannot be empty!")
            return False
        
        # Escape single quotes in string values (handle None/empty strings safely)
        provider_proper = (surgeon_data.get("PROVIDER_PROPER") or "").replace("'", "''")
        ee_type = (surgeon_data.get("EE_TYPE") or "").replace("'", "''")
        practice = (surgeon_data.get("PRACTICE") or "").replace("'", "''")
        status = (surgeon_data.get("STATUS") or "").replace("'", "''")
        institute_level = (surgeon_data.get("INSTITUTE_LEVEL") or "").replace("'", "''")
        specialty_major = (surgeon_data.get("SPECIALTY_MAJOR") or "").replace("'", "''")
        specialty_minor = (surgeon_data.get("SPECIALTY_MINOR") or "").replace("'", "''")
        
        # Convert boolean values to SQL boolean format (TRUE/FALSE) with safe defaults
        core_physician_bool = 'TRUE' if surgeon_data.get("CORE_PHYSICIAN", False) else 'FALSE'
        ramping_physicians_bool = 'TRUE' if surgeon_data.get("RAMPING_PHYSICIANS", False) else 'FALSE'
        bd_watch_list_bool = 'TRUE' if surgeon_data.get("BD_WATCH_LIST", False) else 'FALSE'
        rg_watch_list_bool = 'TRUE' if surgeon_data.get("RG_WATCH_LIST", False) else 'FALSE'
        cajr_flag_bool = 'TRUE' if surgeon_data.get("CAJR_FLAG", False) else 'FALSE'
        growth_priority_flag_bool = 'TRUE' if surgeon_data.get("GROWTH_PRIORITY_FLAG", False) else 'FALSE'
        onboarding_flag_bool = 'TRUE' if surgeon_data.get("ONBOARDING_FLAG", False) else 'FALSE'
        
        # Handle CP_WATCH_LIST (VARCHAR - can be HIN, LAG, GLE, BOL, or None)
        cp_watch_list = surgeon_data.get("CP_WATCH_LIST", "None") or "None"
        cp_watch_list_escaped = cp_watch_list.replace("'", "''")
        
        # Insert the surgeon record
        session.sql(f"""
            INSERT INTO {TABLE_NAME} (
                PROVIDER_PROPER, NPI, EE_TYPE, PRACTICE, STATUS,
                INSTITUTE_LEVEL, SPECIALTY_MAJOR, SPECIALTY_MINOR, CORE_PHYSICIAN,
                RAMPING_PHYSICIANS, BD_WATCH_LIST, RG_WATCH_LIST, CP_WATCH_LIST, CAJR_FLAG, GROWTH_PRIORITY_FLAG, 
                ONBOARDING_FLAG, CREATED_DT_TM, UPDATED_DT_TM
            ) VALUES (
                '{provider_proper}', {npi_value}, 
                '{ee_type}', '{practice}',
                '{status}',
                '{institute_level}', '{specialty_major}',
                '{specialty_minor}', {core_physician_bool},
                {ramping_physicians_bool}, {bd_watch_list_bool}, {rg_watch_list_bool},
                '{cp_watch_list_escaped}', {cajr_flag_bool}, {growth_priority_flag_bool},
                {onboarding_flag_bool},
                CURRENT_TIMESTAMP(), CURRENT_TIMESTAMP()
            )
        """).collect()
        
        # Create audit event for INSERT
        audit_event_id = create_audit_event(
            action_type="INSERT",
            target_npi=npi_value,
            target_provider_proper=provider_proper,
            changed_by=current_user,
            session_id=session_id
        )
        
        # Create audit field records for all fields (INSERT - all fields are new)
        if audit_event_id:
            for field in FORM_COLUMNS:
                if field in surgeon_data:
                    old_value = None  # INSERT has no old values
                    new_value = surgeon_data[field]
                    create_audit_field(audit_event_id, field, old_value, new_value)
        else:
            st.warning("Audit event creation failed, but surgeon was added. Audit trail may be incomplete.")
        
        st.cache_data.clear()
        return True
    except Exception as e:
        st.error(f"Error adding surgeon: {str(e)}")
        import traceback
        st.error(f"Traceback: {traceback.format_exc()}")
        return False

# Helper function to update surgeon
def update_surgeon(npi, surgeon_data):
    """Update an existing surgeon"""
    try:
        # Get current user and session ID for auditing
        current_user = get_current_user()
        session_id = get_streamlit_session_id()
        
        # Get the old values before updating
        old_row = session.table(TABLE_NAME).filter(col("NPI") == npi).to_pandas()
        if old_row.empty:
            st.error(f"Surgeon with NPI {npi} not found.")
            return False
        
        old_values = old_row.iloc[0].to_dict()
        old_provider_proper = old_values.get("PROVIDER_PROPER", "")
        
        # Escape single quotes in string values
        provider_proper = surgeon_data["PROVIDER_PROPER"].replace("'", "''")
        ee_type = surgeon_data["EE_TYPE"].replace("'", "''")
        practice = surgeon_data["PRACTICE"].replace("'", "''")
        status = surgeon_data["STATUS"].replace("'", "''")
        institute_level = surgeon_data["INSTITUTE_LEVEL"].replace("'", "''")
        specialty_major = surgeon_data["SPECIALTY_MAJOR"].replace("'", "''")
        specialty_minor = surgeon_data["SPECIALTY_MINOR"].replace("'", "''")
        
        # Convert boolean values to SQL boolean format (TRUE/FALSE)
        core_physician_bool = 'TRUE' if surgeon_data["CORE_PHYSICIAN"] else 'FALSE'
        ramping_physicians_bool = 'TRUE' if surgeon_data["RAMPING_PHYSICIANS"] else 'FALSE'
        bd_watch_list_bool = 'TRUE' if surgeon_data["BD_WATCH_LIST"] else 'FALSE'
        rg_watch_list_bool = 'TRUE' if surgeon_data["RG_WATCH_LIST"] else 'FALSE'
        cajr_flag_bool = 'TRUE' if surgeon_data["CAJR_FLAG"] else 'FALSE'
        growth_priority_flag_bool = 'TRUE' if surgeon_data["GROWTH_PRIORITY_FLAG"] else 'FALSE'
        onboarding_flag_bool = 'TRUE' if surgeon_data["ONBOARDING_FLAG"] else 'FALSE'
        
        # Handle CP_WATCH_LIST (VARCHAR - can be HIN, LAG, GLE, BOL, or None)
        cp_watch_list = surgeon_data.get("CP_WATCH_LIST", "None") or "None"
        cp_watch_list_escaped = cp_watch_list.replace("'", "''")
        
        # Update the surgeon record
        session.sql(f"""
            UPDATE {TABLE_NAME}
            SET PROVIDER_PROPER = '{provider_proper}',
                EE_TYPE = '{ee_type}',
                PRACTICE = '{practice}',
                STATUS = '{status}',
                INSTITUTE_LEVEL = '{institute_level}',
                SPECIALTY_MAJOR = '{specialty_major}',
                SPECIALTY_MINOR = '{specialty_minor}',
                CORE_PHYSICIAN = {core_physician_bool},
                RAMPING_PHYSICIANS = {ramping_physicians_bool},
                BD_WATCH_LIST = {bd_watch_list_bool},
                RG_WATCH_LIST = {rg_watch_list_bool},
                CP_WATCH_LIST = '{cp_watch_list_escaped}',
                CAJR_FLAG = {cajr_flag_bool},
                GROWTH_PRIORITY_FLAG = {growth_priority_flag_bool},
                ONBOARDING_FLAG = {onboarding_flag_bool},
                UPDATED_DT_TM = CURRENT_TIMESTAMP()
            WHERE NPI = {npi}
        """).collect()
        
        # Create audit event for UPDATE
        audit_event_id = create_audit_event(
            action_type="UPDATE",
            target_npi=npi,
            target_provider_proper=surgeon_data["PROVIDER_PROPER"],
            changed_by=current_user,
            session_id=session_id
        )
        
        # Create audit field records only for changed fields
        if audit_event_id:
            for field in FORM_COLUMNS:
                if field in surgeon_data:
                    old_value = old_values.get(field)
                    new_value = surgeon_data[field]
                    
                    # Compare values (handle different types)
                    old_val_str = str(old_value) if old_value is not None else None
                    new_val_str = str(new_value) if new_value is not None else None
                    
                    # Check if value changed
                    if old_val_str != new_val_str:
                        create_audit_field(audit_event_id, field, old_value, new_value)
        
        st.cache_data.clear()
        return True
    except Exception as e:
        st.error(f"Error updating surgeon: {str(e)}")
        return False

# Helper function to get audit events
@st.cache_data(ttl=60)
def get_audit_events(limit=100, action_type=None, target_npi=None, changed_by=None):
    """Get audit events with optional filters"""
    try:
        query = f"SELECT * FROM {AUDIT_EVENT_TABLE}"
        conditions = []
        
        if action_type:
            conditions.append(f"ACTION_TYPE = '{action_type}'")
        if target_npi:
            conditions.append(f"TARGET_NPI = '{target_npi}'")
        if changed_by:
            conditions.append(f"CHANGED_BY = '{changed_by}'")
        
        if conditions:
            query += " WHERE " + " AND ".join(conditions)
        
        query += f" ORDER BY EVENT_TS DESC LIMIT {limit}"
        
        df = session.sql(query).to_pandas()
        return df
    except Exception as e:
        st.error(f"Error fetching audit events: {str(e)}")
        return pd.DataFrame()

# Helper function to get audit fields for an event
def get_audit_fields(audit_event_id):
    """Get all audit field records for a specific audit event - shows what fields changed (OLD_VALUE vs NEW_VALUE) compared to the event"""
    try:
        if not audit_event_id:
            return pd.DataFrame()
        
        # Query the audit_field table - this shows the detailed field-level changes
        # Each row represents one field that was changed, with OLD_VALUE and NEW_VALUE
        # This is linked to SURGEON_ROSTER_AUDIT_EVENT via AUDIT_EVENT_ID (foreign key)
        # The composite primary key (AUDIT_EVENT_ID, FIELD_NAME) ensures one record per field per event
        query = f"""
            SELECT 
                AUDIT_EVENT_ID,
                FIELD_NAME,
                OLD_VALUE,
                NEW_VALUE,
                VALUE_TYPE
            FROM {AUDIT_FIELD_TABLE}
            WHERE AUDIT_EVENT_ID = '{audit_event_id}'
            ORDER BY FIELD_NAME
        """
        
        try:
            df = session.sql(query).to_pandas()
            if not df.empty:
                return df
        except Exception as e:
            st.error(f"Error fetching audit fields for event {audit_event_id}: {str(e)}")
            return pd.DataFrame()
        
        return pd.DataFrame()
    except Exception as e:
        st.error(f"Error fetching audit fields for event {audit_event_id}: {str(e)}")
        return pd.DataFrame()

# Helper function to get unique users from audit events
@st.cache_data(ttl=300)
def get_audit_users():
    """Get list of unique users who have made changes"""
    try:
        df = session.sql(f"""
            SELECT DISTINCT CHANGED_BY 
            FROM {AUDIT_EVENT_TABLE}
            ORDER BY CHANGED_BY
        """).to_pandas()
        return df["CHANGED_BY"].tolist() if not df.empty else []
    except Exception as e:
        return []

# Test function to insert test data into audit_field table
def test_audit_field_connection():
    """Insert test data into SURGEON_ROSTER_AUDIT_FIELD to test the connection"""
    try:
        # First, create a test audit event
        test_event_id = generate_audit_event_id()
        current_user = get_current_user()
        session_id = get_streamlit_session_id()
        
        # Create test audit event
        session.sql(f"""
            INSERT INTO {AUDIT_EVENT_TABLE} (
                AUDIT_EVENT_ID,
                EVENT_TS,
                ACTION_TYPE,
                TARGET_NPI,
                TARGET_PROVIDER_PROPER,
                CHANGED_BY,
                APP_NAME,
                SESSION_ID
            ) VALUES (
                '{test_event_id}',
                CURRENT_TIMESTAMP(),
                'UPDATE',
                '1234567890',
                'TEST PROVIDER, JOHN',
                '{current_user}',
                'surgeon_roster_streamlit',
                {f"'{session_id}'" if session_id else "NULL"}
            )
        """).collect()
        
        # Now insert test audit field records with different data types
        test_fields = [
            {
                'field_name': 'STATUS',
                'old_value': 'Active',
                'new_value': 'Inactive',
                'value_type': 'STRING'
            },
            {
                'field_name': 'PRACTICE',
                'old_value': 'Old Practice Name',
                'new_value': 'New Practice Name',
                'value_type': 'STRING'
            },
            {
                'field_name': 'CORE_PHYSICIAN',
                'old_value': True,
                'new_value': False,
                'value_type': 'BOOLEAN'
            },
            {
                'field_name': 'BD_WATCH_LIST',
                'old_value': False,
                'new_value': True,
                'value_type': 'BOOLEAN'
            },
            {
                'field_name': 'NPI',
                'old_value': 1234567890,
                'new_value': 9876543210,
                'value_type': 'NUMBER'
            },
            {
                'field_name': 'SPECIALTY_MAJOR',
                'old_value': None,
                'new_value': 'Cardiology',
                'value_type': 'STRING'
            },
            {
                'field_name': 'CP_WATCH_LIST',
                'old_value': 'None',
                'new_value': 'HIN',
                'value_type': 'STRING'
            }
        ]
        
        inserted_count = 0
        errors = []
        
        for field in test_fields:
            try:
                # Format values for VARIANT type using PARSE_JSON in SELECT
                def format_variant_value_for_select(value):
                    """Format a value for PARSE_JSON in SELECT statement"""
                    if value is None:
                        return "NULL"
                    else:
                        # Use json.dumps() to properly serialize the value to JSON string
                        json_str = json.dumps(value)
                        # Escape single quotes for SQL string literal (double them)
                        sql_safe_json = json_str.replace("'", "''")
                        # Use PARSE_JSON in SELECT (allowed, unlike in VALUES)
                        return f"PARSE_JSON('{sql_safe_json}')"
                
                old_value_formatted = format_variant_value_for_select(field['old_value'])
                new_value_formatted = format_variant_value_for_select(field['new_value'])
                field_name_escaped = str(field['field_name']).replace("'", "''")
                
                # Use INSERT...SELECT instead of INSERT...VALUES to allow PARSE_JSON
                query = f"""
                    INSERT INTO {AUDIT_FIELD_TABLE} (
                        AUDIT_EVENT_ID,
                        FIELD_NAME,
                        OLD_VALUE,
                        NEW_VALUE,
                        VALUE_TYPE
                    )
                    SELECT
                        '{test_event_id}',
                        '{field_name_escaped}',
                        {old_value_formatted},
                        {new_value_formatted},
                        '{field['value_type']}'
                """
                
                session.sql(query).collect()
                inserted_count += 1
            except Exception as field_error:
                errors.append(f"{field['field_name']}: {str(field_error)}")
        
        return {
            'success': True,
            'event_id': test_event_id,
            'inserted_count': inserted_count,
            'total_fields': len(test_fields),
            'errors': errors
        }
        
    except Exception as e:
        return {
            'success': False,
            'error': str(e),
            'event_id': None,
            'inserted_count': 0
        }

# Helper function to delete surgeon
def delete_surgeon(npi):
    """Delete a surgeon by NPI"""
    try:
        # Get current user and session ID for auditing
        current_user = get_current_user()
        session_id = get_streamlit_session_id()
        
        # Get the surgeon data before deleting for audit
        old_row = session.table(TABLE_NAME).filter(col("NPI") == npi).to_pandas()
        if old_row.empty:
            st.error(f"Surgeon with NPI {npi} not found.")
            return False
        
        old_values = old_row.iloc[0].to_dict()
        old_provider_proper = old_values.get("PROVIDER_PROPER", "")
        
        # Delete the surgeon record
        session.sql(f"DELETE FROM {TABLE_NAME} WHERE NPI = {npi}").collect()
        
        # Create audit event for DELETE
        audit_event_id = create_audit_event(
            action_type="DELETE",
            target_npi=npi,
            target_provider_proper=old_provider_proper,
            changed_by=current_user,
            session_id=session_id
        )
        
        # Create audit field records for all fields (DELETE - all fields are old values)
        if audit_event_id:
            for field in FORM_COLUMNS:
                if field in old_values:
                    old_value = old_values[field]
                    new_value = None  # DELETE has no new values
                    create_audit_field(audit_event_id, field, old_value, new_value)
        
        st.cache_data.clear()
        return True
    except Exception as e:
        st.error(f"Error deleting surgeon: {str(e)}")
        return False

# Main app
st.title("Surgeon Roster Dashboard")
st.caption("Application managed by: GLR Business Intelligence")
st.markdown("---")

# Sidebar for navigation
st.sidebar.title("Navigation")
page = st.sidebar.radio(
    "Select Action",
    ["View Roster", 
     "Add Surgeon", 
     "Edit Surgeon",
    #  "Test Audit Field Connection",
    #  "View Audit Logs"
    #  "Remove Surgeon"
     ]
)

# View Roster Page
if page == "View Roster":
    st.header("Current Surgeon Roster")
    st.markdown("---")
    
    df = get_all_surgeons()
    
    if not df.empty:
        # Search and Filter Section
        col1, col2 = st.columns([3, 1])
        
        with col1:
            search_query = st.text_input(
                "Search Surgeons",
                placeholder="Search by NPI, Name, Practice, EE Type, Status, Institute Level, or Specialty...",
                help="Search across all surgeon fields"
            )
        
        with col2:
            st.markdown("<div style='height: 1.5rem;'></div>", unsafe_allow_html=True)  # Spacer to align checkbox with text input
            hide_pending = st.checkbox("Hide Budget Fillers", value=True, help="Budget filler columns are used for analytics purposes, but do not reflect real surgeons")
        
        # Apply search filter if search query is provided
        if search_query and search_query.strip():
            search_term = search_query.strip().lower()
            
            # Create a mask for matching rows across multiple columns
            mask = pd.Series([False] * len(df))
            
            # Search across relevant columns
            searchable_columns = [
                'PROVIDER_PROPER', 'NPI', 'EE_TYPE', 'PRACTICE', 'STATUS',
                'INSTITUTE_LEVEL', 'SPECIALTY_MAJOR', 'SPECIALTY_MINOR'
            ]
            
            for col in searchable_columns:
                if col in df.columns:
                    # Convert to string and search (case-insensitive)
                    mask = mask | df[col].astype(str).str.lower().str.contains(search_term, na=False)
            
            df = df[mask]
        
        # Apply hide pending filter - hide rows where STATUS/PROVIDER indicates Pending
        if hide_pending:
            status_mask = pd.Series(False, index=df.index)
            provider_mask = pd.Series(False, index=df.index)
            if 'STATUS' in df.columns:
                status_mask = df["STATUS"].astype(str).str.contains("Pending", case=False, na=False)
            if 'PROVIDER_PROPER' in df.columns:
                provider_mask = df["PROVIDER_PROPER"].astype(str).str.contains("Pending", case=False, na=False)
            df = df[~(status_mask | provider_mask)]

        # Limit displayed columns to those used in the forms plus timestamps, excluding unwanted columns
        display_columns = [col for col in DISPLAY_COLUMNS if col in df.columns and col not in EXCLUDED_COLUMNS]
        # Also remove any excluded columns that might exist in the dataframe
        df = df[[col for col in df.columns if col not in EXCLUDED_COLUMNS]]
        if display_columns:
            df = df[display_columns]
        
        st.markdown("---")
        
        if not df.empty:
            # Clean column names for display
            df_display = clean_column_names(df)
            st.dataframe(df_display, use_container_width=True)
            st.info(f"**Total surgeons displayed:** {len(df)}")
        else:
            st.warning("No surgeons found matching your search criteria.")
    else:
        st.info("No surgeons found in the roster.")

# Add Surgeon Page
elif page == "Add Surgeon":
    st.header("Add New Surgeon")
    
    existing_npis = get_existing_npis()
    df = get_all_surgeons()
    
    # Practice checkbox outside form so it updates immediately
    practice_options = get_unique_values("PRACTICE")
    if 'add_new_practice_add' not in st.session_state:
        st.session_state.add_new_practice_add = False
    
    add_new_practice = st.checkbox("Add new practice", value=st.session_state.add_new_practice_add, key="add_new_practice_add")
    
    # Initialize session state for tracking institute level changes
    if 'add_institute_level_prev' not in st.session_state:
        st.session_state.add_institute_level_prev = ""
    
    # Move Institute Level outside form so it updates dynamically
    st.subheader("Professional Details")
    col_inst1, col_inst2 = st.columns(2)
    with col_inst1:
        # Use INSTITUTE_SPECIALTY_MAPPING keys as the source of truth for institute options
        institute_level_options_from_mapping = sorted(list(INSTITUTE_SPECIALTY_MAPPING.keys()))
        # Also get from database for any additional institutes that might exist
        institute_level_options_from_db = get_unique_values("INSTITUTE_LEVEL")
        # Combine and deduplicate, prioritizing mapping order
        all_institute_options = list(dict.fromkeys(institute_level_options_from_mapping + institute_level_options_from_db))
        
        # Get current institute level from session state or default to empty
        current_institute_index = 0
        if 'add_institute_level' in st.session_state and st.session_state.add_institute_level:
            if st.session_state.add_institute_level in all_institute_options:
                current_institute_index = all_institute_options.index(st.session_state.add_institute_level) + 1
        
        institute_level = st.selectbox(
            "Institute Level *", 
            [""] + all_institute_options, 
            index=current_institute_index, 
            key="add_institute_level"
        )
        
        # Check if institute level changed and reset specialties
        if institute_level != st.session_state.add_institute_level_prev:
            # Reset specialty selections when institute changes (use del to avoid widget modification error)
            if 'add_specialty_major' in st.session_state:
                del st.session_state.add_specialty_major
            if 'add_specialty_minor' in st.session_state:
                del st.session_state.add_specialty_minor
            st.session_state.add_institute_level_prev = institute_level
    
    with col_inst2:
        # Show available specialties based on selected institute (preview)
        if institute_level and institute_level.strip():
            specialty_preview = get_specialties_for_institute(institute_level)
            if specialty_preview:
                st.info(f"**Available specialties for {institute_level}:** {', '.join(specialty_preview)}")
            else:
                st.warning("No specialties found for selected institute.")
        else:
            st.info("Please select an Institute Level to see available specialties.")
    
    st.markdown("---")
    
    with st.form("add_surgeon_form"):
        # Provider Information Section
        st.subheader("Provider Information")
        col1, col2 = st.columns(2)
        
        with col1:
            npi = st.text_input("NPI *", help="Enter 10-digit NPI number", placeholder="1234567890")
            provider_first_name = st.text_input("Provider First Name *", placeholder="John")
            provider_last_name = st.text_input("Provider Last Name *", placeholder="Smith")
        
        with col2:
            st.info("**Note:** Provider name will be stored as 'Last Name, First Name'")
        
        # Professional Details Section (Institute Level is now outside form)
        col1, col2 = st.columns(2)
        
        with col1:
            # Dropdowns (all required except ramping physician)
            ee_type_options = get_unique_values("EE_TYPE")
            ee_type = st.selectbox("EE Type *", [""] + ee_type_options, index=0)
            
            # Practice with option to add new - checkbox is outside form for immediate updates
            if st.session_state.add_new_practice_add:
                new_practice_name = st.text_input("New Practice Name *", placeholder="Enter new practice name", key="new_practice_add")
                practice = new_practice_name.strip() if new_practice_name else ""
            else:
                practice = st.selectbox("Practice *", [""] + practice_options, index=0)
            
            status_options = get_unique_values("STATUS")
            status = st.selectbox("Status *", [""] + status_options, index=0)
        
        with col2:
            # Get institute level from session state (set outside form)
            institute_level = st.session_state.get('add_institute_level', '')
            
            # Filter specialties based on selected institute
            # Use INSTITUTE_SPECIALTY_MAPPING as the source of truth
            if institute_level and institute_level.strip():
                # Get valid specialties directly from the mapping
                specialty_major_options = get_specialties_for_institute(institute_level)
                if not specialty_major_options:
                    # Try case-insensitive match as fallback
                    institute_clean = institute_level.strip().lower()
                    for key in INSTITUTE_SPECIALTY_MAPPING.keys():
                        if key.lower() == institute_clean:
                            specialty_major_options = INSTITUTE_SPECIALTY_MAPPING[key]
                            break
                    if not specialty_major_options:
                        available_institutes = list(INSTITUTE_SPECIALTY_MAPPING.keys())
                        st.warning(f"No specialties found for institute '{institute_level}'. Available institutes: {', '.join(available_institutes)}")
                        specialty_major_options = []
            else:
                # If no institute selected, show empty list (user must select institute first)
                specialty_major_options = []
            
            # Only show specialties if institute is selected and we have options
            # Reset specialty selection if institute changed
            specialty_major_index = 0
            if 'add_specialty_major' in st.session_state and st.session_state.add_specialty_major:
                # Check if current selection is still valid
                if st.session_state.add_specialty_major in specialty_major_options:
                    specialty_major_index = specialty_major_options.index(st.session_state.add_specialty_major) + 1
                else:
                    # Reset to empty if current selection is not in new options (use del to avoid widget modification error)
                    if 'add_specialty_major' in st.session_state:
                        del st.session_state.add_specialty_major
                    specialty_major_index = 0
            
            if not specialty_major_options:
                specialty_major = st.selectbox("Specialty Major *", [""], index=0, key="add_specialty_major", disabled=True)
                if not institute_level or not institute_level.strip():
                    st.info("Please select an Institute Level first to see available specialties.")
            else:
                specialty_major = st.selectbox("Specialty Major *", [""] + specialty_major_options, index=specialty_major_index, key="add_specialty_major")
            
            # Filter Specialty Minor based on selected institute - show same options as Specialty Major
            if institute_level and institute_level.strip() and specialty_major_options:
                # Use the same specialties as Specialty Major for Specialty Minor
                specialty_minor_options = specialty_major_options.copy()
            else:
                # If no institute selected, show empty list
                specialty_minor_options = []
            
            # Reset specialty minor selection if institute or options changed
            specialty_minor_index = 0
            if 'add_specialty_minor' in st.session_state and st.session_state.add_specialty_minor:
                # Check if current selection is still valid
                if st.session_state.add_specialty_minor in specialty_minor_options:
                    specialty_minor_index = specialty_minor_options.index(st.session_state.add_specialty_minor) + 1
                else:
                    # Reset to empty if current selection is not in new options (use del to avoid widget modification error)
                    if 'add_specialty_minor' in st.session_state:
                        del st.session_state.add_specialty_minor
                    specialty_minor_index = 0
            
            # Only show specialties if institute is selected and we have options
            if not specialty_minor_options:
                specialty_minor = st.selectbox("Specialty Minor *", [""], index=0, key="add_specialty_minor", disabled=True)
            else:
                specialty_minor = st.selectbox("Specialty Minor *", [""] + specialty_minor_options, index=specialty_minor_index, key="add_specialty_minor")
        
        st.markdown("---")
        
        # Flags Section
        st.subheader("Flags & Indicators")
        col1, col2, col3 = st.columns(3)
        
        with col1:
            core_physician = st.checkbox("Core Physician", value=False)
            bd_watch_list = st.checkbox("BD Watch List", value=False)
            rg_watch_list = st.checkbox("RG Watch List", value=False)
        
        with col2:
            cajr_flag = st.checkbox("CAJR Flag", value=False)
            growth_priority_flag = st.checkbox("Growth Priority Flag", value=False)
        
        with col3:
            onboarding_flag = st.checkbox("Onboarding Flag", value=False)
            ramping_physician = st.checkbox("Ramping Physician", value=False)
        
        # CP Watch List dropdown
        cp_watch_list_options = ["None", "HIN", "LAG", "GLE", "BOL"]
        cp_watch_list = st.selectbox("CP Watch List", cp_watch_list_options, index=0, help="Select campus for CP Watch List")
        
        st.markdown("---")
        
        submitted = st.form_submit_button("Add Surgeon", type="primary", use_container_width=True)
        
        if submitted:
            # Validation
            if not npi or not npi.strip():
                st.error("NPI is required!")
            elif not npi.strip().isdigit() or len(npi.strip()) != 10:
                st.error("NPI must be a 10-digit number!")
            elif int(npi.strip()) in existing_npis:
                st.error(f"NPI {npi.strip()} already exists! Please use a different NPI.")
            elif not provider_first_name or not provider_first_name.strip():
                st.error("Provider First Name is required!")
            elif not provider_last_name or not provider_last_name.strip():
                st.error("Provider Last Name is required!")
            elif not ee_type or not ee_type.strip():
                st.error("EE Type is required!")
            elif not practice or not practice.strip():
                st.error("Practice is required!")
            elif not status or not status.strip():
                st.error("Status is required!")
            # Get institute level from session state for validation
            elif not st.session_state.get('add_institute_level', '') or not st.session_state.get('add_institute_level', '').strip():
                st.error("Institute Level is required! Please select an Institute Level above.")
            else:
                # Get institute level from session state
                institute_level = st.session_state.get('add_institute_level', '')
                if not specialty_major or not specialty_major.strip():
                    st.error("Specialty Major is required!")
                elif not validate_specialty_for_institute(institute_level, specialty_major):
                    valid_specialties = get_specialties_for_institute(institute_level)
                    st.error(f"Specialty '{specialty_major}' is not valid for Institute '{institute_level}'. Valid specialties are: {', '.join(valid_specialties)}")
                elif not specialty_minor or not specialty_minor.strip():
                    st.error("Specialty Minor is required!")
                elif not validate_specialty_for_institute(institute_level, specialty_minor):
                    valid_specialties = get_specialties_for_institute(institute_level)
                    st.error(f"Specialty Minor '{specialty_minor}' is not valid for Institute '{institute_level}'. Valid specialties are: {', '.join(valid_specialties)}")
                else:
                    # If a new practice was added, save it to session state
                    # Check both the checkbox value and if practice is not in the dropdown options
                    if add_new_practice and practice and practice.strip():
                        if 'new_practices' not in st.session_state:
                            st.session_state.new_practices = []
                        practice_clean = practice.strip()
                        if practice_clean not in st.session_state.new_practices:
                            st.session_state.new_practices.append(practice_clean)
                    
                    # Combine as "lastname, firstname" (with space after comma)
                    provider_proper = f"{provider_last_name.strip()}, {provider_first_name.strip()}"
                surgeon_data = {
                    "PROVIDER_PROPER": provider_proper,
                    "NPI": int(npi.strip()),
                    "EE_TYPE": (ee_type or "").strip(),
                    "PRACTICE": (practice or "").strip(),
                    "STATUS": (status or "").strip(),
                    "INSTITUTE_LEVEL": (institute_level or "").strip(),
                    "SPECIALTY_MAJOR": (specialty_major or "").strip(),
                    "SPECIALTY_MINOR": (specialty_minor or "").strip(),
                    "CORE_PHYSICIAN": bool(core_physician),
                    "RAMPING_PHYSICIANS": bool(ramping_physician),
                    "BD_WATCH_LIST": bool(bd_watch_list),
                    "RG_WATCH_LIST": bool(rg_watch_list),
                    "CP_WATCH_LIST": cp_watch_list if cp_watch_list else "None",
                    "CAJR_FLAG": bool(cajr_flag),
                    "GROWTH_PRIORITY_FLAG": bool(growth_priority_flag),
                    "ONBOARDING_FLAG": bool(onboarding_flag)
                }
                
                if add_surgeon(surgeon_data):
                    st.session_state['surgeon_added'] = True
                    st.session_state['added_npi'] = npi.strip()
                    st.session_state['added_name'] = provider_proper
                    # Clear form-related session state (use del to avoid widget modification error)
                    st.session_state.add_institute_level_prev = ""
                    if 'add_specialty_major' in st.session_state:
                        del st.session_state.add_specialty_major
                    if 'add_specialty_minor' in st.session_state:
                        del st.session_state.add_specialty_minor
                    if 'add_institute_level' in st.session_state:
                        del st.session_state.add_institute_level
                    st.rerun()
    
    # Show success message at the bottom if surgeon was just added (persist until user navigates away or adds another)
    if st.session_state.get('surgeon_added', False):
        added_name = st.session_state.get('added_name', '')
        added_npi = st.session_state.get('added_npi', '')
        st.markdown("---")
        if added_name:
            st.success(f"✅ {added_name} (NPI: {added_npi}) has been successfully added!")
        else:
            st.success(f"✅ Surgeon with NPI {added_npi} successfully added!")
        # Don't clear immediately - let user see the message
        # Will be cleared when they navigate away or add another surgeon

# Edit Surgeon Page
elif page == "Edit Surgeon":
    st.header("Edit Surgeon")
    
    df = get_all_surgeons()
    
    if not df.empty:
        # Select surgeon by NPI
        npi_list = df["NPI"].dropna().astype(int).tolist()
        selected_npi = st.selectbox("Select Surgeon by NPI", npi_list)
        
        # Reset form state if surgeon selection changes
        npi_changed = False
        if 'last_selected_npi' not in st.session_state:
            st.session_state.last_selected_npi = selected_npi
        elif st.session_state.last_selected_npi != selected_npi:
            # NPI changed - reset all form-related session state
            npi_changed = True
            st.session_state.delete_confirmed = False
            st.session_state.last_selected_npi = selected_npi
            # Reset all edit form session state (use del to avoid widget modification error)
            st.session_state.edit_institute_level_prev = ""
            if 'edit_institute_level' in st.session_state:
                del st.session_state.edit_institute_level
            if 'edit_specialty_major' in st.session_state:
                del st.session_state.edit_specialty_major
            if 'edit_specialty_minor' in st.session_state:
                del st.session_state.edit_specialty_minor
            if 'add_new_practice_edit' in st.session_state:
                st.session_state.add_new_practice_edit = False
            # Clear success message
            if 'surgeon_updated' in st.session_state:
                st.session_state.surgeon_updated = False
            if 'updated_npi' in st.session_state:
                st.session_state.updated_npi = None
        
        if selected_npi:
            # Get current surgeon data - ensure NPI types match for comparison
            selected_npi_int = int(selected_npi)
            surgeon_row = df[df["NPI"].astype(int) == selected_npi_int].iloc[0]
            
            # Practice checkbox outside form so it updates immediately
            practice_options = get_unique_values("PRACTICE")
            current_practice = str(surgeon_row.get("PRACTICE", "") or "")
            if 'add_new_practice_edit' not in st.session_state:
                st.session_state.add_new_practice_edit = False
            
            # Initialize session state for tracking institute level changes in edit form
            if 'edit_institute_level_prev' not in st.session_state:
                st.session_state.edit_institute_level_prev = ""
            
            add_new_practice = st.checkbox("Add new practice", value=st.session_state.add_new_practice_edit, key="add_new_practice_edit")
            
            # Move Institute Level outside form so it updates dynamically
            st.subheader("Professional Details")
            col_inst1, col_inst2 = st.columns(2)
            with col_inst1:
                # Use INSTITUTE_SPECIALTY_MAPPING keys as the source of truth for institute options
                institute_level_options_from_mapping = sorted(list(INSTITUTE_SPECIALTY_MAPPING.keys()))
                # Also get from database for any additional institutes that might exist
                institute_level_options_from_db = get_unique_values("INSTITUTE_LEVEL")
                # Combine and deduplicate, prioritizing mapping order
                all_institute_options = list(dict.fromkeys(institute_level_options_from_mapping + institute_level_options_from_db))
                current_institute_level = str(surgeon_row.get("INSTITUTE_LEVEL", "") or "")
                
                # Check if NPI changed - if so, always use new surgeon's institute level
                # Otherwise, use session state if it exists and is valid
                if npi_changed or 'edit_institute_level' not in st.session_state:
                    # NPI changed or first load - use current surgeon's institute level
                    institute_level_index = 0
                    if current_institute_level in all_institute_options:
                        institute_level_index = all_institute_options.index(current_institute_level) + 1
                    elif current_institute_level:
                        for idx, opt in enumerate(all_institute_options):
                            if opt.lower() == current_institute_level.lower():
                                institute_level_index = idx + 1
                                break
                elif st.session_state.edit_institute_level in all_institute_options:
                    # Session state exists and is valid - use it (user may have manually changed it)
                    institute_level_index = all_institute_options.index(st.session_state.edit_institute_level) + 1
                else:
                    # Session state exists but value is invalid - use current surgeon's institute level
                    institute_level_index = 0
                    if current_institute_level in all_institute_options:
                        institute_level_index = all_institute_options.index(current_institute_level) + 1
                
                institute_level = st.selectbox("Institute Level *", [""] + all_institute_options, index=institute_level_index, key="edit_institute_level")
                
                # Widget automatically updates session state - no need to set it manually
                
                # Check if institute level changed and reset specialties
                if institute_level != st.session_state.edit_institute_level_prev:
                    # Reset specialty selections when institute changes (only preserve if still valid)
                    current_specialty_major_val = st.session_state.get('edit_specialty_major', '')
                    current_specialty_minor_val = st.session_state.get('edit_specialty_minor', '')
                    # Get new valid specialties
                    new_valid_specialties = get_specialties_for_institute(institute_level) if institute_level else []
                    # Always reset if institute changed - don't preserve invalid selections
                    if institute_level and new_valid_specialties:
                        # Only preserve if current selection is in new valid list
                        if current_specialty_major_val not in new_valid_specialties:
                            if 'edit_specialty_major' in st.session_state:
                                del st.session_state.edit_specialty_major
                        if current_specialty_minor_val not in new_valid_specialties:
                            if 'edit_specialty_minor' in st.session_state:
                                del st.session_state.edit_specialty_minor
                    else:
                        # No valid specialties for new institute - clear both (use del to avoid widget modification error)
                        if 'edit_specialty_major' in st.session_state:
                            del st.session_state.edit_specialty_major
                        if 'edit_specialty_minor' in st.session_state:
                            del st.session_state.edit_specialty_minor
                    st.session_state.edit_institute_level_prev = institute_level
            
            with col_inst2:
                # Show available specialties based on selected institute (preview)
                if institute_level and institute_level.strip():
                    specialty_preview = get_specialties_for_institute(institute_level)
                    if specialty_preview:
                        st.info(f"**Available specialties for {institute_level}:** {', '.join(specialty_preview)}")
                    else:
                        st.warning("No specialties found for selected institute.")
                else:
                    st.info("Please select an Institute Level to see available specialties.")
            
            st.markdown("---")
            
            with st.form("edit_surgeon_form"):
                # Provider Information Section
                st.subheader("Provider Information")
                col1, col2 = st.columns(2)
                
                with col1:
                    st.text_input("NPI (Read-only)", value=int(selected_npi), disabled=True)
                    # Parse existing provider_proper (format: "lastname, firstname" or "lastname,firstname")
                    existing_provider = surgeon_row.get("PROVIDER_PROPER", "") or ""
                    provider_last_name = ""
                    provider_first_name = ""
                    if existing_provider and "," in existing_provider:
                        parts = existing_provider.split(",", 1)
                        provider_last_name = parts[0].strip()
                        provider_first_name = parts[1].strip() if len(parts) > 1 else ""
                    elif existing_provider:
                        # If no comma, treat entire value as last name
                        provider_last_name = existing_provider.strip()
                    
                    provider_first_name = st.text_input("Provider First Name *", value=provider_first_name)
                    provider_last_name = st.text_input("Provider Last Name *", value=provider_last_name)
                
                with col2:
                    st.info("**Note:** Provider name will be stored as 'Last Name, First Name'")
                
                # Professional Details Section (Institute Level is now outside form)
                col1, col2 = st.columns(2)
                
                with col1:
                    # Dropdowns (all required except ramping physician)
                    ee_type_options = get_unique_values("EE_TYPE")
                    current_ee_type = str(surgeon_row.get("EE_TYPE", "") or "")
                    ee_type_index = 0
                    if current_ee_type in ee_type_options:
                        ee_type_index = ee_type_options.index(current_ee_type) + 1
                    ee_type = st.selectbox("EE Type *", [""] + ee_type_options, index=ee_type_index)
                    
                    # Practice with option to add new - checkbox is outside form for immediate updates
                    if st.session_state.add_new_practice_edit:
                        new_practice_name = st.text_input("New Practice Name *", placeholder="Enter new practice name", key="new_practice_edit")
                        practice = new_practice_name.strip() if new_practice_name else ""
                    else:
                        practice_index = 0
                        if current_practice in practice_options:
                            practice_index = practice_options.index(current_practice) + 1
                        practice = st.selectbox("Practice *", [""] + practice_options, index=practice_index)
                    
                    status_options = get_unique_values("STATUS")
                    current_status = str(surgeon_row.get("STATUS", "") or "")
                    status_index = 0
                    if current_status in status_options:
                        status_index = status_options.index(current_status) + 1
                    status = st.selectbox("Status *", [""] + status_options, index=status_index)
                
                with col2:
                    # Get institute level from session state (set outside form)
                    institute_level = st.session_state.get('edit_institute_level', '')
                    
                    # Filter specialties based on selected institute
                    # Use INSTITUTE_SPECIALTY_MAPPING as the source of truth
                    current_specialty_major = str(surgeon_row.get("SPECIALTY_MAJOR", "") or "")
                    if institute_level and institute_level.strip():
                        # Get valid specialties directly from the mapping
                        valid_specialties = get_specialties_for_institute(institute_level)
                        if not valid_specialties:
                            # Try case-insensitive match as fallback
                            institute_clean = institute_level.strip().lower()
                            for key in INSTITUTE_SPECIALTY_MAPPING.keys():
                                if key.lower() == institute_clean:
                                    valid_specialties = INSTITUTE_SPECIALTY_MAPPING[key]
                                    break
                        specialty_major_options = valid_specialties.copy() if valid_specialties else []
                        # If no specialties found, show warning
                        if not specialty_major_options:
                            available_institutes = list(INSTITUTE_SPECIALTY_MAPPING.keys())
                            st.warning(f"No specialties found for institute '{institute_level}'. Available institutes: {', '.join(available_institutes)}")
                        # Don't add invalid specialties - if current specialty doesn't match, it should be cleared
                        # Only show valid specialties for the selected institute
                    else:
                        # If no institute selected, show empty list (user must select institute first)
                        specialty_major_options = []
                    
                    # Get current specialty from session state or use the initial value (only on first load or after NPI change)
                    specialty_major_index = 0
                    # Initialize session state with current value if not set or if it was cleared (NPI changed)
                    if 'edit_specialty_major' not in st.session_state or not st.session_state.edit_specialty_major:
                        st.session_state.edit_specialty_major = current_specialty_major
                    current_specialty_major_val = st.session_state.get('edit_specialty_major', '')
                    if current_specialty_major_val in specialty_major_options:
                        specialty_major_index = specialty_major_options.index(current_specialty_major_val) + 1
                    elif current_specialty_major in specialty_major_options:
                        specialty_major_index = specialty_major_options.index(current_specialty_major) + 1
                        # Update session state to match
                        st.session_state.edit_specialty_major = current_specialty_major
                    
                    # Only show specialties if institute is selected and we have options
                    if not specialty_major_options:
                        specialty_major = st.selectbox("Specialty Major *", [""], index=0, key="edit_specialty_major", disabled=True)
                        if not institute_level or not institute_level.strip():
                            st.info("Please select an Institute Level first to see available specialties.")
                    else:
                        specialty_major = st.selectbox("Specialty Major *", [""] + specialty_major_options, index=specialty_major_index, key="edit_specialty_major")
                    
                    # Filter Specialty Minor based on selected institute - show same options as Specialty Major
                    current_specialty_minor = str(surgeon_row.get("SPECIALTY_MINOR", "") or "")
                    if institute_level and institute_level.strip() and specialty_major_options:
                        # Use the same specialties as Specialty Major for Specialty Minor
                        specialty_minor_options = specialty_major_options.copy()
                        # Don't add invalid specialties - only show valid options for the selected institute
                    else:
                        # If no institute selected, show empty list
                        specialty_minor_options = []
                    
                    # Get current specialty minor from session state or use the initial value (only on first load or after NPI change)
                    specialty_minor_index = 0
                    # Initialize session state with current value if not set or if it was cleared (NPI changed)
                    if 'edit_specialty_minor' not in st.session_state or not st.session_state.edit_specialty_minor:
                        st.session_state.edit_specialty_minor = current_specialty_minor
                    current_specialty_minor_val = st.session_state.get('edit_specialty_minor', '')
                    if current_specialty_minor_val in specialty_minor_options:
                        specialty_minor_index = specialty_minor_options.index(current_specialty_minor_val) + 1
                    elif current_specialty_minor in specialty_minor_options:
                        specialty_minor_index = specialty_minor_options.index(current_specialty_minor) + 1
                        # Update session state to match
                        st.session_state.edit_specialty_minor = current_specialty_minor
                    
                    # Only show specialties if institute is selected and we have options
                    if not specialty_minor_options:
                        specialty_minor = st.selectbox("Specialty Minor *", [""], index=0, key="edit_specialty_minor", disabled=True)
                    else:
                        specialty_minor = st.selectbox("Specialty Minor *", [""] + specialty_minor_options, index=specialty_minor_index, key="edit_specialty_minor")
                
                st.markdown("---")
                
                # Flags Section
                st.subheader("Flags & Indicators")
                col1, col2, col3 = st.columns(3)
                
                with col1:
                    # Safely convert boolean values, handling NaN, strings, and various formats
                    def safe_bool(value, default=False):
                        if pd.isna(value):
                            return default
                        if isinstance(value, bool):
                            return value
                        if isinstance(value, (int, float)):
                            return bool(value) and value != 0
                        if isinstance(value, str):
                            return value.strip().upper() in ['TRUE', '1', 'Y', 'YES', 'T']
                        return bool(value) if value else default
                    
                    # Access Series values directly, using .get() with default for missing columns
                    core_physician_val = surgeon_row.get("CORE_PHYSICIAN", False) if "CORE_PHYSICIAN" in surgeon_row.index else False
                    bd_watch_list_val = surgeon_row.get("BD_WATCH_LIST", False) if "BD_WATCH_LIST" in surgeon_row.index else False
                    
                    core_physician = st.checkbox("Core Physician", value=safe_bool(core_physician_val))
                    bd_watch_list = st.checkbox("BD Watch List", value=safe_bool(bd_watch_list_val))
                    rg_watch_list_val = surgeon_row.get("RG_WATCH_LIST", False) if "RG_WATCH_LIST" in surgeon_row.index else False
                    rg_watch_list = st.checkbox("RG Watch List", value=safe_bool(rg_watch_list_val))
                
                with col2:
                    cajr_flag_val = surgeon_row.get("CAJR_FLAG", False) if "CAJR_FLAG" in surgeon_row.index else False
                    growth_priority_flag_val = surgeon_row.get("GROWTH_PRIORITY_FLAG", False) if "GROWTH_PRIORITY_FLAG" in surgeon_row.index else False
                    
                    cajr_flag = st.checkbox("CAJR Flag", value=safe_bool(cajr_flag_val))
                    growth_priority_flag = st.checkbox("Growth Priority Flag", value=safe_bool(growth_priority_flag_val))
                
                with col3:
                    onboarding_flag_val = surgeon_row.get("ONBOARDING_FLAG", False) if "ONBOARDING_FLAG" in surgeon_row.index else False
                    ramping_physician_val = surgeon_row.get("RAMPING_PHYSICIANS", False) if "RAMPING_PHYSICIANS" in surgeon_row.index else False
                    
                    onboarding_flag = st.checkbox("Onboarding Flag", value=safe_bool(onboarding_flag_val))
                    ramping_physician = st.checkbox("Ramping Physician", value=safe_bool(ramping_physician_val))
                
                # CP Watch List dropdown
                cp_watch_list_options = ["None", "HIN", "LAG", "GLE", "BOL"]
                current_cp_watch_list = str(surgeon_row.get("CP_WATCH_LIST", "None") or "None")
                cp_watch_list_index = 0
                if current_cp_watch_list in cp_watch_list_options:
                    cp_watch_list_index = cp_watch_list_options.index(current_cp_watch_list)
                cp_watch_list = st.selectbox("CP Watch List", cp_watch_list_options, index=cp_watch_list_index, help="Select campus for CP Watch List")
                
                st.markdown("---")
                
                submitted = st.form_submit_button("Update Surgeon", type="primary", use_container_width=True)
                
                if submitted:
                    if not provider_first_name or not provider_first_name.strip():
                        st.error("Provider First Name is required!")
                    elif not provider_last_name or not provider_last_name.strip():
                        st.error("Provider Last Name is required!")
                    elif not ee_type or not ee_type.strip():
                        st.error("EE Type is required!")
                    elif not practice or not practice.strip():
                        st.error("Practice is required!")
                    elif not status or not status.strip():
                        st.error("Status is required!")
                    # Get institute level from session state for validation
                    elif not st.session_state.get('edit_institute_level', '') or not st.session_state.get('edit_institute_level', '').strip():
                        st.error("Institute Level is required! Please select an Institute Level above.")
                    else:
                        # Get institute level from session state
                        institute_level = st.session_state.get('edit_institute_level', '')
                        if not specialty_major or not specialty_major.strip():
                            st.error("Specialty Major is required!")
                        elif not validate_specialty_for_institute(institute_level, specialty_major):
                            valid_specialties = get_specialties_for_institute(institute_level)
                            st.error(f"Specialty '{specialty_major}' is not valid for Institute '{institute_level}'. Valid specialties are: {', '.join(valid_specialties)}")
                        elif not specialty_minor or not specialty_minor.strip():
                            st.error("Specialty Minor is required!")
                        elif not validate_specialty_for_institute(institute_level, specialty_minor):
                            valid_specialties = get_specialties_for_institute(institute_level)
                            st.error(f"Specialty Minor '{specialty_minor}' is not valid for Institute '{institute_level}'. Valid specialties are: {', '.join(valid_specialties)}")
                        else:
                            # If a new practice was added, save it to session state
                            # Check both the checkbox value and if practice is not in the dropdown options
                            if add_new_practice and practice and practice.strip():
                                if 'new_practices' not in st.session_state:
                                    st.session_state.new_practices = []
                                practice_clean = practice.strip()
                                if practice_clean not in st.session_state.new_practices:
                                    st.session_state.new_practices.append(practice_clean)
                        
                        # Combine as "lastname, firstname" (with space after comma)
                        provider_proper = f"{provider_last_name.strip()}, {provider_first_name.strip()}"
                        surgeon_data = {
                            "PROVIDER_PROPER": provider_proper,
                            "NPI": int(selected_npi),
                            "EE_TYPE": (ee_type or "").strip(),
                            "PRACTICE": (practice or "").strip(),
                            "STATUS": (status or "").strip(),
                            "INSTITUTE_LEVEL": (institute_level or "").strip(),
                            "SPECIALTY_MAJOR": (specialty_major or "").strip(),
                            "SPECIALTY_MINOR": (specialty_minor or "").strip(),
                            "CORE_PHYSICIAN": bool(core_physician),
                            "RAMPING_PHYSICIANS": bool(ramping_physician),
                            "BD_WATCH_LIST": bool(bd_watch_list),
                                "RG_WATCH_LIST": bool(rg_watch_list),
                                "CP_WATCH_LIST": cp_watch_list if cp_watch_list else "None",
                            "CAJR_FLAG": bool(cajr_flag),
                            "GROWTH_PRIORITY_FLAG": bool(growth_priority_flag),
                            "ONBOARDING_FLAG": bool(onboarding_flag)
                        }
                    
                    if update_surgeon(int(selected_npi), surgeon_data):
                                st.session_state['surgeon_updated'] = True
                                st.session_state['updated_npi'] = str(selected_npi)
                                # Clear form-related session state (use del to avoid widget modification error)
                                st.session_state.edit_institute_level_prev = ""
                                if 'edit_specialty_major' in st.session_state:
                                    del st.session_state.edit_specialty_major
                                if 'edit_specialty_minor' in st.session_state:
                                    del st.session_state.edit_specialty_minor
                                st.rerun()
    
    # Show success message at the bottom if surgeon was just updated (persist until user navigates away or updates another)
    if st.session_state.get('surgeon_updated', False):
        updated_npi = st.session_state.get('updated_npi', '')
        st.markdown("---")
        st.success(f"✅ Surgeon with NPI {updated_npi} successfully updated!")
        # Don't clear immediately - let user see the message
        # Will be cleared when they navigate away or update another surgeon
    
    if df.empty:
        st.info("No surgeons found in the roster.")
    else:
        st.info("No surgeons found in the roster.")

# # Test Audit Field Connection Page
# elif page == "Test Audit Field Connection":
#     st.header("Test Audit Field Connection")
#     st.markdown("---")
#     st.info("This page will insert test data into the SURGEON_ROSTER_AUDIT_FIELD table to verify the connection and foreign key relationship.")
#     
#     if st.button("Run Test", type="primary"):
#         with st.spinner("Inserting test data..."):
#             result = test_audit_field_connection()
#             
#             if result['success']:
#                 st.success(f"✅ Test completed successfully!")
#                 st.markdown("---")
#                 
#                 col1, col2, col3 = st.columns(3)
#                 with col1:
#                     st.metric("Event ID Created", result['event_id'][:8] + "...")
#                 with col2:
#                     st.metric("Fields Inserted", f"{result['inserted_count']}/{result['total_fields']}")
#                 with col3:
#                     st.metric("Errors", len(result['errors']))
#                 
#                 st.markdown("---")
#                 st.subheader("Test Details")
#                 
#                 # Show the test event
#                 st.markdown("**Test Audit Event Created:**")
#                 try:
#                     event_query = f"""
#                         SELECT * FROM {AUDIT_EVENT_TABLE}
#                         WHERE AUDIT_EVENT_ID = '{result['event_id']}'
#                     """
#                     event_df = session.sql(event_query).to_pandas()
#                     if not event_df.empty:
#                         st.dataframe(event_df, use_container_width=True, hide_index=True)
#                 except Exception as e:
#                     st.error(f"Error fetching test event: {str(e)}")
#                 
#                 # Show the test fields
#                 st.markdown("**Test Audit Fields Created:**")
#                 try:
#                     fields_df = get_audit_fields(result['event_id'])
#                     if not fields_df.empty:
#                         st.dataframe(fields_df, use_container_width=True, hide_index=True)
#                     else:
#                         st.warning("No audit fields found. The insert may have failed.")
#                 except Exception as e:
#                     st.error(f"Error fetching test fields: {str(e)}")
#                 
#                 # Show any errors
#                 if result['errors']:
#                     st.markdown("---")
#                     st.error("**Errors encountered:**")
#                     for error in result['errors']:
#                         st.error(f"- {error}")
#             else:
#                 st.error(f"❌ Test failed: {result.get('error', 'Unknown error')}")
#     
#     st.markdown("---")
#     st.markdown("### What this test does:")
#     st.markdown("""
#     1. Creates a test audit event in `SURGEON_ROSTER_AUDIT_EVENT`
#     2. Inserts 7 test audit field records with different data types:
#        - **STRING** values (STATUS, PRACTICE, SPECIALTY_MAJOR, CP_WATCH_LIST)
#        - **BOOLEAN** values (CORE_PHYSICIAN, BD_WATCH_LIST)
#        - **NUMBER** values (NPI)
#        - **NULL** values (testing None handling)
#     3. Verifies the foreign key relationship works correctly
#     4. Displays the inserted data for verification
#     """)

# # View Audit Logs Page
# elif page == "View Audit Logs":
#     st.header("Audit Logs")
#     st.markdown("---")
#     
#     # Filters
#     col1, col2, col3, col4 = st.columns(4)
#     
#     with col1:
#         action_type_filter = st.selectbox(
#             "Action Type",
#             ["All", "INSERT", "UPDATE", "DELETE"],
#             index=0
#         )
#     
#     with col2:
#         target_npi_filter = st.text_input(
#             "Filter by NPI",
#             placeholder="Enter NPI",
#             value=""
#         )
#     
#     with col3:
#         users = get_audit_users()
#         user_filter = st.selectbox(
#             "Changed By",
#             ["All"] + users,
#             index=0
#         )
#     
#     with col4:
#         limit = st.number_input(
#             "Max Records",
#             min_value=10,
#             max_value=1000,
#             value=100,
#             step=10
#         )
#     
#     st.markdown("---")
#     
#     # Apply filters
#     action_type = None if action_type_filter == "All" else action_type_filter
#     target_npi = None if not target_npi_filter or target_npi_filter.strip() == "" else target_npi_filter.strip()
#     changed_by = None if user_filter == "All" else user_filter
#     
#     # Get audit events
#     audit_events = get_audit_events(
#         limit=int(limit),
#         action_type=action_type,
#         target_npi=target_npi,
#         changed_by=changed_by
#     )
#     
#     if not audit_events.empty:
#         st.subheader(f"Audit Events ({len(audit_events)} records)")
#         
#         # Display summary statistics
#         col1, col2, col3, col4 = st.columns(4)
#         with col1:
#             st.metric("Total Events", len(audit_events))
#         with col2:
#             inserts = len(audit_events[audit_events['ACTION_TYPE'] == 'INSERT']) if 'ACTION_TYPE' in audit_events.columns else 0
#             st.metric("Inserts", inserts)
#         with col3:
#             updates = len(audit_events[audit_events['ACTION_TYPE'] == 'UPDATE']) if 'ACTION_TYPE' in audit_events.columns else 0
#             st.metric("Updates", updates)
#         with col4:
#             deletes = len(audit_events[audit_events['ACTION_TYPE'] == 'DELETE']) if 'ACTION_TYPE' in audit_events.columns else 0
#             st.metric("Deletes", deletes)
#         
#         st.markdown("---")
#         
#         # Display audit events in expandable sections
#         for idx, event in audit_events.iterrows():
#             event_id = event.get('AUDIT_EVENT_ID', 'N/A')
#             action = event.get('ACTION_TYPE', 'N/A')
#             event_ts = event.get('EVENT_TS', 'N/A')
#             target_npi_val = event.get('TARGET_NPI', 'N/A')
#             target_provider = event.get('TARGET_PROVIDER_PROPER', 'N/A')
#             changed_by_user = event.get('CHANGED_BY', 'N/A')
#             
#             # Color code by action type
#             action_color = {
#                 'INSERT': '#24a148',
#                 'UPDATE': '#0f62fe',
#                 'DELETE': '#da1e28'
#             }.get(action, '#161616')
#             
#             with st.expander(
#                 f"**{action}** - NPI: {target_npi_val} - {target_provider} - {changed_by_user} - {event_ts}",
#                 expanded=False
#             ):
#                 col1, col2 = st.columns(2)
#                 
#                 with col1:
#                     st.markdown(f"""
#                     <div style='background-color: #f4f4f4; padding: 15px; border-radius: 5px; margin-bottom: 10px;'>
#                         <p><strong>Event ID:</strong> {event_id}</p>
#                         <p><strong>Action Type:</strong> <span style='color: {action_color}; font-weight: bold;'>{action}</span></p>
#                         <p><strong>Timestamp:</strong> {event_ts}</p>
#                         <p><strong>Changed By:</strong> {changed_by_user}</p>
#                     </div>
#                     """, unsafe_allow_html=True)
#                 
#                 with col2:
#                     st.markdown(f"""
#                     <div style='background-color: #f4f4f4; padding: 15px; border-radius: 5px; margin-bottom: 10px;'>
#                         <p><strong>Target NPI:</strong> {target_npi_val}</p>
#                         <p><strong>Provider:</strong> {target_provider}</p>
#                         <p><strong>Session ID:</strong> {event.get('SESSION_ID', 'N/A')}</p>
#                     </div>
#                     """, unsafe_allow_html=True)
#                 
#                 # Get and display field changes from audit_field table
#                 field_changes = get_audit_fields(event_id)
#                 
#                 if not field_changes.empty:
#                     st.markdown("**Field Changes:**")
#                     
#                     # Format field changes table
#                     display_fields = field_changes.copy()
#                     display_fields.columns = [col.replace('_', ' ').title() for col in display_fields.columns]
#                     
#                     st.dataframe(
#                         display_fields,
#                         use_container_width=True,
#                         hide_index=True
#                     )
#                 else:
#                     st.info("No field changes recorded for this event.")
#                 
#                 st.markdown("---")
#         
#         # Option to view as raw data table
#         st.markdown("---")
#         with st.expander("View Raw Audit Events Data"):
#             st.dataframe(audit_events, use_container_width=True, hide_index=True)
#     
#     else:
#         st.info("No audit events found matching the selected filters.")

# # Remove Surgeon Page
# elif page == "Remove Surgeon":
#     st.header("Remove Surgeon")
#     st.markdown("---")
    
#     # Clear deletion state if we're just loading the page (not after a deletion)
#     if 'just_deleted' not in st.session_state:
#         st.session_state['surgeon_deleted'] = False
#         st.session_state['deleted_npi'] = None
#         st.session_state['just_deleted'] = False
    
#     df = get_all_surgeons()
    
#     if not df.empty:
#         st.subheader("Select Surgeon to Remove")
#         npi_list = df["NPI"].dropna().astype(int).tolist()
#         selected_npi = st.selectbox("Select Surgeon by NPI", npi_list, key="remove_surgeon_select")
        
#         # Reset confirmation state if surgeon selection changes
#         if 'last_selected_npi_remove' not in st.session_state:
#             st.session_state.last_selected_npi_remove = selected_npi
#         elif st.session_state.last_selected_npi_remove != selected_npi:
#             st.session_state.delete_confirmed = False
#             st.session_state.last_selected_npi_remove = selected_npi
#             # Clear any old deletion messages when switching surgeons
#             st.session_state['surgeon_deleted'] = False
#             st.session_state['deleted_npi'] = None
        
#         if selected_npi:
#             st.markdown("---")
#             # Get surgeon details - ensure NPI types match for comparison
#             selected_npi_int = int(selected_npi)
#             surgeon_row = df[df["NPI"].astype(int) == selected_npi_int].iloc[0]
            
#             # Parse provider name
#             provider_proper = surgeon_row.get('PROVIDER_PROPER', 'N/A') or 'N/A'
#             provider_display = provider_proper
#             if provider_proper != 'N/A' and ',' in provider_proper:
#                 parts = provider_proper.split(',', 1)
#                 provider_display = f"{parts[1].strip()} {parts[0].strip()}" if len(parts) > 1 else provider_proper
            
#             # Display surgeon information in a card-like format
#             st.subheader("Surgeon Information")
            
#             col1, col2 = st.columns(2)
            
#             with col1:
#                 st.markdown(f"""
#                 <div style='background-color: #f0f2f6; padding: 20px; border-radius: 10px; margin-bottom: 10px;'>
#                     <h4 style='color: #1f77b4; margin-top: 0;'>Provider Information</h4>
#                     <p style='color: #262730; margin: 8px 0;'><strong>Name:</strong> {provider_display}</p>
#                     <p style='color: #262730; margin: 8px 0;'><strong>NPI:</strong> {int(selected_npi)}</p>
#                     <p style='color: #262730; margin: 8px 0;'><strong>Status:</strong> {surgeon_row.get('STATUS', 'N/A') or 'N/A'}</p>
#                 </div>
#                 """, unsafe_allow_html=True)
            
#             with col2:
#                 st.markdown(f"""
#                 <div style='background-color: #f0f2f6; padding: 20px; border-radius: 10px; margin-bottom: 10px;'>
#                     <h4 style='color: #1f77b4; margin-top: 0;'>Professional Details</h4>
#                     <p style='color: #262730; margin: 8px 0;'><strong>Practice:</strong> {surgeon_row.get('PRACTICE', 'N/A') or 'N/A'}</p>
#                     <p style='color: #262730; margin: 8px 0;'><strong>EE Type:</strong> {surgeon_row.get('EE_TYPE', 'N/A') or 'N/A'}</p>
#                     <p style='color: #262730; margin: 8px 0;'><strong>Institute Level:</strong> {surgeon_row.get('INSTITUTE_LEVEL', 'N/A') or 'N/A'}</p>
#                 </div>
#                 """, unsafe_allow_html=True)
            
#             col3, col4 = st.columns(2)
            
#             with col3:
#                 st.markdown(f"""
#                 <div style='background-color: #f0f2f6; padding: 20px; border-radius: 10px; margin-bottom: 10px;'>
#                     <h4 style='color: #1f77b4; margin-top: 0;'>Specialty Information</h4>
#                     <p style='color: #262730; margin: 8px 0;'><strong>Specialty Major:</strong> {surgeon_row.get('SPECIALTY_MAJOR', 'N/A') or 'N/A'}</p>
#                     <p style='color: #262730; margin: 8px 0;'><strong>Specialty Minor:</strong> {surgeon_row.get('SPECIALTY_MINOR', 'N/A') or 'N/A'}</p>
#                 </div>
#                 """, unsafe_allow_html=True)
            
#             with col4:
#                 # Flags - use safe_bool to properly handle various data types
#                 def safe_bool(value, default=False):
#                     if pd.isna(value):
#                         return default
#                     if isinstance(value, bool):
#                         return value
#                     if isinstance(value, (int, float)):
#                         return bool(value) and value != 0
#                     if isinstance(value, str):
#                         return value.strip().upper() in ['TRUE', '1', 'Y', 'YES', 'T']
#                     return bool(value) if value else default
                
#                 flags = []
#                 core_physician_val = surgeon_row.get('CORE_PHYSICIAN', False) if 'CORE_PHYSICIAN' in surgeon_row.index else False
#                 if safe_bool(core_physician_val):
#                     flags.append("Core Physician")
                
#                 bd_watch_list_val = surgeon_row.get('BD_WATCH_LIST', False) if 'BD_WATCH_LIST' in surgeon_row.index else False
#                 if safe_bool(bd_watch_list_val):
#                     flags.append("BD Watch List")
                
#                 rg_watch_list_val = surgeon_row.get('RG_WATCH_LIST', False) if 'RG_WATCH_LIST' in surgeon_row.index else False
#                 if safe_bool(rg_watch_list_val):
#                     flags.append("RG Watch List")
                
#                 cajr_flag_val = surgeon_row.get('CAJR_FLAG', False) if 'CAJR_FLAG' in surgeon_row.index else False
#                 if safe_bool(cajr_flag_val):
#                     flags.append("CAJR Flag")
                
#                 growth_priority_flag_val = surgeon_row.get('GROWTH_PRIORITY_FLAG', False) if 'GROWTH_PRIORITY_FLAG' in surgeon_row.index else False
#                 if safe_bool(growth_priority_flag_val):
#                     flags.append("Growth Priority Flag")
                
#                 onboarding_flag_val = surgeon_row.get('ONBOARDING_FLAG', False) if 'ONBOARDING_FLAG' in surgeon_row.index else False
#                 if safe_bool(onboarding_flag_val):
#                     flags.append("Onboarding Flag")
                
#                 ramping_physician_val = surgeon_row.get('RAMPING_PHYSICIANS', False) if 'RAMPING_PHYSICIANS' in surgeon_row.index else False
#                 if safe_bool(ramping_physician_val):
#                     flags.append("Ramping Physician")
                
#                 flags_display = ", ".join(flags) if flags else "None"
#                 cp_watch_list_display = str(surgeon_row.get('CP_WATCH_LIST', 'None') or 'None')
                
#                 st.markdown(f"""
#                 <div style='background-color: #f0f2f6; padding: 20px; border-radius: 10px; margin-bottom: 10px;'>
#                     <h4 style='color: #1f77b4; margin-top: 0;'>Flags & Indicators</h4>
#                     <p style='color: #262730; margin: 8px 0;'><strong>Active Flags:</strong> {flags_display}</p>
#                     <p style='color: #262730; margin: 8px 0;'><strong>CP Watch List:</strong> {cp_watch_list_display}</p>
#                 </div>
#                 """, unsafe_allow_html=True)
            
#             st.markdown("---")
            
#             # Two-step confirmation for deletion
#             if 'delete_confirmed' not in st.session_state:
#                 st.session_state.delete_confirmed = False
            
#             # Reset confirmation state if surgeon selection changes
#             if 'last_selected_npi_remove' not in st.session_state:
#                 st.session_state.last_selected_npi_remove = selected_npi
#             elif st.session_state.last_selected_npi_remove != selected_npi:
#                 st.session_state.delete_confirmed = False
#                 st.session_state.last_selected_npi_remove = selected_npi
            
#             # Show success message if surgeon was just deleted (before confirmation UI)
#             if st.session_state.get('surgeon_deleted', False) and st.session_state.get('just_deleted', False):
#                 deleted_npi = st.session_state.get('deleted_npi', '')
#                 st.success(f"Surgeon with NPI: {deleted_npi} deleted successfully!")
#                 # Clear deletion state immediately after showing message
#                 st.session_state['surgeon_deleted'] = False
#                 st.session_state['deleted_npi'] = None
#                 st.session_state['just_deleted'] = False
#                 st.session_state.delete_confirmed = False
#                 st.session_state.last_selected_npi_remove = None
#                 st.rerun()
            
#             if not st.session_state.delete_confirmed:
#                 st.warning("⚠️ **Warning:** This action cannot be undone.")
                
#                 col_btn1, col_btn2, col_btn3 = st.columns([1, 1, 2])
#                 with col_btn1:
#                     if st.button("Confirm Deletion", type="primary", use_container_width=True):
#                         st.session_state.delete_confirmed = True
#                         st.rerun()
#                 with col_btn2:
#                     if st.button("Cancel", use_container_width=True):
#                         st.session_state.delete_confirmed = False
#                         st.rerun()
#             else:
#                 # Second confirmation step - combined into one warning
#                 st.error(f"⚠️ **FINAL CONFIRMATION REQUIRED**\n\nYou are about to permanently delete surgeon with NPI: **{selected_npi}**\n\nThis action **CANNOT** be undone. Are you absolutely sure?")
                
#                 col_btn1, col_btn2, col_btn3 = st.columns([1, 1, 2])
#                 with col_btn1:
#                     if st.button("Yes, Delete Surgeon", type="primary", use_container_width=True):
#                         if delete_surgeon(int(selected_npi)):
#                             st.session_state['surgeon_deleted'] = True
#                             st.session_state['deleted_npi'] = selected_npi
#                             st.session_state['just_deleted'] = True
#                             st.session_state.delete_confirmed = False
#                             st.session_state.last_selected_npi_remove = None
#                         st.rerun()
#                 with col_btn2:
#                     if st.button("Cancel", use_container_width=True):
#                         st.session_state.delete_confirmed = False
#                     st.rerun()
#     else:
#         st.info("No surgeons found in the roster.")

