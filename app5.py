"""
Streamlit App: Final Sheet Validator - University Courses
Validates Excel course sheets and finds common mistakes.
"""

import streamlit as st
import pandas as pd
import io
from typing import List, Dict, Tuple, Optional, Set
import re


# ============================================================================
# HELPER FUNCTIONS
# ============================================================================

def load_excel(file) -> Tuple[List[str], Dict[str, pd.DataFrame]]:
    """
    Load an Excel file and return sheet names and a dictionary of DataFrames.
    
    Args:
        file: Uploaded file object from Streamlit
        
    Returns:
        Tuple of (sheet_names, dict of sheet_name -> DataFrame)
    """
    try:
        excel_data = pd.read_excel(file, sheet_name=None, engine='openpyxl')
        sheet_names = list(excel_data.keys())
        return sheet_names, excel_data
    except Exception as e:
        st.error(f"Error loading Excel file: {str(e)}")
        return [], {}


def auto_detect_columns(df: pd.DataFrame) -> Dict[str, Optional[str]]:
    """
    Auto-detect columns by matching common column name patterns.
    
    Args:
        df: DataFrame with columns to detect
        
    Returns:
        Dictionary mapping logical roles to detected column names
    """
    mappings = {}
    columns = [str(col).strip() for col in df.columns]
    columns_lower = [col.lower() for col in columns]
    
    # Mapping patterns: (role, [possible column name patterns])
    patterns = {
        "Sl.No": ["sl.no", "sl no", "slno", "serial", "serial number", "s.no", "s no"],
        "Course": ["course", "course name", "course title"],
        "Course Link": ["course link", "link", "url", "course url", "courselink"],
        "Level": ["level", "course level", "degree level"],
        "Mode Of Education": ["mode of education", "mode", "education mode", "study mode"],
        "Duration": ["duration", "course duration", "length", "months"],
        "Intake": ["intake", "intakes", "start date", "start"],
        "Country": ["country", "nation"],
        "University": ["university", "university name", "institution"],
        "University Link": ["university link", "university url", "universitylink"],
        "Campus": ["campus", "location"],
        "City": ["city"],
        "Region": ["region", "state", "province"],
        "Subject": ["subject", "course subject", "discipline"],
        "First Year fee": ["first year fee", "first year", "fee", "tuition fee", "tuition"],
        "Scholarship": ["scholarship", "scholarships"],
        "Cost of living": ["cost of living", "living cost", "cost"],
        "Minimum Deposit": ["minimum deposit", "deposit", "min deposit"],
        "Credibilty interview": ["credibilty interview", "credibility interview", "credibilty", "credibility", "interview"],
        "Application Fee": ["application fee", "app fee", "fee"]
    }
    
    for role, patterns_list in patterns.items():
        mappings[role] = None
        for pattern in patterns_list:
            for i, col_lower in enumerate(columns_lower):
                if pattern in col_lower:
                    mappings[role] = columns[i]
                    break
            if mappings[role]:
                break
    
    return mappings


def build_column_mappings_ui(df: pd.DataFrame) -> Dict[str, Optional[str]]:
    """
    Build UI for column mapping with auto-detection and return the mappings dictionary.
    
    Args:
        df: DataFrame with columns to map
        
    Returns:
        Dictionary mapping logical roles to column names
    """
    # Auto-detect columns first
    auto_mappings = auto_detect_columns(df)
    columns = list(df.columns)
    columns_with_none = ["(None)"] + columns
    mappings = {}  # Initialize mappings dictionary
    
    st.subheader("📋 Column Mapping")
    st.markdown("Columns are auto-detected. Review and adjust if needed. **Required** mappings must be set for validation.")
    
    # Show expected columns
    with st.expander("📌 Expected Column Structure", expanded=False):
        st.markdown("""
        **The app expects these exact columns (in order):**
        1. Sl.No
        2. Country
        3. University Link
        4. University
        5. Campus
        6. City
        7. Region
        8. Subject
        9. Level
        10. Mode Of Education
        11. Course
        12. Course Link
        13. Duration
        14. First Year fee
        15. Scholarship
        16. Intake
        17. Cost of living
        18. Minimum Deposit
        19. Credibilty interview
        20. Application Fee
        """)
    
    # Show auto-detected columns
    detected_cols = [k for k, v in auto_mappings.items() if v]
    if detected_cols:
        st.success(f"✅ Auto-detected {len(detected_cols)} column(s): {', '.join(detected_cols)}")
    
    col1, col2 = st.columns(2)
    
    with col1:
        st.markdown("**Required Mappings:**")
        # Get current value or default to auto-detected
        slno_default = auto_mappings.get("Sl.No") or "(None)"
        slno_index = columns_with_none.index(slno_default) if slno_default in columns_with_none else 0
        mappings["Sl.No"] = st.selectbox(
            "Sl.No (Serial Number) *",
            options=columns_with_none,
            index=slno_index,
            help="Column containing serial numbers"
        )
        
        course_default = auto_mappings.get("Course") or "(None)"
        course_index = columns_with_none.index(course_default) if course_default in columns_with_none else 0
        mappings["Course"] = st.selectbox(
            "Course *",
            options=columns_with_none,
            index=course_index,
            help="Column containing course names"
        )
        
        link_default = auto_mappings.get("Course Link") or "(None)"
        link_index = columns_with_none.index(link_default) if link_default in columns_with_none else 0
        mappings["Course Link"] = st.selectbox(
            "Course Link *",
            options=columns_with_none,
            index=link_index,
            help="Column containing course URLs"
        )
        
        level_default = auto_mappings.get("Level") or "(None)"
        level_index = columns_with_none.index(level_default) if level_default in columns_with_none else 0
        mappings["Level"] = st.selectbox(
            "Level *",
            options=columns_with_none,
            index=level_index,
            help="Column identifying UG/PG/Foundation"
        )
        
        mode_default = auto_mappings.get("Mode Of Education") or "(None)"
        mode_index = columns_with_none.index(mode_default) if mode_default in columns_with_none else 0
        mappings["Mode Of Education"] = st.selectbox(
            "Mode Of Education *",
            options=columns_with_none,
            index=mode_index,
            help="Column with Full Time / Part Time"
        )
        
        duration_default = auto_mappings.get("Duration") or "(None)"
        duration_index = columns_with_none.index(duration_default) if duration_default in columns_with_none else 0
        mappings["Duration"] = st.selectbox(
            "Duration (months) *",
            options=columns_with_none,
            index=duration_index,
            help="Column with duration in months"
        )
        
        intake_default = auto_mappings.get("Intake") or "(None)"
        intake_index = columns_with_none.index(intake_default) if intake_default in columns_with_none else 0
        mappings["Intake"] = st.selectbox(
            "Intake *",
            options=columns_with_none,
            index=intake_index,
            help="Column with intake values (e.g., Jan, Sep)"
        )
    
    with col2:
        st.markdown("**Optional Mappings:**")
        # Only include the exact columns specified by user
        optional_fields = [
            "Country", "University Link", "University", "Campus", "City", "Region",
            "Subject", "First Year fee", "Scholarship", "Cost of living",
            "Minimum Deposit", "Credibilty interview", "Application Fee"
        ]
        for optional_field in optional_fields:
            default = auto_mappings.get(optional_field) or "(None)"
            default_index = columns_with_none.index(default) if default in columns_with_none else 0
            mappings[optional_field] = st.selectbox(
                optional_field,
                options=columns_with_none,
                index=default_index
            )
    
    # Convert "(None)" to None
    for key, value in mappings.items():
        if value == "(None)":
            mappings[key] = None
    
    return mappings


def get_validation_rules_config() -> Dict:
    """
    Get validation rules configuration from UI or defaults.
    
    Returns:
        Dictionary with validation rule settings
    """
    with st.expander("⚙️ Validation Rules", expanded=False):
        config = {}
        
        st.markdown("**A) Level-based Duration Rules (in MONTHS):**")
        col1, col2, col3 = st.columns(3)
        
        with col1:
            st.markdown("**Undergraduate:**")
            config["ug_min"] = st.number_input("Min months", value=24, min_value=0, key="ug_min")
            config["ug_max"] = st.number_input("Max months", value=60, min_value=0, key="ug_max")
        
        with col2:
            st.markdown("**Postgraduate:**")
            config["pg_min"] = st.number_input("Min months", value=9, min_value=0, key="pg_min")
            config["pg_max"] = st.number_input("Max months", value=36, min_value=0, key="pg_max")
        
        with col3:
            st.markdown("**Foundation:**")
            config["foundation_min"] = st.number_input("Min months", value=6, min_value=0, key="foundation_min")
            config["foundation_max"] = st.number_input("Max months", value=24, min_value=0, key="foundation_max")
        
        st.markdown("**B) Level Detection Keywords:**")
        col1, col2, col3 = st.columns(3)
        
        with col1:
            ug_keywords_text = st.text_area(
                "Undergraduate keywords (comma-separated)",
                value="Undergraduate, UG, Bachelor, BSc, BA, BEng, UG with Foundation, UG Year One, UG Top-Up",
                key="ug_keywords",
                height=100
            )
            config["ug_keywords"] = [k.strip() for k in ug_keywords_text.split(",") if k.strip()]
        
        with col2:
            pg_keywords_text = st.text_area(
                "Postgraduate keywords (comma-separated)",
                value="Postgraduate, PG, Masters, MSc, MA, MBA, Pre-Masters, Masters Top-Up, Masters in Research, DBA, PhD",
                key="pg_keywords",
                height=100
            )
            config["pg_keywords"] = [k.strip() for k in pg_keywords_text.split(",") if k.strip()]
        
        with col3:
            foundation_keywords_text = st.text_area(
                "Foundation keywords (comma-separated)",
                value="Foundation, Fd, Foundation Year, Pre-Sessional English",
                key="foundation_keywords",
                height=100
            )
            config["foundation_keywords"] = [k.strip() for k in foundation_keywords_text.split(",") if k.strip()]
        
        st.markdown("**C) Allowed Intake Values:**")
        allowed_intakes_text = st.text_input(
            "Allowed intake values (comma-separated)",
            value="Jan, May, Sep",
            key="allowed_intakes",
            help="Enter allowed intake values separated by commas"
        )
        config["allowed_intakes"] = [i.strip() for i in allowed_intakes_text.split(",") if i.strip()]
        
        return config


def detect_level_category(level_text: str, config: Dict) -> str:
    """
    Detect level category (UG, PG, Foundation, Unknown) from level text.
    
    Args:
        level_text: Text from Level column
        config: Configuration dictionary with keyword lists
        
    Returns:
        Category string: "UG", "PG", "Foundation", or "Unknown"
    """
    if pd.isna(level_text):
        return "Unknown"
    
    level_str = str(level_text).strip()
    level_upper = level_str.upper()
    
    # Check Foundation keywords first (to catch "Pre-Sessional English", "Foundation", etc.)
    for keyword in config.get("foundation_keywords", []):
        if keyword.upper() in level_upper:
            return "Foundation"
    
    # Check UG keywords (including "UG with Foundation", "UG Year One", "UG Top-Up")
    for keyword in config.get("ug_keywords", []):
        if keyword.upper() in level_upper:
            return "UG"
    
    # Check PG keywords (including "Pre-Masters", "Masters Top-Up", "Masters in Research", "DBA", "PhD")
    for keyword in config.get("pg_keywords", []):
        if keyword.upper() in level_upper:
            return "PG"
    
    return "Unknown"


def normalize_intakes(intake_text: str, config: Dict) -> List[str]:
    """
    Normalize and parse intake values from a cell.
    
    Args:
        intake_text: Raw intake text (e.g., "Jan, Sep" or "January & September")
        config: Configuration dictionary
        
    Returns:
        List of normalized intake tokens
    """
    if pd.isna(intake_text):
        return []
    
    text = str(intake_text).strip()
    if not text:
        return []
    
    # Split on comma, slash, ampersand, and newlines
    tokens = re.split(r'[,/&|\n]', text)
    
    # Normalize month names to short forms
    month_map = {
        "january": "Jan", "february": "Feb", "march": "Mar",
        "april": "Apr", "may": "May", "june": "Jun",
        "july": "Jul", "august": "Aug", "september": "Sep",
        "october": "Oct", "november": "Nov", "december": "Dec"
    }
    
    normalized = []
    for token in tokens:
        token = token.strip()
        if not token:
            continue
        
        # Try to normalize month name
        token_lower = token.lower()
        if token_lower in month_map:
            normalized.append(month_map[token_lower])
        else:
            # Capitalize first letter if it's already short form
            normalized.append(token.capitalize() if token else "")
    
    return normalized


def check_slno(df: pd.DataFrame, slno_col: str) -> List[Dict]:
    """
    Check Sl.No column for issues.
    
    Args:
        df: DataFrame
        slno_col: Column name for Sl.No
        
    Returns:
        List of issue dictionaries
    """
    issues = []
    
    if not slno_col or slno_col not in df.columns:
        return issues
    
    for idx, row in df.iterrows():
        slno_value = row[slno_col]
        excel_row = idx + 2  # Excel row number (0-based + 2)
        
        # Check for missing Sl.No
        if pd.isna(slno_value):
            issues.append({
                "row_index": idx,
                "excel_row": excel_row,
                "slno": None,
                "course": row.get("Course", ""),
                "course_link": row.get("Course Link", ""),
                "column": slno_col,
                "issue_type": "Missing Sl.No value",
                "details": "Sl.No is empty or missing"
            })
            continue
        
        # Try to convert to numeric
        try:
            slno_int = int(float(str(slno_value).strip()))
        except (ValueError, TypeError):
            issues.append({
                "row_index": idx,
                "excel_row": excel_row,
                "slno": slno_value,
                "course": row.get("Course", ""),
                "course_link": row.get("Course Link", ""),
                "column": slno_col,
                "issue_type": "Non-numeric Sl.No",
                "details": f"Sl.No value '{slno_value}' cannot be converted to integer"
            })
            continue
    
    # Check for duplicates
    numeric_slnos = []
    for idx, row in df.iterrows():
        slno_value = row[slno_col]
        if pd.notna(slno_value):
            try:
                slno_int = int(float(str(slno_value).strip()))
                numeric_slnos.append((idx, slno_int, slno_value))
            except (ValueError, TypeError):
                pass
    
    # Find duplicates
    slno_counts = {}
    for idx, slno_int, slno_value in numeric_slnos:
        if slno_int in slno_counts:
            slno_counts[slno_int].append((idx, slno_value))
        else:
            slno_counts[slno_int] = [(idx, slno_value)]
    
    for slno_int, occurrences in slno_counts.items():
        if len(occurrences) > 1:
            for idx, slno_value in occurrences:
                excel_row = idx + 2
                issues.append({
                    "row_index": idx,
                    "excel_row": excel_row,
                    "slno": slno_value,
                    "course": df.iloc[idx].get("Course", ""),
                    "course_link": df.iloc[idx].get("Course Link", ""),
                    "column": slno_col,
                    "issue_type": "Duplicate Sl.No value",
                    "details": f"Sl.No {slno_int} appears {len(occurrences)} times"
                })
    
    # Check for sequential numbering
    if numeric_slnos:
        sorted_slnos = sorted(numeric_slnos, key=lambda x: x[1])
        min_slno = sorted_slnos[0][1]
        expected_sequence = set(range(min_slno, min_slno + len(numeric_slnos)))
        actual_sequence = {slno_int for _, slno_int, _ in numeric_slnos}
        
        missing = expected_sequence - actual_sequence
        if missing:
            for idx, slno_int, slno_value in numeric_slnos:
                if slno_int not in expected_sequence or slno_int in missing:
                    excel_row = idx + 2
                    issues.append({
                        "row_index": idx,
                        "excel_row": excel_row,
                        "slno": slno_value,
                        "course": df.iloc[idx].get("Course", ""),
                        "course_link": df.iloc[idx].get("Course Link", ""),
                        "column": slno_col,
                        "issue_type": "Sl.No not sequential (gap or jump)",
                        "details": f"Expected sequential numbering starting from {min_slno}, but found gaps"
                    })
    
    return issues


def check_duplicates(df: pd.DataFrame, course_col: str, link_col: str) -> List[Dict]:
    """
    Check for duplicate courses based on Course + Course Link combination.
    
    Args:
        df: DataFrame
        course_col: Column name for Course
        link_col: Column name for Course Link
        
    Returns:
        List of issue dictionaries
    """
    issues = []
    
    if not course_col or not link_col:
        return issues
    
    if course_col not in df.columns or link_col not in df.columns:
        return issues
    
    # Create a combination key
    df_copy = df.copy()
    df_copy["_combo_key"] = (
        df_copy[course_col].astype(str).fillna("") + "|||" +
        df_copy[link_col].astype(str).fillna("")
    )
    
    # Find duplicates
    duplicates = df_copy[df_copy.duplicated(subset=["_combo_key"], keep=False)]
    
    if not duplicates.empty:
        # Group by combo key
        grouped = duplicates.groupby("_combo_key")
        for combo_key, group in grouped:
            # Get first occurrence as reference
            first_idx = group.index[0]
            first_excel_row = first_idx + 2
            
            # Flag all subsequent occurrences
            for idx in group.index[1:]:
                excel_row = idx + 2
                issues.append({
                    "row_index": idx,
                    "excel_row": excel_row,
                    "slno": df.iloc[idx].get("Sl.No", ""),
                    "course": df.iloc[idx].get(course_col, ""),
                    "course_link": df.iloc[idx].get(link_col, ""),
                    "column": f"{course_col} + {link_col}",
                    "issue_type": "Duplicate row",
                    "details": f"Same Course + Course Link as row {first_excel_row} (Sl.No {df.iloc[first_idx].get('Sl.No', 'N/A')})"
                })
    
    return issues


def validate_row(
    row: pd.Series,
    idx: int,
    mappings: Dict[str, Optional[str]],
    config: Dict,
    df: pd.DataFrame
) -> List[Dict]:
    """
    Validate a single row and return list of issues.
    
    Args:
        row: Row Series from DataFrame
        idx: Row index
        mappings: Column mappings dictionary
        config: Validation rules configuration
        df: Full DataFrame (for context)
        
    Returns:
        List of issue dictionaries
    """
    issues = []
    excel_row = idx + 2
    
    # Helper to get mapped column value
    def get_value(role: str):
        col = mappings.get(role)
        if col and col in df.columns:
            return row[col]
        return None
    
    # 1. Check missing required fields
    required_fields = ["Sl.No", "Course", "Course Link", "Level", "Mode Of Education", "Duration", "Intake"]
    for field in required_fields:
        col = mappings.get(field)
        if col and col in df.columns:
            value = row[col]
            if pd.isna(value) or (isinstance(value, str) and not value.strip()):
                issues.append({
                    "row_index": idx,
                    "excel_row": excel_row,
                    "slno": get_value("Sl.No"),
                    "course": get_value("Course"),
                    "course_link": get_value("Course Link"),
                    "column": col,
                    "issue_type": "Missing required field",
                    "details": f"Required field '{field}' is empty"
                })
    
    # 2. Duration format and range checks
    duration_col = mappings.get("Duration")
    if duration_col and duration_col in df.columns:
        duration_value = row[duration_col]
        
        if pd.notna(duration_value):
            # Try to extract numeric value
            duration_str = str(duration_value).strip()
            # Try to extract number from strings like "3 months", "2 years"
            numeric_match = re.search(r'(\d+(?:\.\d+)?)', duration_str)
            
            if numeric_match:
                try:
                    duration_numeric = float(numeric_match.group(1))
                    # If original contains "year" or "yr", convert to months
                    if re.search(r'year|yr', duration_str, re.IGNORECASE):
                        duration_numeric *= 12
                    
                    # Check against level-based ranges
                    level_col = mappings.get("Level")
                    if level_col and level_col in df.columns:
                        level_text = row[level_col]
                        category = detect_level_category(level_text, config)
                        
                        if category == "UG":
                            min_dur = config.get("ug_min", 24)
                            max_dur = config.get("ug_max", 60)
                            if duration_numeric < min_dur or duration_numeric > max_dur:
                                issues.append({
                                    "row_index": idx,
                                    "excel_row": excel_row,
                                    "slno": get_value("Sl.No"),
                                    "course": get_value("Course"),
                                    "course_link": get_value("Course Link"),
                                    "column": duration_col,
                                    "issue_type": "Suspicious duration for UG",
                                    "details": f"UG course duration {duration_numeric} months – expected between {min_dur} and {max_dur}"
                                })
                        elif category == "PG":
                            min_dur = config.get("pg_min", 9)
                            max_dur = config.get("pg_max", 36)
                            if duration_numeric < min_dur or duration_numeric > max_dur:
                                issues.append({
                                    "row_index": idx,
                                    "excel_row": excel_row,
                                    "slno": get_value("Sl.No"),
                                    "course": get_value("Course"),
                                    "course_link": get_value("Course Link"),
                                    "column": duration_col,
                                    "issue_type": "Suspicious duration for PG",
                                    "details": f"PG course duration {duration_numeric} months – expected between {min_dur} and {max_dur}"
                                })
                        elif category == "Foundation":
                            min_dur = config.get("foundation_min", 6)
                            max_dur = config.get("foundation_max", 24)
                            if duration_numeric < min_dur or duration_numeric > max_dur:
                                issues.append({
                                    "row_index": idx,
                                    "excel_row": excel_row,
                                    "slno": get_value("Sl.No"),
                                    "course": get_value("Course"),
                                    "course_link": get_value("Course Link"),
                                    "column": duration_col,
                                    "issue_type": "Suspicious duration for Foundation",
                                    "details": f"Foundation course duration {duration_numeric} months – expected between {min_dur} and {max_dur}"
                                })
                        
                        # Check for extreme values
                        if duration_numeric > 120:
                            issues.append({
                                "row_index": idx,
                                "excel_row": excel_row,
                                "slno": get_value("Sl.No"),
                                "course": get_value("Course"),
                                "course_link": get_value("Course Link"),
                                "column": duration_col,
                                "issue_type": "Extreme duration value",
                                "details": f"Duration {duration_numeric} months seems extremely long (expected max 120 months)"
                            })
                        
                        # Check for suspiciously short durations (like "3 months")
                        if duration_numeric < 6:
                            level_col_check = mappings.get("Level")
                            if level_col_check and level_col_check in df.columns:
                                level_text_check = row[level_col_check]
                                category_check = detect_level_category(level_text_check, config)
                                # Only flag if it's not Foundation (Foundation can be short)
                                if category_check != "Foundation":
                                    issues.append({
                                        "row_index": idx,
                                        "excel_row": excel_row,
                                        "slno": get_value("Sl.No"),
                                        "course": get_value("Course"),
                                        "course_link": get_value("Course Link"),
                                        "column": duration_col,
                                        "issue_type": "Suspiciously short duration",
                                        "details": f"Duration is only {duration_numeric} months - this seems unusually short for a {category_check} course. Please verify if this is correct."
                                    })
                except (ValueError, TypeError):
                    pass
            
            # Check if it's non-numeric format
            if not numeric_match:
                issues.append({
                    "row_index": idx,
                    "excel_row": excel_row,
                    "slno": get_value("Sl.No"),
                    "course": get_value("Course"),
                    "course_link": get_value("Course Link"),
                    "column": duration_col,
                    "issue_type": "Non-numeric duration value",
                    "details": f"Duration value '{duration_value}' cannot be converted to numeric months"
                })
    
    # 3. Intake validation
    intake_col = mappings.get("Intake")
    if intake_col and intake_col in df.columns:
        intake_value = row[intake_col]
        if pd.notna(intake_value):
            normalized_intakes = normalize_intakes(intake_value, config)
            allowed_intakes = config.get("allowed_intakes", [])
            allowed_set = {i.strip().capitalize() for i in allowed_intakes}
            
            for intake_token in normalized_intakes:
                if intake_token.capitalize() not in allowed_set:
                    issues.append({
                        "row_index": idx,
                        "excel_row": excel_row,
                        "slno": get_value("Sl.No"),
                        "course": get_value("Course"),
                        "course_link": get_value("Course Link"),
                        "column": intake_col,
                        "issue_type": "Invalid intake value",
                        "details": f"Intake token '{intake_token}' not in allowed list: {', '.join(allowed_intakes)}"
                    })
    
    # 4. URL format validation
    link_col = mappings.get("Course Link")
    if link_col and link_col in df.columns:
        link_value = row[link_col]
        if pd.notna(link_value):
            link_str = str(link_value).strip()
            if link_str and not (link_str.startswith("http://") or link_str.startswith("https://")):
                issues.append({
                    "row_index": idx,
                    "excel_row": excel_row,
                    "slno": get_value("Sl.No"),
                    "course": get_value("Course"),
                    "course_link": link_str,
                    "column": link_col,
                    "issue_type": "Invalid course link URL",
                    "details": "Course link must start with http:// or https://"
                })
    
    # 5. Unwanted course types in URLs (PGCert/PGDip/Dip)
    if link_col and link_col in df.columns:
        link_value = row[link_col]
        if pd.notna(link_value):
            link_lower = str(link_value).lower()
            suspicious_patterns = ["pgcert", "pg dip", "pgdip", "diploma", "/dip"]
            matched_patterns = [p for p in suspicious_patterns if p in link_lower]
            
            if matched_patterns:
                issues.append({
                    "row_index": idx,
                    "excel_row": excel_row,
                    "slno": get_value("Sl.No"),
                    "course": get_value("Course"),
                    "course_link": get_value("Course Link"),
                    "column": link_col,
                    "issue_type": "Unwanted course type (PGCert/PGDip/Dip) in link",
                    "details": f"Link contains suspicious patterns: {', '.join(matched_patterns)}"
                })
    
    # 6. Level validation - check for typos or invalid values
    level_col = mappings.get("Level")
    if level_col and level_col in df.columns:
        level_value = row[level_col]
        if pd.notna(level_value):
            level_str = str(level_value).strip()
            level_upper = level_str.upper()
            
            # Expected level values (case-insensitive matching)
            expected_levels = [
                "Pre-Sessional English", "Pre-Sessional", "Pre Sessional English",
                "Foundation", "Foundation Year",
                "UG with Foundation", "UG With Foundation",
                "Undergraduate", "UG",
                "UG Year One", "UG Year 1",
                "UG Top-Up", "UG Top Up",
                "Pre-Masters", "Pre Masters",
                "Postgraduate", "PG",
                "Masters Top-Up", "Masters Top Up",
                "Masters in Research", "Masters In Research",
                "DBA",
                "PhD", "Ph.D", "Doctorate"
            ]
            
            # Check if level matches any expected value (case-insensitive)
            level_matched = False
            for expected in expected_levels:
                if expected.upper() == level_upper or expected.upper() in level_upper:
                    level_matched = True
                    break
            
            # Also check if it matches any of the configured keywords
            if not level_matched:
                all_keywords = (config.get("ug_keywords", []) + 
                              config.get("pg_keywords", []) + 
                              config.get("foundation_keywords", []))
                for keyword in all_keywords:
                    if keyword.upper() in level_upper:
                        level_matched = True
                        break
            
            # If still not matched, flag as potential typo
            if not level_matched:
                issues.append({
                    "row_index": idx,
                    "excel_row": excel_row,
                    "slno": get_value("Sl.No"),
                    "course": get_value("Course"),
                    "course_link": get_value("Course Link"),
                    "column": level_col,
                    "issue_type": "Invalid or suspicious Level value",
                    "details": f"Level value '{level_value}' may be a typo or invalid. Expected values include: Pre-Sessional English, Foundation, UG with Foundation, Undergraduate, UG Year One, UG Top-Up, Pre-Masters, Postgraduate, Masters Top-Up, Masters in Research, DBA, PhD"
                })
    
    return issues


def classify_all_rows_by_level(df: pd.DataFrame, level_col: str, config: Dict) -> pd.Series:
    """
    Classify all rows by level category.
    
    Args:
        df: DataFrame
        level_col: Column name for Level
        config: Configuration dictionary
        
    Returns:
        Series with category for each row index
    """
    if not level_col or level_col not in df.columns:
        return pd.Series(index=df.index, data="Unknown")
    
    categories = df[level_col].apply(lambda x: detect_level_category(x, config))
    return categories


# ============================================================================
# STREAMLIT UI
# ============================================================================

def main():
    st.set_page_config(
        page_title="Final Sheet Validator – University Courses",
        page_icon="✅",
        layout="wide"
    )
    
    # Title and Description
    st.title("✅ Final Sheet Validator – University Courses")
    st.markdown("""
    Upload your final/proper Excel sheet and this tool will check for common issues like wrong durations, 
    invalid intakes, invalid modes, unwanted PGCert/PGDip/Dip links, and format problems. 
    It also lets you inspect courses by level and duration.
    """)
    
    st.divider()
    
    # File Upload
    uploaded_file = st.file_uploader(
        "Upload final/proper Excel sheet",
        type=["xlsx", "xls"],
        help="Upload an Excel file (.xlsx or .xls)"
    )
    
    if not uploaded_file:
        st.info("Please upload a final/proper Excel sheet to validate.")
        return
    
    # Load Excel
    try:
        sheet_names, excel_data = load_excel(uploaded_file)
        
        if not sheet_names:
            st.error("Failed to load Excel file. Please check the file format.")
            return
        
        # Store all sheets in session state
        st.session_state['excel_data'] = excel_data
        st.session_state['sheet_names'] = sheet_names
        
        # Sheet Selection - Always show, even for single sheet
        st.subheader("📑 Sheet Selection")
        if len(sheet_names) > 1:
            # Get current selection from session state or default to first
            current_index = 0
            if 'selected_sheet' in st.session_state and st.session_state['selected_sheet'] in sheet_names:
                current_index = sheet_names.index(st.session_state['selected_sheet'])
            
            selected_sheet = st.selectbox(
                "Select sheet to validate and filter",
                options=sheet_names,
                index=current_index,
                key="sheet_selector",
                help="Choose which sheet to validate and filter courses from"
            )
            st.info(f"📄 **{len(sheet_names)} sheet(s) available.** Currently viewing: **{selected_sheet}**")
        else:
            selected_sheet = sheet_names[0]
            st.info(f"📄 **1 sheet available:** {selected_sheet}")
        
        # Store selected sheet in session state
        st.session_state['selected_sheet'] = selected_sheet
        
        df = excel_data[selected_sheet].copy()
        
        # Column Name Validation - Check if column names match exactly
        st.subheader("✅ Column Name Validation")
        
        # Expected column names (exact order and spelling)
        expected_columns = [
            "Sl.No", "Country", "University Link", "University", "Campus", "City", "Region",
            "Subject", "Level", "Mode Of Education", "Course", "Course Link", "Duration",
            "First Year fee", "Scholarship", "Intake", "Cost of living", "Minimum Deposit",
            "Credibilty interview", "Application Fee"
        ]
        
        # Get actual column names from sheet
        actual_columns = [str(col).strip() for col in df.columns]
        
        # Check for exact match
        if actual_columns == expected_columns:
            st.success("✅ **Column names are OK - No spelling mistakes found!**")
            st.info(f"All {len(expected_columns)} columns match exactly with the expected structure.")
        else:
            # Find differences
            missing_columns = [col for col in expected_columns if col not in actual_columns]
            extra_columns = [col for col in actual_columns if col not in expected_columns]
            wrong_order = []
            
            # Check for columns that exist but in wrong position
            for i, expected_col in enumerate(expected_columns):
                if i < len(actual_columns) and actual_columns[i] != expected_col:
                    if expected_col in actual_columns:
                        wrong_order.append(f"Expected '{expected_col}' at position {i+1}, but found '{actual_columns[i]}'")
            
            # Check for spelling variations
            spelling_issues = []
            for expected_col in expected_columns:
                if expected_col not in actual_columns:
                    # Try to find similar column names
                    for actual_col in actual_columns:
                        if expected_col.lower() == actual_col.lower():
                            spelling_issues.append(f"Spelling mismatch: Found '{actual_col}' but expected '{expected_col}'")
                        elif expected_col.lower().replace(" ", "") == actual_col.lower().replace(" ", ""):
                            spelling_issues.append(f"Spacing issue: Found '{actual_col}' but expected '{expected_col}'")
            
            # Display errors
            st.error("❌ **Column name issues found!**")
            
            if missing_columns:
                st.warning(f"**Missing columns ({len(missing_columns)}):** {', '.join(missing_columns)}")
            
            if extra_columns:
                st.warning(f"**Extra columns found ({len(extra_columns)}):** {', '.join(extra_columns)}")
            
            if spelling_issues:
                for issue in spelling_issues:
                    st.warning(f"**{issue}**")
            
            if wrong_order:
                st.warning(f"**Column order issues ({len(wrong_order)}):**")
                for issue in wrong_order[:5]:  # Show first 5
                    st.write(f"  - {issue}")
                if len(wrong_order) > 5:
                    st.write(f"  ... and {len(wrong_order) - 5} more")
            
            # Show comparison table
            with st.expander("📋 Column Comparison", expanded=True):
                comparison_data = []
                max_len = max(len(expected_columns), len(actual_columns))
                for i in range(max_len):
                    expected = expected_columns[i] if i < len(expected_columns) else ""
                    actual = actual_columns[i] if i < len(actual_columns) else ""
                    match = "✅" if expected == actual else "❌"
                    comparison_data.append({
                        "Position": i + 1,
                        "Expected Column": expected,
                        "Actual Column": actual,
                        "Match": match
                    })
                comparison_df = pd.DataFrame(comparison_data)
                st.dataframe(comparison_df, use_container_width=True, hide_index=True)
        
        st.divider()
        
        # Show preview
        st.subheader("📊 Data Preview")
        st.dataframe(df.head(30), use_container_width=True)
        st.caption(f"Sheet '{selected_sheet}' contains {len(df)} rows and {len(df.columns)} columns.")
        
        # Column Mapping
        mappings = build_column_mappings_ui(df)
        
        # Check required mappings
        required_mappings = ["Sl.No", "Course", "Course Link", "Level", "Mode Of Education", "Duration", "Intake"]
        missing_required = [m for m in required_mappings if not mappings.get(m)]
        
        if missing_required:
            st.warning(f"⚠️ Please map all required columns before running validation. Missing: {', '.join(missing_required)}")
            st.stop()
        
        # Add mapped columns to df for easier access
        for role, col in mappings.items():
            if col and col in df.columns:
                df[role] = df[col]
        
        # Validation Rules Configuration
        config = get_validation_rules_config()
        
        st.divider()
        
        # Run Validation Button
        if st.button("🔍 Run Validation", type="primary", use_container_width=True):
            with st.spinner("Running validation checks..."):
                validation_results = {}
                
                # 1. Sl.No validation
                slno_col = mappings.get("Sl.No")
                if slno_col and slno_col in df.columns:
                    slno_issues = []
                    for idx, row in df.iterrows():
                        excel_row = idx + 2
                        slno_value = row[slno_col]
                        if pd.isna(slno_value):
                            slno_issues.append(f"Row {excel_row}: Sl.No is empty")
                        else:
                            try:
                                int(float(str(slno_value).strip()))
                            except (ValueError, TypeError):
                                slno_issues.append(f"Row {excel_row}: Sl.No '{slno_value}' is not numeric")
                    validation_results["Sl.No"] = {
                        "status": "✅ OK" if not slno_issues else "❌ Errors Found",
                        "issues": slno_issues,
                        "message": f"All Sl.No values are valid" if not slno_issues else f"Found {len(slno_issues)} error(s)"
                    }
                
                # 2. University Link - check if all are same or different
                univ_link_col = mappings.get("University Link")
                if univ_link_col and univ_link_col in df.columns:
                    links = df[univ_link_col].dropna().astype(str).str.strip()
                    unique_links = links.unique()
                    if len(unique_links) == 1:
                        validation_results["University Link"] = {
                            "status": "✅ OK",
                            "issues": [],
                            "message": f"All University Links are the same: {unique_links[0]}"
                        }
                    else:
                        validation_results["University Link"] = {
                            "status": "⚠️ Different Links",
                            "issues": [f"Found {len(unique_links)} different University Links"],
                            "message": f"University Links are not all the same. Found {len(unique_links)} unique link(s)"
                        }
                
                # 3. University name - check if all are same or different
                univ_col = mappings.get("University")
                if univ_col and univ_col in df.columns:
                    univ_names = df[univ_col].dropna().astype(str).str.strip()
                    unique_names = univ_names.unique()
                    if len(unique_names) == 1:
                        validation_results["University"] = {
                            "status": "✅ OK",
                            "issues": [],
                            "message": f"All University names are the same: {unique_names[0]}"
                        }
                    else:
                        validation_results["University"] = {
                            "status": "⚠️ Different Names",
                            "issues": [f"Found {len(unique_names)} different University names"],
                            "message": f"University names are not all the same. Found {len(unique_names)} unique name(s)"
                        }
                
                # 4. Campus - display count
                campus_col = mappings.get("Campus")
                if campus_col and campus_col in df.columns:
                    campuses = df[campus_col].dropna().astype(str).str.strip()
                    unique_campuses = campuses.unique()
                    validation_results["Campus"] = {
                        "status": "ℹ️ Info",
                        "issues": [],
                        "message": f"Found {len(unique_campuses)} unique campus(es): {', '.join(unique_campuses[:10])}{'...' if len(unique_campuses) > 10 else ''}"
                    }
                
                # 5. Region - strictly check for 4 regions only
                region_col = mappings.get("Region")
                if region_col and region_col in df.columns:
                    allowed_regions = ["England", "Scotland", "Wales", "Northern Ireland"]
                    region_issues = []
                    for idx, row in df.iterrows():
                        excel_row = idx + 2
                        region_value = row[region_col]
                        if pd.isna(region_value) or str(region_value).strip() == "":
                            region_issues.append(f"Row {excel_row}: Region is empty")
                        else:
                            region_str = str(region_value).strip()
                            if region_str not in allowed_regions:
                                region_issues.append(f"Row {excel_row}: Region '{region_str}' is not allowed. Must be one of: {', '.join(allowed_regions)}")
                    validation_results["Region"] = {
                        "status": "✅ OK" if not region_issues else "❌ Errors Found",
                        "issues": region_issues,
                        "message": f"All regions are valid" if not region_issues else f"Found {len(region_issues)} error(s)"
                    }
                
                # 6. Level - only accept specified levels
                level_col = mappings.get("Level")
                if level_col and level_col in df.columns:
                    allowed_levels = [
                        "Pre-Sessional English", "Foundation", "UG with Foundation",
                        "Undergraduate", "UG", "UG Year One", "UG Top-Up",
                        "Pre-Masters", "Postgraduate", "PG", "Masters Top-Up",
                        "Masters in Research", "DBA", "PhD"
                    ]
                    level_issues = []
                    for idx, row in df.iterrows():
                        excel_row = idx + 2
                        level_value = row[level_col]
                        if pd.isna(level_value) or str(level_value).strip() == "":
                            level_issues.append(f"Row {excel_row}: Level is empty")
                        else:
                            level_str = str(level_value).strip()
                            if level_str not in allowed_levels:
                                level_issues.append(f"Row {excel_row}: Level '{level_str}' is not allowed. Must be one of the specified levels.")
                    validation_results["Level"] = {
                        "status": "✅ OK" if not level_issues else "❌ Errors Found",
                        "issues": level_issues,
                        "message": f"All levels are valid" if not level_issues else f"Found {len(level_issues)} error(s)"
                    }
                
                # 7. Mode Of Education - only "On Campus" allowed
                mode_col = mappings.get("Mode Of Education")
                if mode_col and mode_col in df.columns:
                    mode_issues = []
                    for idx, row in df.iterrows():
                        excel_row = idx + 2
                        mode_value = row[mode_col]
                        if pd.isna(mode_value) or str(mode_value).strip() == "":
                            mode_issues.append(f"Row {excel_row}: Mode Of Education is empty")
                        else:
                            mode_str = str(mode_value).strip()
                            if mode_str != "On Campus":
                                mode_issues.append(f"Row {excel_row}: Mode Of Education '{mode_str}' is not allowed. Only 'On Campus' is accepted.")
                    validation_results["Mode Of Education"] = {
                        "status": "✅ OK" if not mode_issues else "❌ Errors Found",
                        "issues": mode_issues,
                        "message": f"All Mode Of Education values are 'On Campus'" if not mode_issues else f"Found {len(mode_issues)} error(s)"
                    }
                
                # 8. Course - must include award (like BSc, MA, etc.)
                course_col = mappings.get("Course")
                if course_col and course_col in df.columns:
                    # Common award patterns
                    award_patterns = [
                        r'\bBSc\b', r'\bBA\b', r'\bBEng\b', r'\bBBA\b', r'\bLLB\b',
                        r'\bMSc\b', r'\bMA\b', r'\bMBA\b', r'\bMEng\b', r'\bMRes\b',
                        r'\bPhD\b', r'\bDBA\b', r'\bFoundation\b', r'\b(Hons)\b', r'\bHonours\b'
                    ]
                    course_issues = []
                    for idx, row in df.iterrows():
                        excel_row = idx + 2
                        course_value = row[course_col]
                        if pd.isna(course_value) or str(course_value).strip() == "":
                            course_issues.append(f"Row {excel_row}: Course is empty")
                        else:
                            course_str = str(course_value).strip()
                            has_award = any(re.search(pattern, course_str, re.IGNORECASE) for pattern in award_patterns)
                            if not has_award:
                                course_issues.append(f"Row {excel_row}: Course '{course_str}' does not contain an award (like BSc, MA, etc.)")
                    validation_results["Course"] = {
                        "status": "✅ OK" if not course_issues else "❌ Errors Found",
                        "issues": course_issues,
                        "message": f"All courses contain awards" if not course_issues else f"Found {len(course_issues)} error(s)"
                    }
                
                # 9. Course Link - already handled (URL validation, unwanted patterns)
                link_col = mappings.get("Course Link")
                if link_col and link_col in df.columns:
                    link_issues = []
                    for idx, row in df.iterrows():
                        excel_row = idx + 2
                        link_value = row[link_col]
                        if pd.isna(link_value) or str(link_value).strip() == "":
                            link_issues.append(f"Row {excel_row}: Course Link is empty")
                        else:
                            link_str = str(link_value).strip()
                            if not (link_str.startswith("http://") or link_str.startswith("https://")):
                                link_issues.append(f"Row {excel_row}: Course Link '{link_str}' is not a valid URL")
                            # Check for unwanted patterns
                            link_lower = link_str.lower()
                            suspicious_patterns = ["pgcert", "pg dip", "pgdip", "diploma", "/dip"]
                            matched = [p for p in suspicious_patterns if p in link_lower]
                            if matched:
                                link_issues.append(f"Row {excel_row}: Course Link contains unwanted patterns: {', '.join(matched)}")
                    validation_results["Course Link"] = {
                        "status": "✅ OK" if not link_issues else "❌ Errors Found",
                        "issues": link_issues,
                        "message": f"All Course Links are valid" if not link_issues else f"Found {len(link_issues)} error(s)"
                    }
                
                # 10. Duration - must have numbers
                duration_col = mappings.get("Duration")
                if duration_col and duration_col in df.columns:
                    duration_issues = []
                    for idx, row in df.iterrows():
                        excel_row = idx + 2
                        duration_value = row[duration_col]
                        if pd.isna(duration_value) or str(duration_value).strip() == "":
                            duration_issues.append(f"Row {excel_row}: Duration is empty")
                        else:
                            duration_str = str(duration_value).strip()
                            if not re.search(r'\d', duration_str):
                                duration_issues.append(f"Row {excel_row}: Duration '{duration_str}' does not contain any numbers")
                    validation_results["Duration"] = {
                        "status": "✅ OK" if not duration_issues else "❌ Errors Found",
                        "issues": duration_issues,
                        "message": f"All durations contain numbers" if not duration_issues else f"Found {len(duration_issues)} error(s)"
                    }
                
                # 11. Empty rows - check for completely empty rows
                empty_row_issues = []
                for idx, row in df.iterrows():
                    excel_row = idx + 2
                    if row.isna().all() or (row.astype(str).str.strip() == "").all():
                        empty_row_issues.append(f"Row {excel_row}: Row is completely empty")
                validation_results["Empty Rows"] = {
                    "status": "✅ OK" if not empty_row_issues else "❌ Errors Found",
                    "issues": empty_row_issues,
                    "message": f"No empty rows found" if not empty_row_issues else f"Found {len(empty_row_issues)} empty row(s)"
                }
                
                # Store in session state
                st.session_state['validation_results'] = validation_results
                st.session_state['df_validated'] = df
                st.session_state['mappings'] = mappings
                st.session_state['selected_sheet'] = selected_sheet
                st.rerun()
        
        # Display Results if validation has been run
        if 'validation_results' in st.session_state:
            validation_results = st.session_state['validation_results']
            df_validated = st.session_state['df_validated']
            
            st.divider()
            st.subheader("📋 Step-by-Step Validation Results")
            
            # Display each validation step
            validation_order = [
                "Sl.No", "University Link", "University", "Campus", 
                "Region", "Level", "Mode Of Education", "Course", 
                "Course Link", "Duration", "Empty Rows"
            ]
            
            all_issues_list = []
            
            for step_name in validation_order:
                if step_name in validation_results:
                    result = validation_results[step_name]
                    
                    # Create expander for each step
                    with st.expander(f"{result['status']} {step_name}: {result['message']}", expanded=result['status'] != "✅ OK"):
                        if result['issues']:
                            st.error(f"**Found {len(result['issues'])} issue(s):**")
                            for issue in result['issues']:
                                st.write(f"  - {issue}")
                                all_issues_list.append({
                                    "Step": step_name,
                                    "Issue": issue
                                })
                        else:
                            st.success("No issues found.")
            
            # Download all issues
            if all_issues_list:
                st.divider()
                st.subheader("💾 Download All Issues")
                col1, col2 = st.columns(2)
                
                with col1:
                    # CSV download
                    issues_df = pd.DataFrame(all_issues_list)
                    csv_buffer = io.StringIO()
                    issues_df.to_csv(csv_buffer, index=False)
                    st.download_button(
                        label="📥 Download as CSV",
                        data=csv_buffer.getvalue(),
                        file_name="validation_issues.csv",
                        mime="text/csv"
                    )
                
                with col2:
                    # Excel download
                    excel_buffer = io.BytesIO()
                    with pd.ExcelWriter(excel_buffer, engine='openpyxl') as writer:
                        issues_df.to_excel(writer, index=False, sheet_name='Validation Issues')
                    excel_buffer.seek(0)
                    st.download_button(
                        label="📥 Download as Excel",
                        data=excel_buffer,
                        file_name="validation_issues.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )
            
            # Summary
            total_errors = sum(len(r['issues']) for r in validation_results.values() if r['status'] == "❌ Errors Found")
            if total_errors == 0:
                st.success("🎉 All validations passed! No errors found.")
            
            # Level and Duration Selection Feature
            st.divider()
            st.subheader("🔍 Filter Courses by Level and Duration")
            
            mappings = st.session_state.get('mappings', {})
            excel_data_all = st.session_state.get('excel_data', {})
            selected_sheet_name = st.session_state.get('selected_sheet', '')
            sheet_names_list = st.session_state.get('sheet_names', [])
            
            level_col = mappings.get("Level")
            duration_col = mappings.get("Duration")
            intake_col = mappings.get("Intake")
            
            # Sheet selection for filtering (use the same selected sheet or allow switching)
            if len(sheet_names_list) > 1:
                current_filter_index = 0
                if selected_sheet_name in sheet_names_list:
                    current_filter_index = sheet_names_list.index(selected_sheet_name)
                
                selected_sheet_for_filter = st.selectbox(
                    "Select Sheet to Filter Courses",
                    options=sheet_names_list,
                    index=current_filter_index,
                    key="filter_sheet_selector",
                    help="Select which sheet to filter courses from. You can switch sheets here."
                )
                
                # Show current sheet info
                if selected_sheet_for_filter == selected_sheet_name:
                    st.info(f"📄 Currently filtering from sheet: **{selected_sheet_for_filter}** (same as validated sheet)")
                else:
                    st.warning(f"⚠️ **Note:** You're filtering from sheet **{selected_sheet_for_filter}**, but validation was run on sheet **{selected_sheet_name}**. To validate this sheet, select it at the top and click 'Run Validation'.")
                
                df_to_filter = excel_data_all[selected_sheet_for_filter].copy()
                # Apply mappings to this sheet
                for role, col in mappings.items():
                    if col and col in df_to_filter.columns:
                        df_to_filter[role] = df_to_filter[col]
            else:
                df_to_filter = df_validated.copy()
                selected_sheet_for_filter = selected_sheet_name
            
            if level_col and level_col in df_to_filter.columns and duration_col and duration_col in df_to_filter.columns:
                # Step 1: Get unique levels from the sheet
                unique_levels = df_to_filter[level_col].dropna().unique()
                unique_levels = sorted([str(lev).strip() for lev in unique_levels if str(lev).strip()])
                
                if unique_levels:
                    # Step 2: User selects a level
                    selected_level = st.selectbox(
                        f"Select Level (from sheet: {selected_sheet_for_filter})",
                        options=unique_levels,
                        help="Select a level to filter courses"
                    )
                    
                    # Filter by selected level
                    filtered_df = df_to_filter[df_to_filter[level_col].astype(str).str.strip() == selected_level].copy()
                    
                    if len(filtered_df) > 0:
                        st.info(f"Found {len(filtered_df)} course(s) with level '{selected_level}' in sheet '{selected_sheet_for_filter}'.")
                        
                        # Step 3: Extract and show distinct durations for this level
                        durations_data = []
                        duration_counts = {}  # Count courses per duration
                        
                        for idx, row in filtered_df.iterrows():
                            dur_value = row[duration_col]
                            if pd.notna(dur_value):
                                dur_str = str(dur_value).strip()
                                # Extract numeric value
                                numeric_match = re.search(r'(\d+(?:\.\d+)?)', dur_str)
                                if numeric_match:
                                    try:
                                        dur_numeric = float(numeric_match.group(1))
                                        # Convert years to months if needed
                                        if re.search(r'year|yr', dur_str, re.IGNORECASE):
                                            dur_numeric *= 12
                                        durations_data.append((idx, dur_numeric, dur_str))
                                        # Count courses per duration
                                        if dur_numeric not in duration_counts:
                                            duration_counts[dur_numeric] = 0
                                        duration_counts[dur_numeric] += 1
                                    except (ValueError, TypeError):
                                        durations_data.append((idx, None, dur_str))
                                else:
                                    durations_data.append((idx, None, dur_str))
                        
                        if durations_data:
                            # Get unique numeric durations (sorted)
                            unique_durations = sorted(set(d for _, d, _ in durations_data if d is not None))
                            
                            if unique_durations:
                                # Show duration summary table
                                st.markdown("**📊 Duration Summary for this Level:**")
                                duration_summary = []
                                for dur in unique_durations:
                                    count = duration_counts.get(dur, 0)
                                    duration_summary.append({
                                        "Duration (months)": f"{dur}",
                                        "Number of Courses": count
                                    })
                                summary_df = pd.DataFrame(duration_summary)
                                st.dataframe(summary_df, use_container_width=True, hide_index=True)
                                
                                # Step 4: User selects a duration
                                selected_duration = st.selectbox(
                                    f"Select Duration (months) for level '{selected_level}'",
                                    options=unique_durations,
                                    format_func=lambda x: f"{x} months ({duration_counts.get(x, 0)} course(s))",
                                    help="Select a duration to see courses with that duration"
                                )
                                
                                # Filter to selected duration
                                matching_rows = [
                                    idx for idx, dur_numeric, _ in durations_data
                                    if dur_numeric == selected_duration
                                ]
                                
                                if matching_rows:
                                    duration_df = filtered_df.loc[matching_rows].copy()
                                    
                                    st.success(f"Found {len(matching_rows)} course(s) with level '{selected_level}' and duration {selected_duration} months in sheet '{selected_sheet_for_filter}'.")
                                    
                                    # Check for Jan intake
                                    if intake_col and intake_col in duration_df.columns:
                                        jan_courses = []
                                        for idx, row in duration_df.iterrows():
                                            intake_value = row[intake_col]
                                            if pd.notna(intake_value):
                                                intake_str = str(intake_value).strip()
                                                # Check if "Jan" or "January" is in the intake (case-insensitive)
                                                # Also check for variations like "Jan,", "Jan ", ",Jan", etc.
                                                intake_lower = intake_str.lower()
                                                # Check for "jan" as a word or part of "january"
                                                if re.search(r'\bjan\b|\bjanuary\b', intake_lower):
                                                    jan_courses.append(idx)
                                        
                                        # Prepare display columns
                                        display_cols = []
                                        for col_role in ["Sl.No", "Course", "Course Link", "Level", "Duration", "Intake", 
                                                        "Mode Of Education", "University", "Campus"]:
                                            col_name = mappings.get(col_role)
                                            if col_name and col_name in duration_df.columns:
                                                display_cols.append(col_name)
                                        
                                        if display_cols:
                                            # Create a copy for display
                                            display_df = duration_df[display_cols].copy()
                                            
                                            # Add a column to indicate Jan intake
                                            display_df['Has Jan Intake'] = display_df.index.isin(jan_courses)
                                            display_df['Has Jan Intake'] = display_df['Has Jan Intake'].map({True: '✅ Yes', False: '❌ No'})
                                            
                                            # Reorder columns to show Jan intake indicator first
                                            cols = ['Has Jan Intake'] + [c for c in display_df.columns if c != 'Has Jan Intake']
                                            display_df = display_df[cols]
                                            
                                            # Show summary - only show info, not warning
                                            if jan_courses:
                                                st.success(f"📅 **{len(jan_courses)} out of {len(matching_rows)} course(s) have 'Jan' intake**")
                                            else:
                                                st.info(f"ℹ️ **{len(matching_rows)} course(s) found. None have 'Jan' intake - all courses are displayed below.**")
                                            
                                            st.dataframe(display_df, use_container_width=True)
                                            
                                            # Show summary caption
                                            st.caption(f"Showing {len(matching_rows)} course(s) with level '{selected_level}' and {selected_duration} months duration.")
                                        else:
                                            st.dataframe(duration_df, use_container_width=True)
                                    else:
                                        # No intake column, just show the courses
                                        display_cols = []
                                        for col_role in ["Sl.No", "Course", "Course Link", "Level", "Duration"]:
                                            col_name = mappings.get(col_role)
                                            if col_name and col_name in duration_df.columns:
                                                display_cols.append(col_name)
                                        if display_cols:
                                            st.dataframe(duration_df[display_cols], use_container_width=True)
                                else:
                                    st.warning(f"No courses found with level '{selected_level}' and {selected_duration} months duration.")
                            else:
                                st.warning(f"No numeric durations found for level '{selected_level}'.")
                        else:
                            st.warning(f"No duration values found for level '{selected_level}'.")
                    else:
                        st.warning(f"No courses found with level '{selected_level}'.")
                else:
                    st.warning("No level values found in the data.")
            else:
                st.warning("Level or Duration column not properly mapped.")
            
    except Exception as e:
        st.error(f"An error occurred while processing the file: {str(e)}")
        st.exception(e)  # Show full traceback in expandable section


if __name__ == "__main__":
    main()

