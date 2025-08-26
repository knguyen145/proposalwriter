
# Standard library imports
import json
import os
import platform
import re
import sqlite3
import subprocess
import sys
import threading
import time
from datetime import date, datetime 

from tkinter import filedialog, messagebox

# Third-party imports
import customtkinter as ctk
import requests
from docx import Document
from docx.shared import Inches, RGBColor, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE
from PIL import Image

# === Configuration ===
# Built-in API Keys (replace with your actual keys)
BUILT_IN_OPENAI_API_KEY = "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"    # Replace with: sk-proj-...

# === OpenAI API Integration ===
class OpenAIAPIClient:
    """OpenAI API client for GPT models"""
    
    def __init__(self, api_key=None, model="gpt-4o-mini"):
        # Use built-in key if no key provided and built-in key is available
        if not api_key and BUILT_IN_OPENAI_API_KEY != "YOUR_OPENAI_API_KEY_HERE":
            api_key = BUILT_IN_OPENAI_API_KEY
        self.api_key = api_key
        self.base_url = "https://api.openai.com/v1/chat/completions"
        self.model = model
    
    def invoke(self, prompt):
        """Invoke OpenAI API with the given prompt"""
        if not self.api_key:
            raise ValueError("OpenAI API key is required")
        
        headers = {
            "Content-Type": "application/json",
            "Authorization": f"Bearer {self.api_key}"
        }
        
        data = {
            "model": self.model,
            "messages": [
                {
                    "role": "user",
                    "content": prompt
                }
            ],
            "max_tokens": 4000,
            "temperature": 0.7
        }
        
        try:
            response = requests.post(self.base_url, headers=headers, json=data, timeout=60)
            
            if response.status_code == 401:
                raise Exception("Invalid OpenAI API key. Please check your API key.")
            elif response.status_code == 429:
                raise Exception("OpenAI API rate limit exceeded. Please try again later.")
            elif response.status_code == 404:
                raise Exception("OpenAI API endpoint not found. Please check your API access.")
            
            response.raise_for_status()
            
            result = response.json()
            
            if "choices" in result and len(result["choices"]) > 0:
                return result["choices"][0]["message"]["content"]
            else:
                raise Exception(f"Unexpected OpenAI API response format: {result}")
            
        except requests.exceptions.RequestException as e:
            raise Exception(f"OpenAI API request error: {str(e)}")
        except Exception as e:
            if "OpenAI API" not in str(e):
                raise Exception(f"OpenAI API error: {str(e)}")
            raise e
    
    def invoke_streaming(self, prompt, callback):
        """Invoke OpenAI API with streaming response"""
        if not self.api_key:
            raise ValueError("OpenAI API key is required")
        
        headers = {
            "Content-Type": "application/json",
            "Authorization": f"Bearer {self.api_key}"
        }
        
        data = {
            "model": self.model,
            "messages": [
                {
                    "role": "user",
                    "content": prompt
                }
            ],
            "max_tokens": 4000,
            "temperature": 0.7,
            "stream": True
        }
        
        try:
            response = requests.post(self.base_url, headers=headers, json=data, timeout=60, stream=True)
            
            if response.status_code == 401:
                raise Exception("Invalid OpenAI API key. Please check your API key.")
            elif response.status_code == 429:
                raise Exception("OpenAI API rate limit exceeded. Please try again later.")
            
            response.raise_for_status()
            
            full_text = ""
            for line in response.iter_lines():
                if line:
                    line_str = line.decode('utf-8')
                    if line_str.startswith('data: '):
                        data_str = line_str[6:]  # Remove 'data: ' prefix
                        if data_str.strip() == '[DONE]':
                            break
                        try:
                            chunk_data = json.loads(data_str)
                            if "choices" in chunk_data and len(chunk_data["choices"]) > 0:
                                delta = chunk_data["choices"][0].get("delta", {})
                                if "content" in delta:
                                    text_chunk = delta["content"]
                                    full_text += text_chunk
                                    callback(text_chunk, full_text)
                        except json.JSONDecodeError:
                            continue
            
            return full_text
            
        except requests.exceptions.RequestException as e:
            raise Exception(f"OpenAI API request error: {str(e)}")
        except Exception as e:
            if "OpenAI API" not in str(e):
                raise Exception(f"OpenAI API error: {str(e)}")
            raise e
    
    def set_api_key(self, api_key):
        """Update the API key"""
        self.api_key = api_key
    
    def set_model(self, model):
        """Update the model"""
        self.model = model
    
    def validate_api_key(self):
        """Validate the API key format"""
        if not self.api_key:
            return False, "No API key provided"
        
        if not (self.api_key.startswith("sk-proj-") or self.api_key.startswith("sk-")):
            return False, "Invalid API key format. OpenAI API keys should start with 'sk-proj-' or 'sk-'"
        
        if len(self.api_key) < 40:
            return False, "API key appears to be too short"
        
        return True, "API key format is valid"



# === bundle-aware base directory ===
if getattr(sys, 'frozen', False):
    # when running as a PyInstaller exe
    BASE_DIR = sys._MEIPASS
else:
    # when running via `python proposal_app.py`
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# === data-file paths ===
DB_PATH        = os.path.join(BASE_DIR, 'tasks.db')
TEMPLATE_PATH  = os.path.join(BASE_DIR, 'AESARA Proposal Template.docx')
AESARA_LOGO    = os.path.join(BASE_DIR, 'aesaralogo.jpg')
PFIZER_LOGO    = os.path.join(BASE_DIR, 'pfizer.png')
CHATBOT_IMAGE  = os.path.join(BASE_DIR, 'chatbot.png')

def load_from_proposal_table(db_path, table_name):
    """Load data from specific proposal type table"""
    try:
        if not os.path.exists(db_path):
            print(f"Warning: Database file not found at {db_path}")
            return [], [], [], [], []
        
        conn = sqlite3.connect(db_path)
        cur = conn.cursor()
    except Exception as e:
        print(f"Error connecting to database: {e}")
        return [], [], [], [], []
    
    try:
        # Check if table exists
        cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name=?", (table_name,))
        if not cur.fetchone():
            print(f"Warning: Table '{table_name}' not found, using default data")
            conn.close()
            return [], [], [], [], []

        # Load objectives from the specific table
        cur.execute(f"""
            SELECT header, body FROM [{table_name}]
            WHERE type = 'objective' 
            ORDER BY version
        """)
        obj_rows = cur.fetchall()
        obj_titles = [r[0] for r in obj_rows] if obj_rows else []
        obj_bodies = [r[1] for r in obj_rows] if obj_rows else []

        # Get distinct task numbers from the specific table
        cur.execute(f"""
            SELECT DISTINCT task_number FROM [{table_name}]
            WHERE type = 'task' 
            ORDER BY task_number
        """)
        task_num_rows = cur.fetchall()
        task_nums = [r[0] for r in task_num_rows] if task_num_rows else []

        # Load tasks by task number from the specific table
        raw_titles, raw_bodies, raw_fmvs = [], [], []
        for tn in task_nums:
            cur.execute(f"""
                SELECT header, body, fmv FROM [{table_name}]
                WHERE type = 'task' AND task_number = ? 
                ORDER BY version
            """, (tn,))
            vers = cur.fetchall()
            if vers:
                raw_titles.append([v[0] for v in vers])
                raw_bodies.append([v[1] for v in vers])
                raw_fmvs.append([v[2] or "" for v in vers])  # Handle NULL FMV values

        conn.close()
        return obj_titles, obj_bodies, raw_titles, raw_bodies, raw_fmvs
        
    except Exception as e:
        print(f"Error loading from table '{table_name}': {e}")
        conn.close()
        return [], [], [], [], []


def calculate_timeline_dates(start_date_str, timeline_weeks_list):
    """Calculate date ranges for each task based on timeline weeks"""
    from datetime import datetime, timedelta
    
    try:
        # Parse the start date
        start_date = datetime.strptime(start_date_str, "%m-%d-%Y")
        
        timeline_dates = []
        current_start = start_date
        
        for weeks_str in timeline_weeks_list:
            if not weeks_str or not weeks_str.strip():
                timeline_dates.append("")
                continue
                
            try:
                # Extract number of weeks
                weeks = int(weeks_str.strip())
                if weeks <= 0:
                    timeline_dates.append("")
                    continue
                
                # Calculate end date
                end_date = current_start + timedelta(weeks=weeks) - timedelta(days=1)
                
                # Format the date range
                start_formatted = current_start.strftime("%B %d")
                end_formatted = end_date.strftime("%B %d")
                year = end_date.strftime("%Y")
                
                # Add ordinal suffixes
                start_day = current_start.day
                end_day = end_date.day
                
                def get_ordinal_suffix(day):
                    if 10 <= day % 100 <= 20:
                        return "th"
                    else:
                        return {1: "st", 2: "nd", 3: "rd"}.get(day % 10, "th")
                
                start_ordinal = f"{start_day}{get_ordinal_suffix(start_day)}"
                end_ordinal = f"{end_day}{get_ordinal_suffix(end_day)}"
                
                # Format final string
                start_formatted = current_start.strftime("%B ") + start_ordinal
                end_formatted = end_date.strftime("%B ") + end_ordinal
                
                if current_start.month == end_date.month:
                    # Same month: "May 8th - May 14th, 2025"
                    date_range = f"{start_formatted} - {end_formatted}, {year}"
                else:
                    # Different months: "May 14th, 2025 - June 6th, 2025"
                    date_range = f"{start_formatted}, {current_start.year} - {end_formatted}, {year}"
                
                timeline_dates.append(date_range)
                
                # Next task starts the day after this one ends
                current_start = end_date + timedelta(days=1)
                
            except (ValueError, TypeError):
                timeline_dates.append("")
                continue
        
        return timeline_dates
        
    except Exception as e:
        print(f"Error calculating timeline dates: {e}")
        return [""] * len(timeline_weeks_list)

def _create_hyperlink_run(parent_run, url, display_text):
    part = parent_run.part
    r_id = part.relate_to(url, RELATIONSHIP_TYPE.HYPERLINK, is_external=True)

    hyperlink = OxmlElement('w:hyperlink')
    hyperlink.set(qn('r:id'), r_id)

    new_r = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')

    # Set font to Arial
    rFonts = OxmlElement('w:rFonts')
    rFonts.set(qn('w:ascii'), 'Arial')
    rFonts.set(qn('w:hAnsi'), 'Arial')
    rPr.append(rFonts)

    # Set font size to 10pt
    sz = OxmlElement('w:sz')
    sz.set(qn('w:val'), '20')  # 20 half-points = 10 points
    rPr.append(sz)
    
    szCs = OxmlElement('w:szCs')
    szCs.set(qn('w:val'), '20')  # 20 half-points = 10 points
    rPr.append(szCs)

    u = OxmlElement('w:u')
    u.set(qn('w:val'), 'single')
    rPr.append(u)

    c = OxmlElement('w:color')
    c.set(qn('w:val'), "0000FF")
    rPr.append(c)

    new_r.append(rPr)

    text_elem = OxmlElement('w:t')
    text_elem.text = display_text
    new_r.append(text_elem)

    hyperlink.append(new_r)

    parent_r = parent_run._r
    parent_r.addnext(hyperlink)
    return hyperlink

def remove_member_pages(doc: Document, selected_members_list):
    """
    Remove member pages that are not in the selected_members_list.
    Also reorders member pages based on the order in selected_members_list
    and places them at the end of the document (Appendix).
    """
    # Convert to list if it's a set to ensure we have an ordered collection
    if isinstance(selected_members_list, set):
        selected_members_list = list(selected_members_list)
    
    body = doc.element.body
    children = list(body)
    
    # First, remove unselected members
    i = 0
    member_sections = {}  # Store member sections for reordering
    
    while i < len(children):
        elem = children[i]
        if elem.tag == qn("w:p"):
            texts = [t.text for t in elem.xpath('.//w:t') if t.text]
            full_text = "".join(texts).strip()
            if full_text.startswith("<<Member:") and full_text.endswith(">>"):
                raw = full_text[len("<<Member:"):-2].strip()
                member_name = raw.replace("_", " ")
                
                if member_name not in selected_members_list:
                    # Remove this member section
                    to_remove = [elem]
                    j = i + 1
                    while j < len(children):
                        sibling = children[j]
                        to_remove.append(sibling)
                        if sibling.tag == qn("w:p"):
                            pPr = sibling.find(qn("w:pPr"))
                            if pPr is not None and pPr.find(qn("w:sectPr")) is not None:
                                break
                        j += 1
                    
                    for rem in to_remove:
                        body.remove(rem)
                    
                    children = list(body)
                    i = 0
                    continue
                else:
                    # Store this member section for reordering
                    section_elements = [elem]
                    j = i + 1
                    while j < len(children):
                        sibling = children[j]
                        section_elements.append(sibling)
                        if sibling.tag == qn("w:p"):
                            pPr = sibling.find(qn("w:pPr"))
                            if pPr is not None and pPr.find(qn("w:sectPr")) is not None:
                                break
                        j += 1
                    
                    # Store the section with its member name
                    member_sections[member_name] = section_elements
                    
                    # Remove the section temporarily (we'll add it back in the right order)
                    for rem in section_elements:
                        body.remove(rem)
                    
                    children = list(body)
                    i = 0
                    continue
        
        i += 1
    
    # Find the Appendix section or the end of the document
    appendix_index = None
    for i, elem in enumerate(body):
        if elem.tag == qn("w:p"):
            texts = [t.text for t in elem.xpath('.//w:t') if t.text]
            full_text = "".join(texts).strip()
            # Look for Appendix header or similar text
            if "Appendix" in full_text or "APPENDIX" in full_text:
                appendix_index = i + 1  # Insert after the Appendix header
                break
    
    # If no Appendix section found, add at the end
    if appendix_index is None:
        appendix_index = len(body)
    
    # Now add back the member sections in the order of selected_members_list
    # Add them in the specified order at the appendix/end
    for member_name in selected_members_list:
        if member_name in member_sections:
            # Add this section at the appendix position
            for elem in member_sections[member_name]:
                body.insert(appendix_index, elem)
                appendix_index += 1  # Increment index for next element

def inject_into_template(template_path, field_values, selected_members, output_file):
    """
    Inject field values into the template document and save the result.
    """
    # Load the template document
    doc = Document(template_path)

    # Remove member pages that are not in the selected_members_list
    remove_member_pages(doc, selected_members)

    # Iterate through all paragraphs in the document
    for paragraph in doc.paragraphs:
        # Iterate through all runs in the paragraph
        for run in paragraph.runs:
            # Check if the run text contains any field placeholders
            if "<<" in run.text and ">>" in run.text:
                # Extract the field name from the run text
                field_name = run.text.split("<<")[1].split(">>")[0]
                # Replace the field placeholder with the corresponding value
                if field_name in field_values:
                    run.text = run.text.replace(f"<<{field_name}>>", field_values[field_name])

    # Save the modified document
    doc.save(output_file)

# Standard library imports
import json
import os
import platform
import re
import sqlite3
import subprocess
import sys
import threading
import time
from datetime import date, datetime 

from tkinter import filedialog, messagebox

# Third-party imports
import customtkinter as ctk
import requests
from docx import Document
from docx.shared import Inches, RGBColor, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE
from PIL import Image

# === Configuration ===
# Built-in API Keys (replace with your actual keys)
BUILT_IN_OPENAI_API_KEY = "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"    # Replace with: sk-proj-...

# === OpenAI API Integration ===
class OpenAIAPIClient:
    """OpenAI API client for GPT models"""
    
    def __init__(self, api_key=None, model="gpt-4o-mini"):
        # Use built-in key if no key provided and built-in key is available
        if not api_key and BUILT_IN_OPENAI_API_KEY != "YOUR_OPENAI_API_KEY_HERE":
            api_key = BUILT_IN_OPENAI_API_KEY
        self.api_key = api_key
        self.base_url = "https://api.openai.com/v1/chat/completions"
        self.model = model
    
    def invoke(self, prompt):
        """Invoke OpenAI API with the given prompt"""
        if not self.api_key:
            raise ValueError("OpenAI API key is required")
        
        headers = {
            "Content-Type": "application/json",
            "Authorization": f"Bearer {self.api_key}"
        }
        
        data = {
            "model": self.model,
            "messages": [
                {
                    "role": "user",
                    "content": prompt
                }
            ],
            "max_tokens": 4000,
            "temperature": 0.7
        }
        
        try:
            response = requests.post(self.base_url, headers=headers, json=data, timeout=60)
            
            if response.status_code == 401:
                raise Exception("Invalid OpenAI API key. Please check your API key.")
            elif response.status_code == 429:
                raise Exception("OpenAI API rate limit exceeded. Please try again later.")
            elif response.status_code == 404:
                raise Exception("OpenAI API endpoint not found. Please check your API access.")
            
            response.raise_for_status()
            
            result = response.json()
            
            if "choices" in result and len(result["choices"]) > 0:
                return result["choices"][0]["message"]["content"]
            else:
                raise Exception(f"Unexpected OpenAI API response format: {result}")
            
        except requests.exceptions.RequestException as e:
            raise Exception(f"OpenAI API request error: {str(e)}")
        except Exception as e:
            if "OpenAI API" not in str(e):
                raise Exception(f"OpenAI API error: {str(e)}")
            raise e
    
    def invoke_streaming(self, prompt, callback):
        """Invoke OpenAI API with streaming response"""
        if not self.api_key:
            raise ValueError("OpenAI API key is required")
        
        headers = {
            "Content-Type": "application/json",
            "Authorization": f"Bearer {self.api_key}"
        }
        
        data = {
            "model": self.model,
            "messages": [
                {
                    "role": "user",
                    "content": prompt
                }
            ],
            "max_tokens": 4000,
            "temperature": 0.7,
            "stream": True
        }
        
        try:
            response = requests.post(self.base_url, headers=headers, json=data, timeout=60, stream=True)
            
            if response.status_code == 401:
                raise Exception("Invalid OpenAI API key. Please check your API key.")
            elif response.status_code == 429:
                raise Exception("OpenAI API rate limit exceeded. Please try again later.")
            
            response.raise_for_status()
            
            full_text = ""
            for line in response.iter_lines():
                if line:
                    line_str = line.decode('utf-8')
                    if line_str.startswith('data: '):
                        data_str = line_str[6:]  # Remove 'data: ' prefix
                        if data_str.strip() == '[DONE]':
                            break
                        try:
                            chunk_data = json.loads(data_str)
                            if "choices" in chunk_data and len(chunk_data["choices"]) > 0:
                                delta = chunk_data["choices"][0].get("delta", {})
                                if "content" in delta:
                                    text_chunk = delta["content"]
                                    full_text += text_chunk
                                    callback(text_chunk, full_text)
                        except json.JSONDecodeError:
                            continue
            
            return full_text
            
        except requests.exceptions.RequestException as e:
            raise Exception(f"OpenAI API request error: {str(e)}")
        except Exception as e:
            if "OpenAI API" not in str(e):
                raise Exception(f"OpenAI API error: {str(e)}")
            raise e
    
    def set_api_key(self, api_key):
        """Update the API key"""
        self.api_key = api_key
    
    def set_model(self, model):
        """Update the model"""
        self.model = model
    
    def validate_api_key(self):
        """Validate the API key format"""
        if not self.api_key:
            return False, "No API key provided"
        
        if not (self.api_key.startswith("sk-proj-") or self.api_key.startswith("sk-")):
            return False, "Invalid API key format. OpenAI API keys should start with 'sk-proj-' or 'sk-'"
        
        if len(self.api_key) < 40:
            return False, "API key appears to be too short"
        
        return True, "API key format is valid"



# === bundle-aware base directory ===
if getattr(sys, 'frozen', False):
    # when running as a PyInstaller exe
    BASE_DIR = sys._MEIPASS
else:
    # when running via `python proposal_app.py`
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# === data-file paths ===
DB_PATH        = os.path.join(BASE_DIR, 'tasks.db')
TEMPLATE_PATH  = os.path.join(BASE_DIR, 'AESARA Proposal Template.docx')
AESARA_LOGO    = os.path.join(BASE_DIR, 'aesaralogo.jpg')
PFIZER_LOGO    = os.path.join(BASE_DIR, 'pfizer.png')
CHATBOT_IMAGE  = os.path.join(BASE_DIR, 'chatbot.png')

def load_from_proposal_table(db_path, table_name):
    """Load data from specific proposal type table"""
    try:
        if not os.path.exists(db_path):
            print(f"Warning: Database file not found at {db_path}")
            return [], [], [], [], []
        
        conn = sqlite3.connect(db_path)
        cur = conn.cursor()
    except Exception as e:
        print(f"Error connecting to database: {e}")
        return [], [], [], [], []
    
    try:
        # Check if table exists
        cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name=?", (table_name,))
        if not cur.fetchone():
            print(f"Warning: Table '{table_name}' not found, using default data")
            conn.close()
            return [], [], [], [], []

        # Load objectives from the specific table
        cur.execute(f"""
            SELECT header, body FROM [{table_name}]
            WHERE type = 'objective' 
            ORDER BY version
        """)
        obj_rows = cur.fetchall()
        obj_titles = [r[0] for r in obj_rows] if obj_rows else []
        obj_bodies = [r[1] for r in obj_rows] if obj_rows else []

        # Get distinct task numbers from the specific table
        cur.execute(f"""
            SELECT DISTINCT task_number FROM [{table_name}]
            WHERE type = 'task' 
            ORDER BY task_number
        """)
        task_num_rows = cur.fetchall()
        task_nums = [r[0] for r in task_num_rows] if task_num_rows else []

        # Load tasks by task number from the specific table
        raw_titles, raw_bodies, raw_fmvs = [], [], []
        for tn in task_nums:
            cur.execute(f"""
                SELECT header, body, fmv FROM [{table_name}]
                WHERE type = 'task' AND task_number = ? 
                ORDER BY version
            """, (tn,))
            vers = cur.fetchall()
            if vers:
                raw_titles.append([v[0] for v in vers])
                raw_bodies.append([v[1] for v in vers])
                raw_fmvs.append([v[2] or "" for v in vers])  # Handle NULL FMV values

        conn.close()
        return obj_titles, obj_bodies, raw_titles, raw_bodies, raw_fmvs
        
    except Exception as e:
        print(f"Error loading from table '{table_name}': {e}")
        conn.close()
        return [], [], [], [], []


def calculate_timeline_dates(start_date_str, timeline_weeks_list):
    """Calculate date ranges for each task based on timeline weeks"""
    from datetime import datetime, timedelta
    
    try:
        # Parse the start date
        start_date = datetime.strptime(start_date_str, "%m-%d-%Y")
        
        timeline_dates = []
        current_start = start_date
        
        for weeks_str in timeline_weeks_list:
            if not weeks_str or not weeks_str.strip():
                timeline_dates.append("")
                continue
                
            try:
                # Extract number of weeks
                weeks = int(weeks_str.strip())
                if weeks <= 0:
                    timeline_dates.append("")
                    continue
                
                # Calculate end date
                end_date = current_start + timedelta(weeks=weeks) - timedelta(days=1)
                
                # Format the date range
                start_formatted = current_start.strftime("%B %d")
                end_formatted = end_date.strftime("%B %d")
                year = end_date.strftime("%Y")
                
                # Add ordinal suffixes
                start_day = current_start.day
                end_day = end_date.day
                
                def get_ordinal_suffix(day):
                    if 10 <= day % 100 <= 20:
                        return "th"
                    else:
                        return {1: "st", 2: "nd", 3: "rd"}.get(day % 10, "th")
                
                start_ordinal = f"{start_day}{get_ordinal_suffix(start_day)}"
                end_ordinal = f"{end_day}{get_ordinal_suffix(end_day)}"
                
                # Format final string
                start_formatted = current_start.strftime("%B ") + start_ordinal
                end_formatted = end_date.strftime("%B ") + end_ordinal
                
                if current_start.month == end_date.month:
                    # Same month: "May 8th - May 14th, 2025"
                    date_range = f"{start_formatted} - {end_formatted}, {year}"
                else:
                    # Different months: "May 14th, 2025 - June 6th, 2025"
                    date_range = f"{start_formatted}, {current_start.year} - {end_formatted}, {year}"
                
                timeline_dates.append(date_range)
                
                # Next task starts the day after this one ends
                current_start = end_date + timedelta(days=1)
                
            except (ValueError, TypeError):
                timeline_dates.append("")
                continue
        
        return timeline_dates
        
    except Exception as e:
        print(f"Error calculating timeline dates: {e}")
        return [""] * len(timeline_weeks_list)

def _create_hyperlink_run(parent_run, url, display_text):
    part = parent_run.part
    r_id = part.relate_to(url, RELATIONSHIP_TYPE.HYPERLINK, is_external=True)

    hyperlink = OxmlElement('w:hyperlink')
    hyperlink.set(qn('r:id'), r_id)

    new_r = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')

    # Set font to Arial
    rFonts = OxmlElement('w:rFonts')
    rFonts.set(qn('w:ascii'), 'Arial')
    rFonts.set(qn('w:hAnsi'), 'Arial')
    rPr.append(rFonts)

    # Set font size to 10pt
    sz = OxmlElement('w:sz')
    sz.set(qn('w:val'), '20')  # 20 half-points = 10 points
    rPr.append(sz)
    
    szCs = OxmlElement('w:szCs')
    szCs.set(qn('w:val'), '20')  # 20 half-points = 10 points
    rPr.append(szCs)

    u = OxmlElement('w:u')
    u.set(qn('w:val'), 'single')
    rPr.append(u)

    c = OxmlElement('w:color')
    c.set(qn('w:val'), "0000FF")
    rPr.append(c)

    new_r.append(rPr)

    text_elem = OxmlElement('w:t')
    text_elem.text = display_text
    new_r.append(text_elem)

    hyperlink.append(new_r)

    parent_r = parent_run._r
    parent_r.addnext(hyperlink)
    return hyperlink

def remove_member_pages(doc: Document, selected_members_list):
    """
    Remove member pages that are not in the selected_members_list.
    Also reorders member pages based on the order in selected_members_list
    and places them at the end of the document (Appendix).
    """
    # Convert to list if it's a set to ensure we have an ordered collection
    if isinstance(selected_members_list, set):
        selected_members_list = list(selected_members_list)
    
    body = doc.element.body
    children = list(body)
    
    # First, remove unselected members
    i = 0
    member_sections = {}  # Store member sections for reordering
    
    while i < len(children):
        elem = children[i]
        if elem.tag == qn("w:p"):
            texts = [t.text for t in elem.xpath('.//w:t') if t.text]
            full_text = "".join(texts).strip()
            if full_text.startswith("<<Member:") and full_text.endswith(">>"):
                raw = full_text[len("<<Member:"):-2].strip()
                member_name = raw.replace("_", " ")
                
                if member_name not in selected_members_list:
                    # Remove this member section
                    to_remove = [elem]
                    j = i + 1
                    while j < len(children):
                        sibling = children[j]
                        to_remove.append(sibling)
                        if sibling.tag == qn("w:p"):
                            pPr = sibling.find(qn("w:pPr"))
                            if pPr is not None and pPr.find(qn("w:sectPr")) is not None:
                                break
                        j += 1
                    
                    for rem in to_remove:
                        body.remove(rem)
                    
                    children = list(body)
                    i = 0
                    continue
                else:
                    # Store this member section for reordering
                    section_elements = [elem]
                    j = i + 1
                    while j < len(children):
                        sibling = children[j]
                        section_elements.append(sibling)
                        if sibling.tag == qn("w:p"):
                            pPr = sibling.find(qn("w:pPr"))
                            if pPr is not None and pPr.find(qn("w:sectPr")) is not None:
                                break
                        j += 1
                    
                    # Store the section with its member name
                    member_sections[member_name] = section_elements
                    
                    # Remove the section temporarily (we'll add it back in the right order)
                    for rem in section_elements:
                        body.remove(rem)
                    
                    children = list(body)
                    i = 0
                    continue
        
        i += 1
    
    # Find the Appendix section or the end of the document
    appendix_index = None
    for i, elem in enumerate(body):
        if elem.tag == qn("w:p"):
            texts = [t.text for t in elem.xpath('.//w:t') if t.text]
            full_text = "".join(texts).strip()
            # Look for Appendix header or similar text
            if "Appendix" in full_text or "APPENDIX" in full_text:
                appendix_index = i + 1  # Insert after the Appendix header
                break
    
    # If no Appendix section found, add at the end
    if appendix_index is None:
        appendix_index = len(body)
    
    # Now add back the member sections in the order of selected_members_list
    # Add them in the specified order at the appendix/end
    for member_name in selected_members_list:
        if member_name in member_sections:
            # Add this section at the appendix position
            for elem in member_sections[member_name]:
                body.insert(appendix_index, elem)
                appendix_index += 1  # Increment index for next element

def inject_into_template(template_path, field_values, selected_members, output_file):
    """
    Inject field values into the template document and save the result.
    """
    # Load the template document
    doc = Document(template_path)

    # Remove member pages that are not in the selected_members_list
    remove_member_pages(doc, selected_members)

    # Iterate through all paragraphs in the document
    for paragraph in doc.paragraphs:
        # Iterate through all runs in the paragraph
        for run in paragraph.runs:
            # Check if the run text contains any field placeholders
            if "<<" in run.text and ">>" in run.text:
                # Extract the field name from the run text
                field_name = run.text.split("<<")[1].split(">>")[0]
                # Replace the field placeholder with the corresponding value
                if field_name in field_values:
                    run.text = run.text.replace(f"<<{field_name}>>", field_values[field_name])

    # Save the modified document
    doc.save(output_file)

def inject_into_template(template_path, field_values, selected_members, output_file, highlight_unmodified=False):
    """
    Inject field values into a Word template and save to output file.
    
    Args:
        template_path: Path to the template file
        field_values: Dictionary of field values to inject
        selected_members: List or set of selected team members (order is preserved if list)
        output_file: Path to save the output file
        highlight_unmodified: Boolean to highlight unmodified template words in bold red
    """
    doc = Document(template_path)
    
    # Determine template type based on path
    is_client_template = "Client_Templates" in template_path or field_values.get("TEMPLATE_TYPE") == "client"
    
    # Check if this is specifically Kite client template
    is_kite_template = (is_client_template and 
                       (field_values.get("CLIENT", "").lower() == "kite" or 
                        "kite" in template_path.lower()))

    # NEW: Determine if this is an AESARA template
    is_aesara_template = not is_client_template or "AESARA" in template_path

    for tbl in doc.tables:
        rows_to_delete = []
        for row in tbl.rows:
            combined = "\n".join(
                para.text for cell in row.cells for para in cell.paragraphs
            )
            m = re.search(r"<<Task(\d+)>>", combined)
            if m:
                idx = m.group(1)
                key = f"Task{idx}"
                if not field_values.get(key, "").strip():
                    rows_to_delete.append(row)
        for row in rows_to_delete:
            row._tr.getparent().remove(row._tr)

    # ADDED: Special handling for AESARA templates - delete unused TaskOptional placeholders
    if is_aesara_template:
        try:
            # Delete unused TaskOptional placeholders from tables
            for tbl in doc.tables:
                rows_to_delete = []
                for row in tbl.rows:
                    combined = "\n".join(
                        para.text for cell in row.cells for para in cell.paragraphs
                    )
                    # Check for TaskOptional placeholders
                    task_optional_match = re.search(r"<<TaskOptional(\d+)>>", combined)
                    if task_optional_match:
                        idx = task_optional_match.group(1)
                        key = f"TaskOptional{idx}"
                        if not field_values.get(key, "").strip():
                            rows_to_delete.append(row)
                    
                    # Check for OptDeliverable placeholders
                    opt_deliverable_match = re.search(r"<<OptDeliverable(\d+)>>", combined)
                    if opt_deliverable_match:
                        idx = opt_deliverable_match.group(1)
                        key = f"OptDeliverable{idx}"
                        if not field_values.get(key, "").strip():
                            rows_to_delete.append(row)
                    
                    # Check for OptTimeline placeholders
                    opt_timeline_match = re.search(r"<<OptTimeline(\d+)>>", combined)
                    if opt_timeline_match:
                        idx = opt_timeline_match.group(1)
                        key = f"OptTimeline{idx}"
                        if not field_values.get(key, "").strip():
                            rows_to_delete.append(row)
                    
                    # Check for OptBudget placeholders
                    opt_budget_match = re.search(r"<<OptBudget(\d+)>>", combined)
                    if opt_budget_match:
                        idx = opt_budget_match.group(1)
                        key = f"OptBudget{idx}"
                        if not field_values.get(key, "").strip():
                            rows_to_delete.append(row)
            
                for row in rows_to_delete:
                    try:
                        if row._tr is not None and row._tr.getparent() is not None:
                            row._tr.getparent().remove(row._tr)
                    except Exception as e:
                        print(f"Warning: Could not delete table row: {e}")
                        continue
            
            # Delete unused optional task placeholders from paragraphs
            paragraphs_to_delete = []
            for para in doc.paragraphs:
                para_text = para.text
                # Check for all optional task placeholders
                task_optional_matches = re.findall(r"<<TaskOptional(\d+)>>", para_text)
                opt_deliverable_matches = re.findall(r"<<OptDeliverable(\d+)>>", para_text)
                opt_timeline_matches = re.findall(r"<<OptTimeline(\d+)>>", para_text)
                opt_budget_matches = re.findall(r"<<OptBudget(\d+)>>", para_text)
                
                should_delete = False
                
                # Check if any TaskOptional placeholder is unused (empty value)
                for idx in task_optional_matches:
                    key = f"TaskOptional{idx}"
                    field_value = field_values.get(key, "")
                    if field_value == "":
                        should_delete = True
                        break
                
                # Check if any OptDeliverable placeholder is unused (empty value)
                if not should_delete:
                    for idx in opt_deliverable_matches:
                        key = f"OptDeliverable{idx}"
                        field_value = field_values.get(key, "")
                        if field_value == "":
                            should_delete = True
                            break
                
                # Check if any OptTimeline placeholder is unused (empty value)
                if not should_delete:
                    for idx in opt_timeline_matches:
                        key = f"OptTimeline{idx}"
                        field_value = field_values.get(key, "")
                        if field_value == "":
                            should_delete = True
                            break
                
                # Check if any OptBudget placeholder is unused (empty value)
                if not should_delete:
                    for idx in opt_budget_matches:
                        key = f"OptBudget{idx}"
                        field_value = field_values.get(key, "")
                        if field_value == "":
                            should_delete = True
                            break
                
                if should_delete:
                    paragraphs_to_delete.append(para)
            
            # Delete the paragraphs with safety checks
            for para in paragraphs_to_delete:
                try:
                    p = para._p
                    if p is not None and p.getparent() is not None:
                        p.getparent().remove(p)
                except Exception as e:
                    print(f"Warning: Could not delete paragraph: {e}")
                    continue
        except Exception as e:
            print(f"Warning: Error in optional task placeholder deletion: {e}")

    # ADDED: Special handling for Kite templates - delete unused Deliverable and Task placeholders
    if is_kite_template:
        # Delete unused Deliverable placeholders and their rows from tables
        for tbl in doc.tables:
            rows_to_delete = []
            for row in tbl.rows:
                combined = "\n".join(
                    para.text for cell in row.cells for para in cell.paragraphs
                )
                # Check for Deliverable placeholders
                deliverable_match = re.search(r"<<Deliverable(\d+)>>", combined)
                if deliverable_match:
                    idx = deliverable_match.group(1)
                    key = f"Deliverable{idx}"
                    if not field_values.get(key, "").strip():
                        rows_to_delete.append(row)
                
                # Check for Task placeholders
                task_match = re.search(r"<<Task(\d+)>>", combined)
                if task_match:
                    idx = task_match.group(1)
                    key = f"Task{idx}"
                    if not field_values.get(key, "").strip():
                        rows_to_delete.append(row)
                
                # Check for Milestone placeholders
                milestone_match = re.search(r"<<Milestone(\d+)>>", combined)
                if milestone_match:
                    idx = milestone_match.group(1)
                    key = f"Milestone{idx}"
                    if not field_values.get(key, "").strip():
                        rows_to_delete.append(row)
            
            for row in rows_to_delete:
                row._tr.getparent().remove(row._tr)
        
        # Delete unused Deliverable, Task, and Milestone placeholders from paragraphs
        paragraphs_to_delete = []
        for para in doc.paragraphs:
            para_text = para.text
            # Check for Deliverable placeholders
            deliverable_matches = re.findall(r"<<Deliverable(\d+)>>", para_text)
            task_matches = re.findall(r"<<Task(\d+)>>", para_text)
            milestone_matches = re.findall(r"<<Milestone(\d+)>>", para_text)
            
            should_delete = False
            
            # Check if any Deliverable placeholder is unused
            for idx in deliverable_matches:
                key = f"Deliverable{idx}"
                if not field_values.get(key, "").strip():
                    should_delete = True
                    break
            
            # Check if any Task placeholder is unused
            if not should_delete:
                for idx in task_matches:
                    key = f"Task{idx}"
                    if not field_values.get(key, "").strip():
                        should_delete = True
                        break
            
            # Check if any Milestone placeholder is unused
            if not should_delete:
                for idx in milestone_matches:
                    key = f"Milestone{idx}"
                    if not field_values.get(key, "").strip():
                        should_delete = True
                        break
            
            if should_delete:
                paragraphs_to_delete.append(para)
        
        # Delete the paragraphs
        for para in paragraphs_to_delete:
            p = para._p
            p.getparent().remove(p)

        # ADDED: Special handling for Client templates - delete unused BudgetSplit placeholders
        if is_client_template:
            # Delete unused BudgetSplit placeholders from paragraphs
            paragraphs_to_delete = []
            for para in doc.paragraphs:
                para_text = para.text
                # Check for BudgetSplit placeholders
                budget_split_matches = re.findall(r"<<BudgetSplit(\d+)>>", para_text)
                
                should_delete = False
                
                # Check if any BudgetSplit placeholder is unused (empty value)
                for idx in budget_split_matches:
                    key = f"BudgetSplit{idx}"
                    field_value = field_values.get(key, "")
                    # Only delete if the field value is explicitly empty string
                    if field_value == "":
                        should_delete = True
                        break
                
                if should_delete:
                    paragraphs_to_delete.append(para)
            
            # Delete the paragraphs
            for para in paragraphs_to_delete:
                p = para._p
                p.getparent().remove(p)
            
            # Delete unused BudgetSplit placeholders from tables
            for tbl in doc.tables:
                rows_to_delete = []
                for row in tbl.rows:
                    combined = "\n".join(
                        para.text for cell in row.cells for para in cell.paragraphs
                    )
                    # Check for BudgetSplit placeholders
                    budget_split_match = re.search(r"<<BudgetSplit(\d+)>>", combined)
                    if budget_split_match:
                        idx = budget_split_match.group(1)
                        key = f"BudgetSplit{idx}"
                        field_value = field_values.get(key, "")
                        # Only delete if the field value is explicitly empty string
                        if field_value == "":
                            rows_to_delete.append(row)
                
                for row in rows_to_delete:
                    row._tr.getparent().remove(row._tr)


    for para in list(doc.paragraphs):
        all_placeholders = re.findall(r"<<Deliverable(\d+)>>", para.text)
        delete_para = False
        for idx in all_placeholders:
            key = f"Deliverable{idx}"
            if not field_values.get(key, "").strip():
                delete_para = True
                break
        if delete_para:
            p = para._p
            p.getparent().remove(p)

    def replace_in_para(para):
        text_before = para.text
        
        # DEBUG: Check if this paragraph contains BudgetSplit
        if "BudgetSplit" in text_before:
            print(f"Found BudgetSplit in paragraph: '{text_before}'")
            print("Available BudgetSplit fields:")
            for key, value in field_values.items():
                if "BudgetSplit" in key:
                    print(f"  {key}: '{value}'")        

        # Handle [Client], [Treatment], and [Indication] format placeholders specifically for AESARA templates
        if "[Client]" in text_before and "CLIENT" in field_values:
            client_value = field_values["CLIENT"]
            for run in para.runs:
                if "[Client]" in run.text:
                    run.text = run.text.replace("[Client]", client_value)
                    
        if "[Treatment]" in text_before and "TREATMENT_NAME" in field_values:
            treatment_value = field_values["TREATMENT_NAME"]
            for run in para.runs:
                if "[Treatment]" in run.text:
                    run.text = run.text.replace("[Treatment]", treatment_value)
                    
        if "[Indication]" in text_before and "INDICATION" in field_values:
            indication_value = field_values["INDICATION"]
            for run in para.runs:
                if "[Indication]" in run.text:
                    run.text = run.text.replace("[Indication]", indication_value)

        logo_marker = "<<LOGO>>"
        if logo_marker in text_before and "LOGO" in field_values:
            img_path = field_values["LOGO"]
            if os.path.exists(img_path):
                for r in para.runs:
                    r.text = ""
                run = para.add_run()
                run.add_picture(img_path, width=Inches(2))
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            else:
                for r in para.runs:
                    if logo_marker in r.text:
                        r.text = "[Logo not found]"
            return

        for run in list(para.runs):
            run_text = run.text
            for key in ("EMAIL", "CLIENT_EMAIL"):
                marker = f"<<{key}>>"
                if marker in run_text:
                    email_addr = field_values.get(key, "").strip()
                    before, after = run_text.split(marker, 1)
                    run.text = before
                    _create_hyperlink_run(run, f"mailto:{email_addr}", email_addr)
                    if after:
                        para.add_run(after)
                    break

        task_marker = "<<TASK>>"
        if task_marker in text_before and "TASK" in field_values:
            full_tasks_text = field_values["TASK"]
            blocks = re.split(r"(?=^Task\s*\d+)", full_tasks_text, flags=re.MULTILINE)

            # MODIFIED: Choose colors based on template type
            if is_client_template:
                # For client templates: ALL BLACK TEXT
                task_title_color = RGBColor(0x00, 0x00, 0x00)  # Black
                deliverable_color = RGBColor(0x00, 0x00, 0x00)  # Black
            else:
                # For AESARA templates: Original purple/navy colors
                task_title_color = RGBColor(0x8C, 0x52, 0xFF)  # Purple
                deliverable_color = RGBColor(0x11, 0x0E, 0x9E)  # Navy

            # Set paragraph alignment to left
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT

            for r in para.runs:
                r.text = ""

            first_block = True
            for block in blocks:
                if not block.strip():
                    continue
                if not first_block:
                    if is_kite_template:
                        # Only one line break for Kite templates (less spacing)
                        para.add_run().add_break()
                    else:
                        # Two line breaks for other templates (normal spacing)
                        if is_kite_template:
                            # Single line break for Kite templates
                            para.add_run().add_break()
                        else:
                            # Double line break for other templates
                            para.add_run().add_break()
                            para.add_run().add_break()      
                first_block = False

                lines = block.split("\n")
                
                # For Kite client template, filter out the final deliverable line
                if is_kite_template:
                    # Remove the last line if it starts with "Deliverable"
                    filtered_lines = []
                    for line in lines:
                        if line.strip():
                            filtered_lines.append(line)
                    # Remove the last line if it's a deliverable line
                    if filtered_lines and filtered_lines[-1].strip().startswith("Deliverable"):
                        filtered_lines = filtered_lines[:-1]
                    lines = filtered_lines
                
                for i, line in enumerate(lines):
                    if not line.strip():
                        continue
                    if i == 0:
                        # Task title
                        run = para.add_run(line)
                        run.font.color.rgb = task_title_color
                        run.font.bold = True
                        run.font.name = "Arial"  # Set font to Arial
                        run.font.size = Pt(10)  # Set font size to 10pt
                        para.add_run().add_break()
                        para.add_run().add_break()
                    elif line.startswith("Deliverable"):
                        # Deliverable line - skip for Kite templates
                        if not is_kite_template:
                            para.add_run().add_break()
                            run = para.add_run(line)
                            run.font.color.rgb = deliverable_color
                            run.font.name = "Arial"  # Set font to Arial
                            run.font.size = Pt(10)  # Set font size to 10pt
                            # MODIFIED: Only bold for AESARA templates
                            if not is_client_template:
                                run.font.bold = True
                            para.add_run().add_break()
                            para.add_run().add_break()
                    else:
                        # Regular content - always black
                        run = para.add_run(line)
                        run.font.color.rgb = RGBColor(0x00, 0x00, 0x00)  # Black
                        run.font.name = "Arial"  # Set font to Arial
                        run.font.size = Pt(10)  # Set font size to 10pt
                        para.add_run().add_break()
            return
        
        obj_marker = "<<OBJECTIVE>>"
        if obj_marker in text_before and "OBJECTIVE" in field_values:
            objective_text = field_values["OBJECTIVE"]
            for r in para.runs:
                r.text = ""
            body_lines = objective_text.split("\n")
            for i, line in enumerate(body_lines):
                run = para.add_run(line)
                run.font.name = "Arial"  # Set font to Arial
                run.font.size = Pt(10)  # ADDED: Set font size to 10pt for all objectives
                # MODIFIED: Choose objective color based on template type
                if is_client_template:
                    run.font.color.rgb = RGBColor(0x00, 0x00, 0x00)  # Black for client templates
                else:
                    # Keep original color for AESARA templates (default black)
                    pass
                if i < len(body_lines) - 1:
                    para.add_run().add_break()
            return

        for key, val in field_values.items():
            if key.startswith("Timeline"):
                marker = f"<<{key}>>"
                if marker in para.text:
                    # Check if this is the second occurrence for Kite templates
                    if is_kite_template and marker in para.text:
                        # Count occurrences of this timeline marker in the document
                        full_doc_text = ""
                        for p in doc.paragraphs:
                            full_doc_text += p.text + "\n"
                        for table in doc.tables:
                            for row in table.rows:
                                for cell in row.cells:
                                    for p in cell.paragraphs:
                                        full_doc_text += p.text + "\n"
                        
                        # Count how many times this marker appears before current paragraph
                        current_para_text = para.text
                        text_before_current = full_doc_text.split(current_para_text)[0] if current_para_text in full_doc_text else ""
                        occurrences_before = text_before_current.count(marker)
                        
                        # If this is the second occurrence (index 1), use end date only
                        if occurrences_before >= 1 and f"{key}_end" in field_values:
                            replacement_val = field_values[f"{key}_end"]
                        else:
                            replacement_val = val
                    else:
                        replacement_val = val
                    
                    for run in para.runs:
                        if marker in run.text:
                            run.text = run.text.replace(marker, replacement_val)

        tm_marker = "<<TeamMembers>>"
        if tm_marker in para.text and "TeamMembers" in field_values:
            for run in para.runs:
                if tm_marker in run.text:
                    run.text = run.text.replace(tm_marker, field_values["TeamMembers"])
                    run.font.name = "Arial"  # Set font to Arial

        for key, val in field_values.items():
            if key in ("LOGO", "EMAIL", "CLIENT_EMAIL", "TASK", "OBJECTIVE") or key.startswith("Timeline") or key == "TeamMembers":
                continue
            marker = f"<<{key}>>"
            for run in para.runs:
                if marker in run.text:
                    run.text = run.text.replace(marker, val)
                    run.font.name = "Arial"  # Set font to Arial
                    run.font.name = "Arial"  # Set font to Arial

        # BUDGET SPLIT SPECIFIC HANDLING - ADD THIS SECTION
        budget_split_pattern = r"<<BudgetSplit(\d+)>>"
        para_text = para.text
        if re.search(budget_split_pattern, para_text):
            for run in para.runs:
                run_text = run.text
                # Find all BudgetSplit placeholders in this run
                matches = re.findall(budget_split_pattern, run_text)
                for match in matches:
                    placeholder = f"<<BudgetSplit{match}>>"
                    if placeholder in field_values:
                        replacement_value = field_values[placeholder]
                        run.text = run.text.replace(placeholder, replacement_value)
                        print(f"Replaced {placeholder} with {replacement_value}")  # Debug print
        
        # Also handle generic BudgetSplit
        if "<<BudgetSplit>>" in para.text:
            for run in para.runs:
                if "<<BudgetSplit>>" in run.text and "BudgetSplit" in field_values:
                    run.text = run.text.replace("<<BudgetSplit>>", field_values["BudgetSplit"])
                    print(f"Replaced <<BudgetSplit>> with {field_values['BudgetSplit']}")  # Debug print

        # MILESTONE SPECIFIC HANDLING - Handle <<Milestone#>> placeholders
        milestone_pattern = r"<<Milestone(\d+)>>"
        para_text = para.text
        if re.search(milestone_pattern, para_text):
            for run in para.runs:
                run_text = run.text
                # Find all Milestone placeholders in this run
                matches = re.findall(milestone_pattern, run_text)
                for match in matches:
                    placeholder = f"<<Milestone{match}>>"
                    field_key = f"Milestone{match}"
                    if field_key in field_values:
                        replacement_value = field_values[field_key]
                        run.text = run.text.replace(placeholder, replacement_value)
                        print(f"Replaced {placeholder} with {replacement_value}")  # Debug print
                    
        # Handle BudgetTotal placeholder
        if "<<BudgetTotal>>" in para.text:
            for run in para.runs:
                if "<<BudgetTotal>>" in run.text and "BudgetTotal" in field_values:
                    run.text = run.text.replace("<<BudgetTotal>>", field_values["BudgetTotal"])
                    print(f"Replaced <<BudgetTotal>> with {field_values['BudgetTotal']}")  # Debug print
                    
        # Handle OptBudgetTotal placeholder
        if "<<OptBudgetTotal>>" in para.text:
            for run in para.runs:
                if "<<OptBudgetTotal>>" in run.text and "OptBudgetTotal" in field_values:
                    run.text = run.text.replace("<<OptBudgetTotal>>", field_values["OptBudgetTotal"])
                    print(f"Replaced <<OptBudgetTotal>> with {field_values['OptBudgetTotal']}")  # Debug print
                    
        # Also check for [BudgetTotal] and [BudgetSplit] format (for AESARA templates)
        if not is_client_template:
            # Handle [BudgetTotal]
            if "[BudgetTotal]" in para.text and "BudgetTotal" in field_values:
                for run in para.runs:
                    if "[BudgetTotal]" in run.text:
                        run.text = run.text.replace("[BudgetTotal]", field_values["BudgetTotal"])
                        print(f"Replaced [BudgetTotal] with {field_values['BudgetTotal']}")
            
            # Handle [OptBudgetTotal] for AESARA templates
            if "[OptBudgetTotal]" in para.text and "OptBudgetTotal" in field_values:
                for run in para.runs:
                    if "[OptBudgetTotal]" in run.text:
                        run.text = run.text.replace("[OptBudgetTotal]", field_values["OptBudgetTotal"])
                        print(f"Replaced [OptBudgetTotal] with {field_values['OptBudgetTotal']}")
            
            # Handle [BudgetSplit]
            if "[BudgetSplit]" in para.text and "BudgetSplit" in field_values:
                for run in para.runs:
                    if "[BudgetSplit]" in run.text:
                        run.text = run.text.replace("[BudgetSplit]", field_values["BudgetSplit"])
                        print(f"Replaced [BudgetSplit] with {field_values['BudgetSplit']}")
                        
            # Handle numbered [BudgetSplit1], [BudgetSplit2], etc.
            budget_split_bracket_pattern = r"\[BudgetSplit(\d+)\]"
            if re.search(budget_split_bracket_pattern, para.text):
                for run in para.runs:
                    run_text = run.text
                    matches = re.findall(budget_split_bracket_pattern, run_text)
                    for match in matches:
                        placeholder = f"[BudgetSplit{match}]"
                        field_key = f"BudgetSplit{match}"
                        if field_key in field_values:
                            run.text = run.text.replace(placeholder, field_values[field_key])
                            print(f"Replaced {placeholder} with {field_values[field_key]}")

            # Handle numbered [Milestone1], [Milestone2], etc.
            milestone_bracket_pattern = r"\[Milestone(\d+)\]"
            if re.search(milestone_bracket_pattern, para.text):
                for run in para.runs:
                    run_text = run.text
                    matches = re.findall(milestone_bracket_pattern, run_text)
                    for match in matches:
                        placeholder = f"[Milestone{match}]"
                        field_key = f"Milestone{match}"
                        if field_key in field_values:
                            run.text = run.text.replace(placeholder, field_values[field_key])
                            print(f"Replaced {placeholder} with {field_values[field_key]}")

        # Add specific handling for START_DATE and END_DATE
        start_date_marker = "<<START_DATE>>"
        end_date_marker = "<<END_DATE>>"

        if start_date_marker in para.text and "START_DATE" in field_values:
            for run in para.runs:
                if start_date_marker in run.text:
                    run.text = run.text.replace(start_date_marker, field_values["START_DATE"])
                    run.font.name = "Arial"

        if end_date_marker in para.text and "END_DATE" in field_values:
            for run in para.runs:
                if end_date_marker in run.text:
                    run.text = run.text.replace(end_date_marker, field_values["END_DATE"])
                    run.font.name = "Arial"
        
        current_text = para.text
        keys_except_special = [k for k in field_values if k not in ("LOGO",)]
        if keys_except_special:
            escaped = [re.escape(k) for k in keys_except_special]
            pattern = r"<<(?:" + "|".join(escaped) + r")>>"
            if re.search(pattern, current_text):
                new_text = current_text
                
                # Debug output for BudgetSplit in tables
                if "BudgetSplit" in current_text:
                    print(f"Found BudgetSplit in text: {current_text}")
                    for k, v in field_values.items():
                        if "BudgetSplit" in k:
                            print(f"Trying to replace <<{k}>> with '{v}'")
                
                for k, v in field_values.items():
                    if k == "LOGO":
                        continue
                    placeholder = f"<<{k}>>"
                    if placeholder in new_text:
                        new_text = new_text.replace(placeholder, v)
                        if "BudgetSplit" in k:
                            print(f"Successfully replaced {placeholder} with '{v}'")
                
                for r in para.runs:
                    r.text = ""
                if para.runs:
                    para.runs[0].text = new_text
                    para.runs[0].font.name = "Arial"  # Set font to Arial
                else:
                    new_run = para.add_run(new_text)
                    new_run.font.name = "Arial"  # Set font to Arial

    for paragraph in doc.paragraphs:
        replace_in_para(paragraph)

    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    # DEBUG: Check table cell content
                    if "BudgetSplit" in paragraph.text:
                        print(f"DEBUG: Found BudgetSplit in table cell: '{paragraph.text}'")
                    replace_in_para(paragraph)
            
    for section in doc.sections:
        for paragraph in section.header.paragraphs:
            replace_in_para(paragraph)
        for tbl in section.header.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        replace_in_para(paragraph)
        for paragraph in section.footer.paragraphs:
            replace_in_para(paragraph)
        for tbl in section.footer.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        replace_in_para(paragraph)

    remove_member_pages(doc, selected_members)

    # Delete paragraphs and table rows containing BudgetSplit with $0 values
    # This should happen after BudgetSplit placeholders have been replaced with actual values
    
    # Delete paragraphs containing $0 BudgetSplit values
    paragraphs_to_delete = []
    for para in doc.paragraphs:
        text = para.text.strip()
        # Look for patterns that indicate this was a BudgetSplit line that became $0
        # Be conservative - only delete if it's clearly a budget/cost line with $0
        should_delete = False
        
        # Pattern 1: Line with just ($0) or ($0.00) - likely a bullet point
        if re.search(r'^\s*\(\$0(?:\.00)?\)\s*$', text):
            should_delete = True
        
        # Pattern 2: Line ending with ($0) - common in bullet points with descriptions
        elif re.search(r'\(\$0(?:\.00)?\)\s*$', text):
            should_delete = True
        
        # Pattern 3: Line ending with just $0 - likely a cost line
        elif re.search(r'\$0(?:\.00)?\s*$', text) and len(text) < 100:  # Avoid long paragraphs
            should_delete = True
        
        # Pattern 4: Line with $0 and budget-related keywords
        elif (re.search(r'\$0(?:\.00)?\b', text) and 
              any(keyword in text.lower() for keyword in ["deliverable", "milestone", "task", "budget", "split", "cost", "fee", "amount"]) and
              len(text) < 200):  # Avoid long paragraphs
            should_delete = True
        
        if should_delete:
            paragraphs_to_delete.append(para)
            print(f"Marking paragraph for deletion (contains $0 BudgetSplit): '{text}'")
    
    # Delete the identified paragraphs
    for para in paragraphs_to_delete:
        p = para._p
        p.getparent().remove(p)
        print(f"Deleted paragraph with $0 BudgetSplit")

    # Also check table cells for BudgetSplit $0 values
    for tbl in doc.tables:
        rows_to_delete = []
        for row in tbl.rows:
            combined_text = " ".join(para.text for cell in row.cells for para in cell.paragraphs).strip()
            # Look for the same patterns in table rows with conservative approach
            should_delete = False
            
            # Pattern 1: Row with just ($0) or ($0.00)
            if re.search(r'^\s*\(\$0(?:\.00)?\)\s*$', combined_text):
                should_delete = True
            
            # Pattern 2: Row ending with ($0)
            elif re.search(r'\(\$0(?:\.00)?\)\s*$', combined_text):
                should_delete = True
            
            # Pattern 3: Row ending with just $0
            elif re.search(r'\$0(?:\.00)?\s*$', combined_text) and len(combined_text) < 100:
                should_delete = True
            
            # Pattern 4: Row with $0 and budget-related keywords
            elif (re.search(r'\$0(?:\.00)?\b', combined_text) and 
                  any(keyword in combined_text.lower() for keyword in ["deliverable", "milestone", "task", "budget", "split", "cost", "fee", "amount"]) and
                  len(combined_text) < 200):
                should_delete = True
            
            if should_delete:
                rows_to_delete.append(row)
                print(f"Marking table row for deletion (contains $0 BudgetSplit): '{combined_text}'")
        
        # Delete the identified rows
        for row in rows_to_delete:
            row._tr.getparent().remove(row._tr)
            print(f"Deleted table row with $0 BudgetSplit")

    for para in list(doc.paragraphs):
        text = para.text.strip()
        if text.startswith("<<Member:") and text.endswith(">>"):
            p = para._p
            p.getparent().remove(p)

    # FINAL PASS - Make sure all bracketed placeholders are replaced
    # This catches any instances that might have been missed in the first pass
    print("Running final pass to catch any missed placeholders...")
    
    def final_replace_pass(para):
        text = para.text
        changes_made = False
        
        # Check for all variations of Client placeholders
        client_placeholders = ["[Client]", "[CLIENT]"]
        if any(placeholder in text for placeholder in client_placeholders) and "CLIENT" in field_values:
            client_value = field_values["CLIENT"]
            for run in para.runs:
                run_text = run.text
                for placeholder in client_placeholders:
                    if placeholder in run_text:
                        run.text = run.text.replace(placeholder, client_value)
                        changes_made = True
                        print(f"Final pass: Replaced '{placeholder}' with '{client_value}'")
        
        # Check for all variations of Treatment placeholders
        treatment_placeholders = ["[Treatment]", "Treatment", "[TREATMENT]", "TREATMENT"]
        if any(placeholder in text for placeholder in treatment_placeholders) and "TREATMENT_NAME" in field_values:
            treatment_value = field_values["TREATMENT_NAME"]
            for run in para.runs:
                run_text = run.text
                for placeholder in treatment_placeholders:
                    if placeholder in run_text:
                        run.text = run.text.replace(placeholder, treatment_value)
                        changes_made = True
                        print(f"Final pass: Replaced '{placeholder}' with '{treatment_value}'")
        
        # Check for all variations of Indication placeholders
        indication_placeholders = ["[Indication]", "Indication", "[INDICATION]", "INDICATION"]
        if any(placeholder in text for placeholder in indication_placeholders) and "INDICATION" in field_values:
            indication_value = field_values["INDICATION"]
            for run in para.runs:
                run_text = run.text
                for placeholder in indication_placeholders:
                    if placeholder in run_text:
                        run.text = run.text.replace(placeholder, indication_value)
                        changes_made = True
                        print(f"Final pass: Replaced '{placeholder}' with '{indication_value}'")
        
        # Check for all variations of BudgetTotal placeholders
        budget_total_placeholders = ["[BudgetTotal]", "<<BudgetTotal>>", "BudgetTotal"]
        if any(placeholder in text for placeholder in budget_total_placeholders) and "BudgetTotal" in field_values:
            budget_value = field_values["BudgetTotal"]
            for run in para.runs:
                run_text = run.text
                for placeholder in budget_total_placeholders:
                    if placeholder in run_text:
                        run.text = run.text.replace(placeholder, budget_value)
                        changes_made = True
                        print(f"Final pass: Replaced '{placeholder}' with '{budget_value}'")
        
        # Check for all variations of OptBudgetTotal placeholders
        opt_budget_total_placeholders = ["[OptBudgetTotal]", "<<OptBudgetTotal>>", "OptBudgetTotal"]
        if any(placeholder in text for placeholder in opt_budget_total_placeholders) and "OptBudgetTotal" in field_values:
            opt_budget_value = field_values["OptBudgetTotal"]
            for run in para.runs:
                run_text = run.text
                for placeholder in opt_budget_total_placeholders:
                    if placeholder in run_text:
                        run.text = run.text.replace(placeholder, opt_budget_value)
                        changes_made = True
                        print(f"Final pass: Replaced '{placeholder}' with '{opt_budget_value}'")
        
        # Check for all variations of BudgetSplit placeholders
        budget_split_placeholders = ["[BudgetSplit]", "<<BudgetSplit>>", "BudgetSplit"]
        if any(placeholder in text for placeholder in budget_split_placeholders) and "BudgetSplit" in field_values:
            split_value = field_values["BudgetSplit"]
            for run in para.runs:
                run_text = run.text
                for placeholder in budget_split_placeholders:
                    if placeholder in run_text:
                        run.text = run.text.replace(placeholder, split_value)
                        changes_made = True
                        print(f"Final pass: Replaced '{placeholder}' with '{split_value}'")
        
        # Check for numbered BudgetSplit placeholders (BudgetSplit1, BudgetSplit2, etc.)
        for i in range(1, 21):  # Check up to 20 budget splits
            field_key = f"BudgetSplit{i}"
            if field_key in field_values:
                split_value = field_values[field_key]
                numbered_placeholders = [f"[BudgetSplit{i}]", f"<<BudgetSplit{i}>>", f"BudgetSplit{i}"]
                if any(placeholder in text for placeholder in numbered_placeholders):
                    for run in para.runs:
                        run_text = run.text
                        for placeholder in numbered_placeholders:
                            if placeholder in run_text:
                                run.text = run.text.replace(placeholder, split_value)
                                changes_made = True
                                print(f"Final pass: Replaced '{placeholder}' with '{split_value}'")
        
        return changes_made
    
    # Process all paragraphs in the document body
    total_replacements = 0
    for paragraph in doc.paragraphs:
        if final_replace_pass(paragraph):
            total_replacements += 1
    
    # Process all paragraphs in tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    if final_replace_pass(paragraph):
                        total_replacements += 1
    
    # Process all paragraphs in headers and footers
    for section in doc.sections:
        for paragraph in section.header.paragraphs:
            if final_replace_pass(paragraph):
                total_replacements += 1
        for table in section.header.tables:
            for row in table.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        if final_replace_pass(paragraph):
                            total_replacements += 1
        for paragraph in section.footer.paragraphs:
            if final_replace_pass(paragraph):
                total_replacements += 1
        for table in section.footer.tables:
            for row in table.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        if final_replace_pass(paragraph):
                            total_replacements += 1
    
    if total_replacements > 0:
        print(f"Final pass: Made {total_replacements} additional replacements")
    else:
        print("Final pass: No additional replacements needed")

    # NEW: Radically different approach to set all sections to landscape orientation
    # Instead of directly setting section.orientation, we'll modify the section properties
    # through the underlying XML
    if is_aesara_template:
        try:
            # Get the document part
            document_part = doc.part
            # Get the document element
            document_element = document_part.element
            
            # Find all section properties in the document
            for sectPr in document_element.xpath('.//w:sectPr', namespaces=document_part.oxml.nsmap):
                # Find or create the page size element
                pgSz = sectPr.find('.//w:pgSz', namespaces=document_part.oxml.nsmap)
                if pgSz is None:
                    # Create new page size element if it doesn't exist
                    pgSz = OxmlElement('w:pgSz')
                    sectPr.append(pgSz)
                
                # Set the orientation to landscape by setting w:orient="landscape"
                pgSz.set(qn('w:orient'), 'landscape')
                
                # Swap width and height for landscape orientation
                # Standard letter size: 11906 (width) x 16838 (height) in twips for portrait
                # For landscape: 16838 (width) x 11906 (height)
                pgSz.set(qn('w:w'), '16838')
                pgSz.set(qn('w:h'), '11906')
                
                # Set margins appropriate for landscape orientation
                # Find or create the page margin element
                pgMar = sectPr.find('.//w:pgMar', namespaces=document_part.oxml.nsmap)
                if pgMar is None:
                    # Create new page margin element if it doesn't exist
                    pgMar = OxmlElement('w:pgMar')
                    sectPr.append(pgMar)
                
                # Set margins (in twips): top, right, bottom, left
                pgMar.set(qn('w:top'), '1440')    # 1 inch top margin
                pgMar.set(qn('w:right'), '1440')  # 1 inch right margin
                pgMar.set(qn('w:bottom'), '1440') # 1 inch bottom margin
                pgMar.set(qn('w:left'), '1440')   # 1 inch left margin
                pgMar.set(qn('w:header'), '720')  # 0.5 inch header
                pgMar.set(qn('w:footer'), '720')  # 0.5 inch footer
                
                # Adjust the gutter and page setup for landscape
                pgMar.set(qn('w:gutter'), '0')
                if hasattr(sectPr, 'set'):  # Check if the method exists
                    sectPr.set(qn('w:rtlGutter'), '0')
            
            # Alternative approach as a backup - use the simpler API
            for section in doc.sections:
                section.orientation = WD_ORIENT.LANDSCAPE
                section.page_width, section.page_height = section.page_height, section.page_width
            
            # Adjust table widths for landscape orientation
            # This ensures tables use the full width of the landscape page
            for table in doc.tables:
                try:
                    # Set table to 90% of page width
                    table.autofit = False
                    table.width = Inches(9.5)  # Letter landscape is about 11 inches wide
                    
                    # Distribute column widths proportionally
                    col_count = len(table.columns)
                    if col_count > 0:
                        for cell in table.rows[0].cells:
                            cell.width = Inches(9.5 / col_count)
                except Exception as e:
                    print(f"Error adjusting table width: {e}")
        
        except Exception as e:
            print(f"Error setting landscape orientation: {e}")
            # Fallback to the original method
            for section in doc.sections:
                section.orientation = WD_ORIENT.LANDSCAPE

    # Highlight unmodified template words in bold red if requested (for all templates when Generate Anyway is clicked)
    if highlight_unmodified:
        _highlight_template_words(doc)

    doc.save(output_file)

def _highlight_template_words(doc):
    """Highlight unmodified template words in bold red"""
    import re
    
    # Define the pattern for template words to highlight
    template_words = r'\b(YEAR|SEARCH|DATABASE|DATE|COMPETITOR|VALUE)\b'
    
    # Process all paragraphs in the document
    for paragraph in doc.paragraphs:
        _highlight_words_in_paragraph(paragraph, template_words)
    
    # Process all tables in the document
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    _highlight_words_in_paragraph(paragraph, template_words)

def _highlight_words_in_paragraph(paragraph, template_words_pattern):
    """Highlight template words in a specific paragraph while preserving all other formatting"""
    import re
    from docx.shared import RGBColor
    
    # Process runs from end to beginning to avoid index issues when inserting new runs
    runs_to_process = list(enumerate(paragraph.runs))
    
    for run_index, run in reversed(runs_to_process):
        run_text = run.text
        if not run_text:
            continue
            
        # Find template word matches in this run
        matches = list(re.finditer(template_words_pattern, run_text))
        if not matches:
            continue  # No template words in this run, leave it unchanged
        
        # Store original formatting of this run
        original_bold = run.bold
        original_font_name = run.font.name
        original_font_size = run.font.size
        original_font_color = run.font.color.rgb
        
        # Process matches from end to beginning to maintain indices
        for match in reversed(matches):
            match_start = match.start()
            match_end = match.end()
            match_text = match.group()
            
            # Split the run into three parts: before, match, after
            before_text = run_text[:match_start]
            after_text = run_text[match_end:]
            
            # Update the original run to contain only the "before" text
            run.text = before_text
            
            # Create a new run for the template word (highlighted in red)
            template_run = paragraph.add_run(match_text)
            template_run.bold = True
            template_run.font.color.rgb = RGBColor(220, 38, 38)  # Red color
            template_run.font.name = original_font_name
            template_run.font.size = original_font_size
            
            # Create a new run for the "after" text with original formatting
            if after_text:
                after_run = paragraph.add_run(after_text)
                after_run.bold = original_bold
                after_run.font.name = original_font_name
                after_run.font.size = original_font_size
                if original_font_color:
                    after_run.font.color.rgb = original_font_color
            
            # Update run_text for next iteration (in case there are multiple matches)
            run_text = before_text
            
            # Move the new runs to the correct position
            # Get the paragraph element
            p_element = paragraph._p
            
            # Find the position of the original run
            run_element = run._r
            run_position = list(p_element).index(run_element)
            
            # Move the template run to right after the original run
            template_element = template_run._r
            p_element.remove(template_element)
            p_element.insert(run_position + 1, template_element)
            
            # Move the after run (if it exists) to right after the template run
            if after_text:
                after_element = after_run._r
                p_element.remove(after_element)
                p_element.insert(run_position + 2, after_element)

def _add_text_with_original_formatting(paragraph, text, original_runs, start_position):
    """Add text to paragraph while preserving original formatting"""
    if not text:
        return
    
    # For simplicity, add the text with basic formatting
    # In a more complex implementation, we would map back to the original run formatting
    new_run = paragraph.add_run(text)
    # Apply basic black formatting
    new_run.font.color.rgb = RGBColor(0, 0, 0)  # Black
    new_run.font.name = "Arial"
    new_run.font.size = Pt(10)



def run_generator(self):
    """Generate the proposal document - MODIFIED VERSION"""
    # Save current task data
    current_label = self.task_var.get()
    if current_label.startswith("Task"):
        idx = int(current_label.split()[1]) - 1
        if 0 <= idx < len(self.task_blocks):
            raw_budget = self.budget_entry.get().strip().lstrip("$").replace(",", "")
            self.task_blocks[idx].budget = raw_budget
            self.task_blocks[idx].timeline = self.timeline_entry.get().strip()

    # Get client value
    client_value = self._get_client_company_value()
    if client_value == "Other (Custom)":
        client_value = self._get_custom_client_name()
        if not client_value:
            return
    
    # Validate required fields
    required = [
        client_value,
        self.title_entry.get().strip(),
        self.writer_var.get().strip(),
        self.proposal_type_var.get().strip(),
        self.indication_entry.get().strip(),
        self.number_entry.get().strip(),
        self.lead_entry.get().strip(),
        self.client_email_entry.get().strip(),
        self.client_role_entry.get().strip()
    ]
    
    # Check if treatment_entry exists, if not use indication
    if hasattr(self, 'treatment_entry'):
        required.append(self.treatment_entry.get().strip())
    
    if any(not v or v.startswith("Select ") for v in required):
        messagebox.showerror("Error", "Please fill in all required fields and make selections.")
        return
        
            # Validate template selection
        if not hasattr(self, 'template_var') or self.template_var.get().strip().startswith("Select "):
            messagebox.showerror("Error", "Please select a proposal template.")
            return

        # Ensure Client_Templates folder exists if using client template
        if self.template_var.get().strip() == "Client Proposal Template" and client_value != "Other (Custom)":
            if not self._ensure_client_templates_folder():
                return

        # Determine which template to use based on selection
        template_selection = self.template_var.get().strip()
        # client_value already defined above
    
    if template_selection == "Client Proposal Template":
        # Use client-specific template from Client_Templates folder
        if client_value == "Other (Custom)":
            # For custom clients, ask for template file
            template_file = self._get_custom_template_file()
            if not template_file:
                return
        else:
            # Generate template filename from client name in Client_Templates folder
            template_file = self._get_client_template_filename(client_value)
    else:
        # Use default AESARA template (in main folder)
        template_file = TEMPLATE_PATH
        
    if template_file is None:
        return  # User cancelled template selection     
        
    # Check if template file exists
    if not os.path.exists(template_file):
        # Show error with suggestion to create the template
        self._show_template_not_found_error(template_file, client_value, template_selection)
        return

    # Get writer information
    writer_name = self.writer_var.get()
    if writer_name == "Jaymin Patel, PharmD":
        writer_email = "jaymin@aesara.com"
        writer_title = "Associate Director"
    else:
        writer_email = "fadi.manuel@aesara.com"
        writer_title = "Manager"

    def insert_blank_before_deliverable(text):
        lines = text.splitlines()
        idx = len(lines) - 1
        while idx >= 0 and not lines[idx].strip():
            idx -= 1
        if idx <= 0:
            return text
        if lines[idx - 1].strip() == "":
            return "\n".join(lines)
        new_lines = lines[:idx] + [""] + [lines[idx]]
        return "\n".join(new_lines)

    # Process objective - use the stored objective version
    if self.objectives_versions:
        obj_idx = self.last_objective_version
            
        # Ensure the index is valid
        if obj_idx >= len(self.objectives_titles[0]):
            obj_idx = 0

        raw_obj_title = self.objectives_titles[0][obj_idx]
        raw_obj_body  = self.objectives_versions[0][obj_idx]
        raw_obj = f"{raw_obj_title}\n\n{raw_obj_body}"
        lines = raw_obj.splitlines()
        body_start = 1
        if len(lines) > 1 and lines[1].strip() == "":
            body_start = 2
        body_lines = lines[body_start:]
        body_text = "\n".join(body_lines).strip()
        objective_text = insert_blank_before_deliverable(body_text)
    else:
        objective_text = ""

    # Process tasks
    modified_tasks = []
    for block in self.task_blocks:
        txt = insert_blank_before_deliverable(block.selected_text)
        modified_tasks.append(txt)
    all_tasks = "\n\n".join(modified_tasks)

    # Format date
    raw_date = self.date_entry.get().strip()
    try:
        dt = datetime.strptime(raw_date, "%m-%d-%Y")
        formatted_date = dt.strftime("%B %d, %Y")
    except ValueError:
        formatted_date = raw_date
    date_field = f"[{formatted_date}]"

    # Get final client value
    final_client_value = self._get_client_company_value()
    if final_client_value == "Other (Custom)":
        final_client_value = self._get_custom_client_name()

    # Get treatment name - handle if field doesn't exist
    if hasattr(self, 'treatment_entry'):
        treatment_name = self.treatment_entry.get()
    else:
        # Fallback to indication if treatment_entry doesn't exist
        treatment_name = self.indication_entry.get()

    # Build fields dictionary
    fields = {
        "COMPANY":          "Aesara",
        "CLIENT":           final_client_value,
        "PROPOSAL_TITLE":   self.title_entry.get(),
        "PROPOSAL_WRITER":  writer_name,
        "WRITER_TITLE":     writer_title,
        "EMAIL":            writer_email,
        "CLIENT_EMAIL":     self.client_email_entry.get(),
        "CLIENT_PHONE":     self.client_phone_entry.get(),
        "CLIENT_ROLE":      self.client_role_entry.get(),
        "PROPOSAL_TYPE":    self.proposal_type_var.get(),
        "TREATMENT_NAME":   treatment_name,
        "INDICATION":       self.indication_entry.get(),
        "PROPOSAL_NUMBER":  self.number_entry.get(),
        "DATE":             date_field,
        "CLIENT_LEAD":      self.lead_entry.get(),
        "OBJECTIVE":        objective_text,
        "TASK":             all_tasks,
        # ADDED: Template type indicator
        "TEMPLATE_TYPE":    "client" if template_selection == "Client Proposal Template" else "aesara"
    }

    # Process task-specific fields
    regular_task_counter = 1  # Counter for non-optional tasks in AESARA templates
    for i, block in enumerate(self.task_blocks, start=1):
        # For AESARA templates, skip optional tasks in regular placeholders
        if template_selection != "Client Proposal Template" and getattr(block, 'is_optional', False):
            continue  # Skip this task for regular placeholders
            
        lines = [ln for ln in block.selected_text.splitlines() if ln.strip()]
        if lines:
            title_line = lines[0]
            raw_deliverable = lines[-1]
            prefix = "Deliverable(s):"
            if raw_deliverable.startswith(prefix):
                deliverable_text = raw_deliverable[len(prefix):].lstrip()
            else:
                deliverable_text = raw_deliverable
            
            # Use regular_task_counter for AESARA templates, original i for client templates
            field_index = regular_task_counter if template_selection != "Client Proposal Template" else i
            fields[f"Deliverable{field_index}"] = deliverable_text
        else:
            field_index = regular_task_counter if template_selection != "Client Proposal Template" else i
            fields[f"Deliverable{field_index}"] = ""
            title_line = ""
        
        field_index = regular_task_counter if template_selection != "Client Proposal Template" else i
        fields[f"Task{field_index}"] = title_line

        raw_budget = block.budget.strip().lstrip("$").replace(",", "")
        if raw_budget.isdigit():
            formatted = f"${int(raw_budget):,}"
        else:
            formatted = ""
        fields[f"Budget{field_index}"] = formatted

        timeline_val = block.timeline.strip()
        
        # For Kite client template, calculate date ranges
        if template_selection == "Client Proposal Template" and final_client_value.lower() == "kite":
            # Store timeline weeks for date calculation
            if i == 1:  # First task, initialize the list
                timeline_weeks_list = []
            timeline_weeks_list.append(timeline_val)
            
            # Calculate date ranges after processing all tasks
            if i == len(self.task_blocks):  # Last task
                # Get start date
                if hasattr(self, 'project_start_entry'):
                    start_date_str = self.project_start_entry.get().strip()
                else:
                    start_date_str = self.date_entry.get().strip()
                
                timeline_dates = calculate_timeline_dates(start_date_str, timeline_weeks_list)
                
                # Update all timeline fields with date ranges
                for j, date_range in enumerate(timeline_dates, start=1):
                    if j <= len(self.task_blocks):
                        fields[f"Timeline{j}"] = date_range
            else:
                fields[f"Timeline{field_index}"] = timeline_val  # Temporary, will be overwritten
        else:
            # For non-Kite templates, use weeks as before
            fields[f"Timeline{field_index}"] = timeline_val
        
        # Increment counter for non-optional tasks in AESARA templates
        if template_selection != "Client Proposal Template":
            regular_task_counter += 1



    # Process optional tasks for special placeholders
    optional_task_counter = 1
    for i, block in enumerate(self.task_blocks, start=1):
        if getattr(block, 'is_optional', False):
            lines = [ln for ln in block.selected_text.splitlines() if ln.strip()]
            if lines:
                title_line = lines[0]
                raw_deliverable = lines[-1]
                prefix = "Deliverable(s):"
                if raw_deliverable.startswith(prefix):
                    deliverable_text = raw_deliverable[len(prefix):].lstrip()
                else:
                    deliverable_text = raw_deliverable
            else:
                title_line = ""
                deliverable_text = ""
            
            # Optional task placeholders
            fields[f"TaskOptional{optional_task_counter}"] = title_line
            fields[f"OptDeliverable{optional_task_counter}"] = deliverable_text
            fields[f"OptTimeline{optional_task_counter}"] = block.timeline.strip()
            
            # Optional task budget
            raw_budget = block.budget.strip().lstrip("$").replace(",", "")
            if raw_budget.isdigit():
                formatted_budget = f"${int(raw_budget):,}"
            else:
                formatted_budget = ""
            fields[f"OptBudget{optional_task_counter}"] = formatted_budget
            
            optional_task_counter += 1

    # Calculate totals (excluding optional tasks from main budget)
    total = 0
    optional_total = 0
    for block in self.task_blocks:
        if block.budget.isdigit():
            if getattr(block, 'is_optional', False):
                optional_total += int(block.budget)
            else:
                total += int(block.budget)
    
    formatted_total = f"${total:,}" if total else "$0"
    formatted_optional_total = f"${optional_total:,}" if optional_total else "$0"
    fields["BudgetTotal"] = formatted_total
    fields["OptionalBudgetTotal"] = formatted_optional_total
    fields["OptBudgetTotal"] = formatted_optional_total  # Add support for <<OptBudgetTotal>> placeholder

    # Calculate budget split only for non-optional tasks
    non_optional_tasks = len([block for block in self.task_blocks if not getattr(block, 'is_optional', False)])
    if non_optional_tasks > 0:
        split_amount = total / non_optional_tasks
        formatted_split = f"${split_amount:,.2f}"
    else:
        formatted_split = "$0.00"
    fields["BudgetSplit"] = formatted_split
        
    # Debug output - ADD THIS AFTER THE BUDGETSPLIT FIELD SETTING
    print("=== DEBUG: BudgetSplit Fields ===")
    for key, value in fields.items():
        if "BudgetSplit" in key:
            print(f"{key}: {value}")
    print("=== END DEBUG ===")

    # Set logo path
    fields["LOGO"] = AESARA_LOGO  # Use the constant from the top of the file

    # Get selected team members
    selected_team_members = self.get_selected_team_members()
    fields["TeamMembers"] = selected_team_members

    # Get output path
    out_path = filedialog.asksaveasfilename(
        defaultextension=".docx",
        filetypes=[("Word Files", "*.docx")],
        initialfile=f"{fields['PROPOSAL_TITLE']}.docx"
    )
    if not out_path:
        return

    try:
        # Generate the proposal
        selected_team_members = self.get_selected_team_members()

        # Add team members to fields dictionary
        fields["TeamMembers"] = selected_team_members

        # Convert to list for template processing
        selected_members_list = selected_team_members.split(", ") if selected_team_members else []
        
        # DEBUG: Check BudgetSplit fields before template injection
        print("=== BudgetSplit Fields Being Passed ===")
        print(f"Template selection: {template_selection}")
        print(f"Number of tasks: {len(self.task_blocks)}")
        print(f"Total budget: {total}")
        for key, value in fields.items():
            if "BudgetSplit" in key:
                print(f"{key}: '{value}'")
        print("=== End BudgetSplit Fields ===")
        
        inject_into_template(
            template_file,
            fields,
            selected_members=selected_members_list,
            output_file=out_path
        )
        
        messagebox.showinfo("Success", f"Proposal saved to:\n{out_path}")

        # Open the file automatically - cross-platform solution
        try:
            if platform.system() == "Windows":
                os.startfile(out_path)
            elif platform.system() == "Darwin":  # macOS
                subprocess.run(["open", out_path], check=False)
            else:  # Linux and other Unix-like systems
                subprocess.run(["xdg-open", out_path], check=False)
        except Exception as e:
            print(f"Could not automatically open file: {e}")
            # Don't show error to user, just print to console
            
    except Exception as e:
        messagebox.showerror("Error", f"Failed to generate proposal:\n{str(e)}")

class ModernCard(ctk.CTkFrame):
    """A modern card widget with clean styling"""
    def __init__(self, parent, **kwargs):
        # Remove hover-related parameters
        kwargs.pop('hover_color', None)
        kwargs.pop('shadow_blur', None)
        
        super().__init__(parent, **kwargs)

class ModernMultiSelectDropdown(ctk.CTkFrame):
    """A dropdown widget that allows multiple selections with ordering"""
    def __init__(self, parent, values, width=300, height=35, **kwargs):
        super().__init__(parent, fg_color="#F3F4F6", corner_radius=10, **kwargs)
        
        self.values = values
        self.selected_values = []  # Changed from set to list to maintain order
        self.width = width
        self.height = height
        self.dropdown_open = False
        self.root_window = self._get_root_window()
        self.is_hovering = False
        
        # Configure the frame - only set height, allow width to be flexible
        self.configure(height=height)
        if width:  # Only set width if explicitly provided
            self.configure(width=width)
            self.pack_propagate(False)
        else:
            self.pack_propagate(True)  # Allow frame to expand
        
        # Main button frame
        self.button_frame = ctk.CTkFrame(self, fg_color="transparent")
        self.button_frame.pack(fill="both", expand=True)
        
        # Display label showing selected count
        self.display_label = ctk.CTkLabel(
            self.button_frame,
            text="Select Team Members",
            font=("SF Pro Display", 14),
            text_color="#374151",
            anchor="w"
        )
        self.display_label.pack(side="left", fill="x", expand=True, padx=(10, 5))
        
        # Arrow container frame for better hover control
        self.arrow_frame = ctk.CTkFrame(
            self.button_frame, 
            fg_color="transparent",
            width=30,
            height=25,
            corner_radius=6
        )
        self.arrow_frame.pack(side="right", padx=(0, 8), pady=2)
        self.arrow_frame.pack_propagate(False)
        
        # Dropdown arrow with modern styling
        self.arrow_label = ctk.CTkLabel(
            self.arrow_frame,
            text="▼",
            font=("SF Pro Display", 12, "bold"),
            text_color="#6B7280",
            width=30,
            height=25
        )
        self.arrow_label.pack(expand=True)
        
        # Bind click events to all components
        self.bind("<Button-1>", self.toggle_dropdown)
        self.button_frame.bind("<Button-1>", self.toggle_dropdown)
        self.display_label.bind("<Button-1>", self.toggle_dropdown)
        self.arrow_frame.bind("<Button-1>", self.toggle_dropdown)
        self.arrow_label.bind("<Button-1>", self.toggle_dropdown)
        
        # Bind hover events for nice effects
        self.bind("<Enter>", self.on_enter)
        self.bind("<Leave>", self.on_leave)
        self.button_frame.bind("<Enter>", self.on_enter)
        self.button_frame.bind("<Leave>", self.on_leave)
        self.display_label.bind("<Enter>", self.on_enter)
        self.display_label.bind("<Leave>", self.on_leave)
        self.arrow_frame.bind("<Enter>", self.on_enter)
        self.arrow_frame.bind("<Leave>", self.on_leave)
        self.arrow_label.bind("<Enter>", self.on_enter)
        self.arrow_label.bind("<Leave>", self.on_leave)
        
        # Dropdown window (initially None)
        self.dropdown_window = None
        
        # Initialize selection labels dictionary (created when dropdown opens)
        self.selection_labels = {}
    
    def on_enter(self, event=None):
        """Handle mouse enter - hover effect"""
        if not self.is_hovering and not self.dropdown_open:
            self.is_hovering = True
            # Lighten the main frame
            self.configure(fg_color="#E5E7EB")
            # Highlight the arrow
            self.arrow_frame.configure(fg_color="#D1D5DB")
            self.arrow_label.configure(text_color="#374151")
            # Add subtle border effect
            self.configure(border_width=1, border_color="#D1D5DB")
    
    def on_leave(self, event=None):
        """Handle mouse leave - remove hover effect"""
        if self.is_hovering and not self.dropdown_open:
            self.is_hovering = False
            # Reset to normal colors
            self.configure(fg_color="#F3F4F6")
            self.arrow_frame.configure(fg_color="transparent")
            self.arrow_label.configure(text_color="#6B7280")
            # Remove border
            self.configure(border_width=0)
    
    def _get_root_window(self):
        """Get the root window to calculate absolute positions"""
        parent = self.master
        while parent.master:
            parent = parent.master
        return parent
    
    def toggle_dropdown(self, event=None):
        """Toggle the dropdown open/closed"""
        if self.dropdown_open:
            self.close_dropdown()
        else:
            self.open_dropdown()
    
    def open_dropdown(self):
        """Open the dropdown menu as a lightweight top-level window"""
        if self.dropdown_open:
            return
            
        self.dropdown_open = True
        self.is_hovering = False
        
        # Update styling for open state
        self.configure(fg_color="#E5E7EB", border_width=2, border_color="#8C52FF")
        self.arrow_frame.configure(fg_color="#8C52FF")
        self.arrow_label.configure(text="▲", text_color="white")
        
        # Create a lightweight top-level window
        self.dropdown_window = ctk.CTkToplevel(self.root_window)
        self.dropdown_window.withdraw()  # Hide initially
        self.dropdown_window.overrideredirect(True)  # Remove window decorations
        self.dropdown_window.attributes('-topmost', True)  # Always on top
        
        # Calculate position - simplified
        self.update_idletasks()
        abs_x = self.winfo_rootx()
        abs_y = self.winfo_rooty() + self.winfo_height() + 2
        
        # Calculate optimal height (lighter calculation)
        max_visible_items = 12  # Show max 12 items before scrolling
        item_height = 35
        dropdown_height = min(len(self.values) * item_height + 60, max_visible_items * item_height + 60)
        
        # Simple screen boundary check
        screen_height = self.root_window.winfo_screenheight()
        if abs_y + dropdown_height > screen_height - 50:
            abs_y = self.winfo_rooty() - dropdown_height - 2
        
        # Use actual widget width for responsive behavior
        dropdown_width = max(self.winfo_width(), 300)  # Minimum 300px width
        
        # Set window geometry
        self.dropdown_window.geometry(f"{dropdown_width}x{dropdown_height}+{abs_x}+{abs_y}")
        self.dropdown_window.configure(fg_color="#FFFFFF")
        
        # Create simple main frame (no heavy scrollable frame initially)
        main_frame = ctk.CTkFrame(self.dropdown_window, fg_color="#FFFFFF", corner_radius=8)
        main_frame.pack(fill="both", expand=True, padx=1, pady=1)
        
        # Only use scrollable frame if we have many items
        if len(self.values) > max_visible_items:
            content_frame = ctk.CTkScrollableFrame(
                main_frame,
                fg_color="#FFFFFF",
                corner_radius=6,
                scrollbar_button_color="#E5E7EB",
                scrollbar_button_hover_color="#D1D5DB"
            )
        else:
            content_frame = ctk.CTkFrame(main_frame, fg_color="#FFFFFF", corner_radius=6)
        
        content_frame.pack(fill="both", expand=True, padx=8, pady=8)
        
        # Create selection items with order numbers instead of checkboxes
        self.selection_vars = {}
        self.selection_labels = {}
        
        for i, value in enumerate(self.values):
            # Simple frame without height restrictions for better performance
            item_frame = ctk.CTkFrame(content_frame, fg_color="transparent")
            item_frame.pack(fill="x", pady=1)
            
            # Create a frame for the order number display
            order_frame = ctk.CTkFrame(item_frame, width=30, height=24, fg_color="#E5E7EB", corner_radius=6)
            order_frame.pack(side="left", padx=(8, 5), pady=3)
            order_frame.pack_propagate(False)
            
            # Add order label (will show the selection order number)
            order_index = self.selected_values.index(value) + 1 if value in self.selected_values else 0
            order_text = str(order_index) if order_index > 0 else ""
            order_label = ctk.CTkLabel(
                order_frame,
                text=order_text,
                font=("SF Pro Display", 12, "bold"),
                text_color="#374151",
                width=30,
                height=24
            )
            order_label.pack(expand=True)
            self.selection_labels[value] = order_label
            
            # Add the member name
            name_label = ctk.CTkLabel(
                item_frame,
                text=value,
                font=("SF Pro Display", 13),
                text_color="#374151",
                anchor="w"
            )
            name_label.pack(side="left", fill="x", expand=True, padx=5, pady=3)
            
            # Make the entire frame clickable
            item_frame.bind("<Button-1>", lambda e, v=value: self.toggle_selection(v))
            name_label.bind("<Button-1>", lambda e, v=value: self.toggle_selection(v))
            order_frame.bind("<Button-1>", lambda e, v=value: self.toggle_selection(v))
            order_label.bind("<Button-1>", lambda e, v=value: self.toggle_selection(v))
        
        # Simple Done button at bottom
        done_button = ctk.CTkButton(
            main_frame,
            text="✓ Done",
            command=self.close_dropdown,
            fg_color="#10B981",
            hover_color="#059669",
            width=80,
            height=28,
            font=("SF Pro Display", 12, "bold")
        )
        done_button.pack(pady=(5, 8))
        
        # Show window immediately for smooth experience
        self.dropdown_window.deiconify()
        self.dropdown_window.lift()
        
        # Simplified event binding with shorter delay
        self.root_window.after(150, self._bind_click_outside_delayed)
    
    def _bind_click_outside_delayed(self):
        """Bind the click-outside event after a minimal delay"""
        if self.dropdown_open and self.dropdown_window:
            self.root_window.bind("<Button-1>", self.check_click_outside, add="+")
    
    def close_dropdown(self):
        """Close the dropdown menu quickly"""
        if not self.dropdown_open:
            return
            
        self.dropdown_open = False
        
        # Reset styling to normal state
        self.configure(fg_color="#F3F4F6", border_width=0)
        self.arrow_frame.configure(fg_color="transparent")
        self.arrow_label.configure(text="▼", text_color="#6B7280")
        
        # Cleanup events first
        try:
            self.root_window.unbind("<Button-1>")
        except:
            pass
        
        # Quick destroy
        if self.dropdown_window:
            self.dropdown_window.destroy()
            self.dropdown_window = None
        
        # Update display
        self.update_display_text()
        
        # Reset hover state
        self.is_hovering = False
    
    def check_click_outside(self, event):
        """Lightweight click-outside detection"""
        if not self.dropdown_open or not self.dropdown_window:
            return
            
        try:
            # Simple boundary check
            dropdown_x = self.dropdown_window.winfo_rootx()
            dropdown_y = self.dropdown_window.winfo_rooty()
            dropdown_width = self.dropdown_window.winfo_width()
            dropdown_height = self.dropdown_window.winfo_height()
            
            click_x = event.x_root
            click_y = event.y_root
            
            # Close if click is clearly outside
            if not (dropdown_x <= click_x <= dropdown_x + dropdown_width and 
                   dropdown_y <= click_y <= dropdown_y + dropdown_height):
                self.close_dropdown()
        except:
            self.close_dropdown()
    
    def toggle_selection(self, value):
        """Toggle selection and update order numbers"""
        if value in self.selected_values:
            # Remove from selection
            self.selected_values.remove(value)
            # Update the label to show empty
            if value in self.selection_labels:
                self.selection_labels[value].configure(text="")
        else:
            # Add to selection
            self.selected_values.append(value)
            # Update the label to show the new order number
            if value in self.selection_labels:
                self.selection_labels[value].configure(text=str(len(self.selected_values)))
        
        # Immediate display update for responsiveness
        self.update_display_text()
        
        # Update all order numbers to reflect current state
        self.update_order_numbers()
    
    def update_order_numbers(self):
        """Update all order number labels to reflect current selection order"""
        # Only update if the dropdown has been opened and selection_labels exist
        if not hasattr(self, 'selection_labels') or not self.selection_labels:
            return
            
        for value in self.values:
            if value in self.selected_values:
                order_index = self.selected_values.index(value) + 1
                if value in self.selection_labels:
                    self.selection_labels[value].configure(text=str(order_index))
            else:
                if value in self.selection_labels:
                    self.selection_labels[value].configure(text="")
    
    def update_display_text(self):
        """Update the display text based on selected values"""
        count = len(self.selected_values)
        if count == 0:
            self.display_label.configure(text="Select Team Members")
        elif count == 1:
            selected_name = self.selected_values[0]
            if len(selected_name) > 25:
                display_text = selected_name[:22] + "..."
            else:
                display_text = selected_name
            self.display_label.configure(text=display_text)
        else:
            self.display_label.configure(text=f"{count} members selected")
    
    def get_selected_values(self):
        """Return the list of selected values in order"""
        return self.selected_values.copy()
    
    def set_selected_values(self, values):
        """Set the selected values programmatically"""
        try:
            self.selected_values = list(values) if values else []
            self.update_display_text()
            self.update_order_numbers()
        except Exception as e:
            print(f"Warning: Error setting selected values in ModernMultiSelectDropdown: {e}")
            # Fallback: just set the values without updating UI elements
            self.selected_values = list(values) if values else []
    
    def get_selected_as_string(self):
        """Return selected values as comma-separated string in selection order"""
        return ", ".join(self.selected_values)


class ModernAutocompleteEntry(ctk.CTkFrame):
    """Modern autocomplete entry widget with dropdown suggestions"""
    
    def __init__(self, parent, values, width=300, height=35, placeholder_text="", on_change_callback=None, **kwargs):
        super().__init__(parent, fg_color="transparent", **kwargs)
        
        self.values = values
        self.filtered_values = values.copy()
        self.on_change_callback = on_change_callback
        self.dropdown_open = False
        self.selected_index = -1
        
        # Create the entry widget
        self.entry = ModernEntry(
            self,
            width=width,
            height=height,
            placeholder_text=placeholder_text
        )
        self.entry.pack(fill="x")
        
        # Bind events
        self.entry.bind('<KeyRelease>', self._on_key_release)
        self.entry.bind('<FocusIn>', self._on_focus_in)
        self.entry.bind('<FocusOut>', self._on_focus_out)
        self.entry.bind('<Button-1>', self._on_click)
        self.entry.bind('<Up>', self._on_up_key)
        self.entry.bind('<Down>', self._on_down_key)
        self.entry.bind('<Return>', self._on_return_key)
        self.entry.bind('<Escape>', self._on_escape_key)
        
        # Create dropdown frame (initially hidden)
        self.dropdown_frame = None
        
    def _on_key_release(self, event):
        """Handle key release events for filtering"""
        if event.keysym in ['Up', 'Down', 'Return', 'Escape']:
            return
            
        current_text = self.entry.get().strip()
        
        if current_text:
            # Filter values based on current text
            self.filtered_values = [
                value for value in self.values 
                if value.lower().startswith(current_text.lower()) and value != "Select Client Company"
            ]
            

            
            # Always hide the dropdown first to refresh it
            self._hide_dropdown()
            
            if self.filtered_values:
                self._show_dropdown()
        else:
            self.filtered_values = []
            self._hide_dropdown()
            
        # Call the change callback
        if self.on_change_callback:
            self.on_change_callback(current_text)
    
    def _on_focus_in(self, event):
        """Handle focus in event"""
        current_text = self.entry.get().strip()
        if current_text and self.filtered_values:
            self._show_dropdown()
    
    def _on_focus_out(self, event):
        """Handle focus out event with delay to allow dropdown interaction"""
        self.after(150, self._delayed_focus_out)
    
    def _delayed_focus_out(self):
        """Delayed focus out to handle dropdown clicks"""
        if not self._is_dropdown_focused():
            self._hide_dropdown()
    
    def _is_dropdown_focused(self):
        """Check if focus is within dropdown area"""
        try:
            focused_widget = self.focus_get()
            if focused_widget and self.dropdown_frame:
                return str(focused_widget).startswith(str(self.dropdown_frame))
        except:
            pass
        return False
    
    def _on_click(self, event):
        """Handle entry click"""
        current_text = self.entry.get().strip()
        if current_text and self.filtered_values:
            self._show_dropdown()
    
    def _on_up_key(self, event):
        """Handle up arrow key"""
        if self.dropdown_open and self.filtered_values:
            self.selected_index = max(-1, self.selected_index - 1)
            self._update_dropdown_selection()
            return "break"
    
    def _on_down_key(self, event):
        """Handle down arrow key"""
        if self.dropdown_open and self.filtered_values:
            self.selected_index = min(len(self.filtered_values) - 1, self.selected_index + 1)
            self._update_dropdown_selection()
            return "break"
        elif not self.dropdown_open:
            current_text = self.entry.get().strip()
            if current_text and self.filtered_values:
                self._show_dropdown()
            return "break"
    
    def _on_return_key(self, event):
        """Handle return key"""
        if self.dropdown_open and self.selected_index >= 0:
            selected_value = self.filtered_values[self.selected_index]
            self.set_value(selected_value)
            self._hide_dropdown()
            return "break"
    
    def _on_escape_key(self, event):
        """Handle escape key"""
        self._hide_dropdown()
        return "break"
    
    def _show_dropdown(self):
        """Show the dropdown with filtered suggestions"""
        if self.dropdown_open or not self.filtered_values:
            return
            
        self.dropdown_open = True
        self.selected_index = -1
        
        # Get dimensions for dropdown
        entry_width = self.entry.winfo_width()
        dropdown_height = min(len(self.filtered_values) * 35, 260)
        
        # Create dropdown frame with fixed dimensions
        self.dropdown_frame = ctk.CTkFrame(
            self.winfo_toplevel(),
            fg_color="white",
            corner_radius=8,
            border_width=1,
            border_color="#E5E7EB",
            width=entry_width,
            height=dropdown_height
        )
        
        # Position dropdown below entry
        self._position_dropdown()
        
        # Add filtered options
        for i, value in enumerate(self.filtered_values[:8]):  # Limit to 8 items
            item_frame = ctk.CTkFrame(
                self.dropdown_frame,
                fg_color="transparent",
                corner_radius=4
            )
            item_frame.pack(fill="x", padx=5, pady=1)
            
            item_label = ctk.CTkLabel(
                item_frame,
                text=value,
                font=("SF Pro Display", 12),
                text_color="#1F2937",
                anchor="w"
            )
            item_label.pack(fill="x", padx=8, pady=6)
            
            # Bind click events
            item_frame.bind("<Button-1>", lambda e, v=value: self._select_value(v))
            item_label.bind("<Button-1>", lambda e, v=value: self._select_value(v))
            
            # Store reference for selection highlighting
            setattr(item_frame, '_item_index', i)
        
        # Bind click outside to close - use root window instead of bind_all
        self.winfo_toplevel().bind("<Button-1>", self._check_click_outside, add="+")
    
    def _position_dropdown(self):
        """Position the dropdown below the entry widget"""
        # Get entry position
        entry_x = self.entry.winfo_rootx()
        entry_y = self.entry.winfo_rooty() + self.entry.winfo_height()
        
        # Position dropdown (without width/height since they're set in constructor)
        self.dropdown_frame.place(
            x=entry_x - self.winfo_toplevel().winfo_rootx(),
            y=entry_y - self.winfo_toplevel().winfo_rooty()
        )
    
    def _update_dropdown_selection(self):
        """Update visual selection in dropdown"""
        if not self.dropdown_frame:
            return
            
        for i, child in enumerate(self.dropdown_frame.winfo_children()):
            if hasattr(child, '_item_index'):
                if child._item_index == self.selected_index:
                    child.configure(fg_color="#F3F4F6")
                else:
                    child.configure(fg_color="transparent")
    
    def _select_value(self, value):
        """Select a value from dropdown"""
        self.set_value(value)
        self._hide_dropdown()
    
    def _check_click_outside(self, event):
        """Check if click is outside dropdown"""
        if self.dropdown_frame and event.widget not in [self.dropdown_frame] + list(self.dropdown_frame.winfo_children()):
            # Check if click is within dropdown area
            dropdown_x = self.dropdown_frame.winfo_x()
            dropdown_y = self.dropdown_frame.winfo_y()
            dropdown_width = self.dropdown_frame.winfo_width()
            dropdown_height = self.dropdown_frame.winfo_height()
            
            click_x = event.x_root - self.winfo_toplevel().winfo_rootx()
            click_y = event.y_root - self.winfo_toplevel().winfo_rooty()
            
            if not (dropdown_x <= click_x <= dropdown_x + dropdown_width and 
                    dropdown_y <= click_y <= dropdown_y + dropdown_height):
                self._hide_dropdown()
    
    def _hide_dropdown(self):
        """Hide the dropdown"""
        if self.dropdown_frame:
            try:
                # Ensure all child widgets are destroyed first
                for child in self.dropdown_frame.winfo_children():
                    child.destroy()
                # Then destroy the frame itself
                self.dropdown_frame.destroy()
            except:
                pass
            self.dropdown_frame = None
        self.dropdown_open = False
        self.selected_index = -1
        
        try:
            self.winfo_toplevel().unbind("<Button-1>")
        except:
            pass
    
    def get(self):
        """Get current entry value"""
        return self.entry.get()
    
    def set_value(self, value):
        """Set entry value"""
        self.entry.delete(0, 'end')
        self.entry.insert(0, value)
        
        # Call the change callback
        if self.on_change_callback:
            self.on_change_callback(value)
    
    def clear(self):
        """Clear the entry"""
        self.entry.delete(0, 'end')
        self._hide_dropdown()
    
    def configure(self, **kwargs):
        """Configure the widget"""
        if 'values' in kwargs:
            self.values = kwargs.pop('values')
            self.filtered_values = self.values.copy()
        
        if kwargs:
            super().configure(**kwargs)


# Updated setup_form_fields method - just the team members part
def setup_form_fields_team_section_update(self, parent):
    # ... existing code for left column setup ...
    
    # Client Lead & Role immediately under Email
    left_row = self.create_compact_dual_entry_row(
        left_column,
        "Client Lead", "lead_entry",
        "Role",        "client_role_entry",
        left_row,
        width=149,
        fixed_width=True
    )

    # ADD TEAM MEMBERS DROPDOWN RIGHT HERE - below Client Lead
    ctk.CTkLabel(
        left_column,
        text="Team Members",
        font=("SF Pro Display", 12, "bold"),
        text_color=self.text_dark
    ).grid(row=left_row, column=0, sticky="w", pady=8)

    # Create the multi-select dropdown for team members
    self.team_dropdown = ModernMultiSelectDropdown(
        left_column,
        values=self.team_members,
        width=350,
        height=35
    )
    self.team_dropdown.grid(row=left_row, column=1, sticky="w", pady=8, padx=(10, 0))
    
    left_row += 1
    
    # ... rest of the existing code ...


# Updated run_generator method - team selection part
def run_generator_team_update(self):
    # ... existing code until team selection ...
    
    # Replace the team selection code with:
    selected_team_members = self.get_selected_team_members()
    fields["TeamMembers"] = selected_team_members
    
    # ... rest of the existing code ...

class ModernButton(ctk.CTkButton):
    """Enhanced button with smooth hover animations and modern styling"""
    def __init__(self, parent, **kwargs):
        # Set modern defaults
        kwargs.setdefault('corner_radius', 12)
        kwargs.setdefault('height', 45)
        kwargs.setdefault('font', ("SF Pro Display", 14, "bold"))
        
        super().__init__(parent, **kwargs)
        
        # Store original colors
        self.original_fg = self.cget("fg_color")
        self.original_hover = self.cget("hover_color")
        
        # Add shadow effect simulation
        self.configure(border_width=0)


class ModernEntry(ctk.CTkEntry):
    """Modern entry widget with focus animations"""
    def __init__(self, parent, **kwargs):
        kwargs.setdefault('corner_radius', 10)
        kwargs.setdefault('height', 40)
        kwargs.setdefault('font', ("SF Pro Display", 14))
        kwargs.setdefault('border_width', 2)
        kwargs.setdefault('border_color', "#E5E7EB")
        
        super().__init__(parent, **kwargs)
        
        self.default_border = "#E5E7EB"
        self.focus_border = "#E5E7EB"  # Changed from "#8C52FF" to match default - no color change on focus
        
        self.bind("<FocusIn>", self._on_focus_in)
        self.bind("<FocusOut>", self._on_focus_out)
    
    def _on_focus_in(self, event):
        self.configure(border_color=self.focus_border)
    
    def _on_focus_out(self, event):
        self.configure(border_color=self.default_border)


class ModernOptionMenu(ctk.CTkOptionMenu):
    """Modern option menu with enhanced styling"""
    def __init__(self, parent, **kwargs):
        kwargs.setdefault('corner_radius', 10)
        kwargs.setdefault('height', 40)
        kwargs.setdefault('font', ("SF Pro Display", 14))
        # Set grey colors as default instead of purple
        kwargs.setdefault('fg_color', "#F3F4F6")  # Light grey background
        kwargs.setdefault('button_color', "#E5E7EB")  # Grey button
        kwargs.setdefault('text_color', "#374151")  # Dark grey text
        kwargs.setdefault('button_hover_color', "#D1D5DB")  # Slightly darker grey on hover
        
        super().__init__(parent, **kwargs)

class TaskBlock:
    def __init__(self, version_titles, version_bodies, version_fmvs, is_optional=False):
        self.version_titles = version_titles
        self.version_bodies = version_bodies
        self.version_fmvs   = version_fmvs
        title = version_titles[0] if version_titles else ""
        body  = version_bodies[0] if version_bodies else ""
        self.selected_text = f"{title}\n\n{body}".strip()

        self.budget   = ""
        self.timeline = ""
        self.selected_version_index = 0
        self.is_optional = is_optional  # New optional flag


class ProposalApp:
    def __init__(self, root):
        self.root = root
        self.root.title("AI-Assisted Proposal Writer")
        self.root.geometry("1150x1000")
        self.root.minsize(900, 600)  # Set minimum window size for usability
        
        self.root.resizable(True, True)  # Allow both width and height resizing
        
        # Enable window state management for maximize/restore
        self.root.state('normal')  # Ensure window starts in normal state
        
        # Simple resize handling - removed complex optimization that was causing lag
        
        # Add keyboard shortcuts for save/load
        self.root.bind('<Control-s>', lambda e: self.save_project())
        self.root.bind('<Control-o>', lambda e: self.load_project())
        self.root.bind('<Control-S>', lambda e: self.save_project())  # Also handle Shift+Ctrl+S
        self.root.bind('<Control-O>', lambda e: self.load_project())  # Also handle Shift+Ctrl+O
        
        # Add auto-save on window close
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
        
        # Set modern theme
        ctk.set_appearance_mode("light")
        
        # Configure window with performance optimizations
        self.root.configure(fg_color="#F8FAFC")
        
        # Platform-specific optimizations for smoother performance
        self._apply_platform_optimizations()
        
    def _apply_platform_optimizations(self):
        """Apply platform-specific performance optimizations"""
        system_type = self.root.tk.call('tk', 'windowingsystem')
        
        if system_type == 'win32':
            try:
                # Windows-specific optimizations
                self.root.wm_attributes('-alpha', 0.99)  # Enable GPU acceleration
                self.root.after(100, lambda: self.root.wm_attributes('-alpha', 1.0))
                
                # Additional Windows optimizations
                try:
                    import ctypes
                    # Set process DPI awareness for crisp rendering
                    ctypes.windll.shcore.SetProcessDpiAwareness(2)
                except:
                    pass
                    
            except Exception as e:
                print(f"Windows optimization error: {e}")
                
        elif system_type == 'aqua':  # macOS
            try:
                # macOS-specific optimizations
                self.root.tk.call('::tk::unsupported::MacWindowStyle', 'style', self.root._w, 'document')
            except Exception as e:
                print(f"macOS optimization error: {e}")
                
        elif system_type == 'x11':  # Linux
            try:
                # Linux-specific optimizations
                self.root.wm_attributes('-type', 'normal')
            except Exception as e:
                print(f"Linux optimization error: {e}")

        # Initialize LLM providers
        # Auto-detect if built-in API keys are available
        has_openai_key = BUILT_IN_OPENAI_API_KEY != "YOUR_OPENAI_API_KEY_HERE"
        
        # Only GPT-5 is available
        default_model = "gpt-4o-mini"
        
        self.llm_model = ctk.StringVar(value=default_model)
        self.openai_api_key = ctk.StringVar(value=BUILT_IN_OPENAI_API_KEY if has_openai_key else "")
        
        # Initialize only GPT-5 model
        self.gpt5_llm = OpenAIAPIClient(model="gpt-4o-mini")
        
        # Set current LLM to GPT-5
        self._switch_to_model(default_model)

        # Database path
        self.db_path = DB_PATH
        if not os.path.exists(self.db_path):
            messagebox.showerror("Error", f"Database '{self.db_path}' not found.")
            self.root.destroy()
            return

        # Initialize with empty data - will load when proposal type is selected
        self.objectives_titles   = [[]]
        self.objectives_versions = [[]]
        self.task_blocks = []
        
        self.last_objective_version = 0  # Store the last selected objective version

        # Store current proposal type for reload detection
        self.current_proposal_type = ""
        
        # Quick search cache for database tasks
        self.quick_search_cache = None

        # Track if preview warning has been shown
        self.preview_warning_shown = False
        
        # AI Assistant token tracking (5 million token limit)
        self.ai_assistant_tokens_used = 0
        self.ai_assistant_token_limit = 5000000

        # Initialize with empty cached text - will be populated when proposal type is selected
        self.cached_task_text = "No proposal type selected yet."

        self.task_labels = ["Objective"] + [f"Task {i+1}" for i in range(len(self.task_blocks))]

        self.prev_selection_label = "Objective"

        self.team_members = [
            "Alexandra Guyenet", "Amanda Pan", "Amy Winnen", "Angelo R. Ramessar",
            "Chad K. Patel", "Claudia Roeder", "Cristina Masseria", "Dan Gratie", "Denise Garner",
            "Elizabeth Sirjani", "Emma K. Edwards", "Fadi Manuel", "Jaymin Patel", "Jen L. Kelly",
            "John Byrd", "Jill L. Cantelmo", "Kate Burslem", "Kateryna Horblyuk", "Kenneth W. K. Wu",
            "Lorie Mody", "Lynn Harker", "Martin Rost", "Ohene K. Asare", "Pamela M. Read",
            "Phoenix Riley", "Rachel Black", "Richard H Stanford", "Roberta Longo", "Ruslan V. Horblyuk",
            "Ruchik Patel", "Sarah Bandy", "Sissi V. Pham", "Susan L. Hogue", "Victoria Schliep",
            "Wei-Shi (Danny) Yeh", "Yamini Misra", "Clark Freifeld", "Genevieve Meier", "Catherine Chamoux"
        ]
       
        
        self.client_companies = [
            "Select Client Company",
            "Abbvie",
            "Alexion Pharmaceuticals",  
            "Astellas Pharma",
            "AstraZeneca",
            "Boehringer Ingelheim",            
            "Bristol Myers Squibb",
            "Chiesi",
            "Daiichi Sankyo",            
            "Denali",
            "Genentech",
            "Gilead Sciences",
            "GlaxoSmithKline",            
            "Ipsen",
            "Keros Therapeutic Inc.",
            "Kite",
            "Lantheus",
            "Merck & Co.",
            "Novartis",
            "Novo Nordisk",                                                                                                                                                                                 
            "Pfizer Inc.",
            "Sanofi",
            "Takeda Pharmaceutical",
        ]        

        # Multi-template companies configuration
        self.multi_template_companies = {
            "Abbvie": {
                "templates": [
                    {"file": "Abbvie.docx", "display": "AbbVie - Standard Template"},
                    {"file": "AbbvieT&M.docx", "display": "AbbVie - T&M Template"}
                ]
            },
            "Pfizer Inc.": {
                "templates": [
                    {"file": "Pfizer_General_Supply.docx", "display": "Pfizer - General Supply"},
                    {"file": "PfizerGPD.doc", "display": "Pfizer - GPD Template"}
                ]
            }
        }

        # Proposal type to database table mapping
        self.proposal_type_tables = {
            "Budget Impact Model (BIM)": "Budget Impact Model",
            "Cost Calculator": "Cost Calculator", 
            "IEGP": "IEGP",
            "PIE": "PIE",
            "Medical Writing": "Medical writing",
            "Advisory Board & Payer Research": "Ad Board and Payer Research",
            "Dossiers": "Dossiers",
            "Systematic Literature Review (SLR)": "Systematic Literature Review",
            "Targeted Literature Review (TLR)": "Targeted Literature Review"
        }

        # Modern color scheme
        self.primary_color = "#2563EB"
        self.secondary_color = "#585858"
        self.success_color = "#00B7AA"
        self.warning_color = "#2580F8"
        self.danger_color = "#EF4444"
        self.text_dark = "#1F2937"
        self.text_light = "#6B7280"
        self.background_light = "#F9FAFB"
        
        # Modern typography
        self.text_font = ("SF Pro Display", 14)
        self.title_font = ("SF Pro Display", 28, "bold")
        self.heading_font = ("SF Pro Display", 18, "bold")
        self.label_font = ("SF Pro Display", 13, "bold")

        self.version_var = ctk.StringVar(value="0")
        
        # Initialize UI in background after a delay
        self.root.after(50, self._initialize_ui_deferred)

    def _get_resource_path(self, relative_path):
        """Get absolute path to resource, works for dev and for PyInstaller bundle"""
        try:
            # PyInstaller creates a temp folder and stores path in _MEIPASS
            base_path = sys._MEIPASS
        except AttributeError:
            # Running in development mode
            base_path = os.path.abspath(".")
        return os.path.join(base_path, relative_path)

    def _switch_to_model(self, model_name):
        """Switch to the specified model"""
        # Only GPT-5 is available
        self.llm = self.gpt5_llm
        self.llm_model.set("gpt-4o-mini")

    def _switch_llm_provider(self, provider=None):
        """Switch to gpt-4o-mini (only available provider)"""
        # Only GPT-5 is available - no switching needed
        return



    def _invoke_llm_safely(self, prompt):
        """Safely invoke the current LLM with error handling"""
        try:
            return self.llm.invoke(prompt)
        except Exception as e:
            raise Exception(f"gpt-4o-mini error: {str(e)}")

    def get_selected_team_members(self):
        """Get the currently selected team members as a comma-separated string"""
        if hasattr(self, 'team_dropdown'):
            return self.team_dropdown.get_selected_as_string()
        else:
            return ""

    def _build_cached_text_from_table(self, table_name):
        """Build cached text from specific proposal type table for AI generation"""
        conn = sqlite3.connect(self.db_path)
        cur = conn.cursor()
        
        try:
            # Check if table exists
            cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name=?", (table_name,))
            if not cur.fetchone():
                conn.close()
                return "No data available for this proposal type."
            
            parts = []
            
            # Add objectives section
            parts.append("<<OBJ_START>>")
            cur.execute(f"SELECT header, body FROM [{table_name}] WHERE type = 'objective' ORDER BY version")
            obj_rows = cur.fetchall()
            for header, body in obj_rows:
                parts.extend([header, body, "<<VERSION>>"])
            parts.append("<<OBJ_END>>")
            
            # Add tasks section
            cur.execute(f"SELECT DISTINCT task_number FROM [{table_name}] WHERE type = 'task' ORDER BY task_number")
            task_numbers = [row[0] for row in cur.fetchall()]
            
            for task_num in task_numbers:
                parts.append("<<TASK_START>>")
                cur.execute(f"""
                    SELECT header, body, fmv FROM [{table_name}]
                    WHERE type = 'task' AND task_number = ? 
                    ORDER BY version
                """, (task_num,))
                task_versions = cur.fetchall()
                
                for header, body, fmv in task_versions:
                    parts.extend([header, body, f"<<FMV>>{fmv or ''}<<FMV>>", "<<VERSION>>"])
                parts.append("<<TASK_END>>")
            
            conn.close()
            return "\n".join(parts)
            
        except Exception as e:
            conn.close()
            return f"Error loading data from {table_name}: {str(e)}"

    def _initialize_ui_deferred(self):
        """Initialize UI components in a deferred manner for better performance"""
        try:
            self.setup_ui()
            self._initialization_complete = True
            
            # Restore normal cursor
            self.root.configure(cursor="")
            
        except Exception as e:
            print(f"Error during UI initialization: {e}")
            self.root.configure(cursor="")



    def setup_ui(self):
        # Main container with rounded corners for modern look and performance optimization
        main_container = ctk.CTkScrollableFrame(
            self.root, 
            fg_color="#F7FAFF",
        )
        main_container.pack(fill="both", expand=True, padx=15, pady=15)
        
        # Store reference for performance optimizations
        self.main_scrollable = main_container
        
        # Configure the root window grid to ensure proper resizing
        self.root.grid_rowconfigure(0, weight=1)
        self.root.grid_columnconfigure(0, weight=1)

        # Header section
        header_frame = ModernCard(
            main_container,
            fg_color="#FFFFFF",
            corner_radius=20
        )
        header_frame.pack(fill="x", padx=20, pady=(20, 10))

        self.setup_header(header_frame)

        # Main content area
        content_frame = ModernCard(
            main_container,
            fg_color="#FFFFFF",
            corner_radius=20
        )
        content_frame.pack(fill="both", expand=True, padx=20, pady=10)

        self.setup_main_content(content_frame)

        # Action buttons section
        actions_frame = ModernCard(
            main_container,
            fg_color="#FFFFFF",
            corner_radius=20
        )
        actions_frame.pack(fill="x", padx=20, pady=(10, 20))

        self.setup_actions(actions_frame)

        # Bind events AFTER all UI components are created
        self.proposal_type_var.trace_add("write", self._on_proposal_type_change)
        
        # Only add trace for task_var if it exists
        if hasattr(self, 'task_var'):
            self.task_var.trace_add("write", self.update_versions)
        
        # Only add trace for version_var if it exists  
        if hasattr(self, 'version_var'):
            self.version_var.trace_add("write", self.update_fmv)

        # Call update_versions only if task_var exists
        if hasattr(self, 'task_var'):
            self.update_versions()    

    def setup_header(self, parent):
        header_content = ctk.CTkFrame(parent, fg_color="transparent", height=90)
        header_content.pack(fill="x", padx=30, pady=(15, 20))  # Back to original padding
        header_content.pack_propagate(False)  # Prevent expansion

        # Title positioned FIRST - before logo to avoid layout interference
        center_frame = ctk.CTkFrame(header_content, fg_color="transparent")
        center_frame.place(relx=0.49, rely=0.6, anchor="center")  # True center

        # Main title
        title_label = ctk.CTkLabel(
            center_frame,
            text="AI-Assisted Proposal Writer",
            font=("SF Pro Display", 24, "bold"),
            text_color=self.text_dark
        )
        title_label.pack()

        # Subheading
        subtitle_label = ctk.CTkLabel(
            center_frame,
            text="Create professional proposals with AI assistance",
            font=("SF Pro Display", 13),
            text_color=self.text_light
        )
        subtitle_label.pack(pady=(5, 0))

        # Logo positioned relative to PARENT (not header_content) - can overlay bounds!
        logo_frame = ctk.CTkFrame(parent, fg_color="transparent")
        logo_frame.place(x=12, y=3)  # Position relative to parent - can go anywhere!
        
        logo_path = AESARA_LOGO
        if os.path.exists(logo_path):
            pil_img = Image.open(logo_path)
            orig_w, orig_h = pil_img.size
            max_w, max_h = 120, 45  # Bigger logo
            scale = min(max_w / orig_w, max_h / orig_h)
            new_w = int(orig_w * scale)
            new_h = int(orig_h * scale)
            logo_img = ctk.CTkImage(light_image=pil_img, size=(new_w, new_h))
            
            logo_label = ctk.CTkLabel(logo_frame, image=logo_img, text="")
            logo_label.pack()

    def setup_main_content(self, parent):
        content_grid = ctk.CTkFrame(parent, fg_color="transparent")
        content_grid.pack(fill="both", expand=True, padx=30, pady=30)

        # Enhanced grid configuration for responsive layout and smooth resizing
        content_grid.columnconfigure(0, weight=1, minsize=400)  # Left column with minimum width
        content_grid.columnconfigure(1, weight=1, minsize=400)  # Right column with minimum width
        content_grid.rowconfigure(0, weight=1)  # Allow vertical expansion
        
        # Store reference for optimization methods
        self.main_content_grid = content_grid

        self.setup_form_fields(content_grid)

    def create_connected_header_line(self, parent, row):
        """Create a connected purple line that spans the full width with section titles below"""
        header_frame = ctk.CTkFrame(parent, fg_color="transparent", height=50)
        header_frame.grid(row=row, column=0, columnspan=2, sticky="ew", pady=(20, 10))
        header_frame.grid_propagate(False)

        # Single continuous purple line that spans the full width
        accent_line = ctk.CTkFrame(header_frame, fg_color=self.primary_color, height=2, corner_radius=1)
        accent_line.pack(fill="x", side="top")

        # Container for the two section titles positioned below the line
        titles_container = ctk.CTkFrame(header_frame, fg_color="transparent")
        titles_container.pack(fill="x", pady=(8, 0))

        # Configure grid with responsive column weights
        titles_container.grid_columnconfigure(0, weight=1, minsize=300)  # Left column minimum width
        titles_container.grid_columnconfigure(1, weight=1, minsize=300)  # Right column minimum width

        # Left title - Task Management
        left_label = ctk.CTkLabel(
            titles_container,
            text="Task Management",
            font=("SF Pro Display", 16, "bold"),
            text_color=self.text_dark
        )
        left_label.grid(row=0, column=0, sticky="w", padx=(0, 0))

        # Right title - Budget For Each Section
        right_label = ctk.CTkLabel(
            titles_container,
            text="Budget Per Task",
            font=("SF Pro Display", 16, "bold"),
            text_color=self.text_dark
        )
        right_label.grid(row=0, column=1, sticky="w", padx=(1, 0))  # 50% + 30px from left edge, 15px from top


    def create_section_header_no_line(self, parent, title, row):
        """Create a section header without the purple accent line"""
        header_frame = ctk.CTkFrame(parent, fg_color="transparent", height=50)
        header_frame.grid(row=row, column=0, columnspan=3, sticky="ew", pady=(30, 15))
        header_frame.grid_propagate(False)

        # Title only (no accent line)
        ctk.CTkLabel(
            header_frame,
            text=title,
            font=self.heading_font,
            text_color=self.text_dark
        ).pack(side="left", pady=(10, 0))
        
        
    def create_task_management_content_only(self, parent, row):
        """Create task management controls without header"""
        # Configure parent columns to match the Client Information layout
        parent.columnconfigure(0, weight=0)
        parent.columnconfigure(1, weight=1)
        
        ctk.CTkLabel(
            parent,
            text="Select Section",
            font=("SF Pro Display", 12, "bold"),
            text_color=self.text_dark
        ).grid(row=row, column=0, sticky="w", pady=8)

        # Task selector - REMOVE color overrides to use grey defaults
        self.task_var = ctk.StringVar(value=self.task_labels[0])
        self.task_menu = ModernOptionMenu(
            parent,
            variable=self.task_var,
            values=self.task_labels,
            height=35
        )
        self.task_menu.grid(row=row, column=1, sticky="ew", pady=8, padx=(20, 0))

        # Task action buttons
        button_frame = ctk.CTkFrame(parent, fg_color="transparent")
        button_frame.grid(row=row+1, column=0, columnspan=2, sticky="ew", pady=10)

        self.add_task_btn = ModernButton(
            button_frame,
            text="➕ Add Task",
            command=self.add_task,
            width=80,
            height=35,
            fg_color=self.success_color,
            hover_color="#A7FBE1",
            text_color="white"
        )
        self.add_task_btn.pack(side="left", padx=(0, 7))

        self.remove_task_btn = ModernButton(
            button_frame,
            text="🗑 Remove Task",
            command=self.remove_task,
            width=150,
            height=35,
            fg_color=self.danger_color,
            hover_color="#FFB4B4",
            text_color="white"
        )
        self.remove_task_btn.configure(width=90)
        self.remove_task_btn.pack(side="left", padx=7)
        button_container = ctk.CTkFrame(button_frame, fg_color="transparent", width=300)
        button_container.pack(side="left", padx=7)
        button_container.pack_propagate(False)  # Prevent shrinking

    def create_budget_timeline_content_only(self, parent, row):
        """Create budget and timeline controls without header"""
        # Configure parent columns to match top sections
        parent.columnconfigure(0, weight=0)
        parent.columnconfigure(1, weight=1)
        
        # Budget
        ctk.CTkLabel(
            parent,
            text="Budget (US$)",
            font=("SF Pro Display", 12, "bold"),
            text_color=self.text_dark
        ).grid(row=row, column=0, sticky="w", pady=8)

        self.budget_entry = ModernEntry(parent, width=300, height=35)
        self.budget_entry.grid(row=row, column=1, sticky="ew", pady=8, padx=(23, 0))
        self.budget_entry.insert(0, "$")
        self.budget_entry.bind("<KeyRelease>", self._on_budget_keyrelease)
        
        # Initially disable with greyed appearance
        self.budget_entry.configure(
            state="disabled",
            fg_color="#F3F4F6",  # Light grey background
            text_color="#9CA3AF",  # Grey text
            border_color="#D1D5DB"  # Grey border
        )

        # Timeline
        ctk.CTkLabel(
            parent,
            text="Timeline (weeks)",
            font=("SF Pro Display", 12, "bold"),
            text_color=self.text_dark
        ).grid(row=row+1, column=0, sticky="w", pady=8)

        self.timeline_entry = ModernEntry(parent, width=300, height=35)
        self.timeline_entry.grid(row=row+1, column=1, sticky="ew", pady=8, padx=(23, 0))
 
        
        # Initially disable with greyed appearance
        self.timeline_entry.configure(
            state="disabled",
            fg_color="#F3F4F6",  # Light grey background
            text_color="#9CA3AF",  # Grey text
            border_color="#D1D5DB"  # Grey border
        )
        self.timeline_entry.bind("<KeyRelease>", self._on_timeline_change)
        
        # Optional Task checkbox
        ctk.CTkLabel(
            parent,
            text="Optional Task",
            font=("SF Pro Display", 12, "bold"),
            text_color=self.text_dark
        ).grid(row=row+2, column=0, sticky="w", pady=8)

        self.optional_var = ctk.BooleanVar()
        self.optional_checkbox = ctk.CTkCheckBox(
            parent,
            text="This task is optional (excluded from main budget)",
            variable=self.optional_var,
            command=self._on_optional_change,
            font=("SF Pro Display", 11),
            text_color=self.text_dark
        )
        self.optional_checkbox.grid(row=row+2, column=1, sticky="w", pady=8, padx=(23, 0))
        
        # Initially disable with greyed appearance
        self.optional_checkbox.configure(state="disabled")
        
        # FMV and Total Budget on the same row - each taking half
        fmv_total_frame = ctk.CTkFrame(parent, fg_color="transparent")
        fmv_total_frame.grid(row=row+3, column=0, columnspan=2, sticky="ew", pady=8)
        
        # Configure the frame to have two equal columns
        fmv_total_frame.columnconfigure(0, weight=1)
        fmv_total_frame.columnconfigure(1, weight=1)

        # FMV Label (left half)
        self.fmv_label = ctk.CTkLabel(
            fmv_total_frame,
            text="FMV: N/A",
            font=("SF Pro Display", 12, "bold"),
            text_color=self.success_color,
            fg_color="#ECFDF5",
            corner_radius=8
        )
        self.fmv_label.grid(row=0, column=0, sticky="ew", padx=(0, 5))

        # Total budget display (right half)
        self.total_label = ctk.CTkLabel(
            fmv_total_frame,
            text="Total Budget: $0",
            font=("SF Pro Display", 12, "bold"),
            text_color=self.primary_color,
            fg_color="#F3F4F6",
            corner_radius=8
        )
        self.total_label.grid(row=0, column=1, sticky="ew", padx=(5, 0))
        
        # Optional Budget display (new row)
        optional_budget_frame = ctk.CTkFrame(parent, fg_color="transparent")
        optional_budget_frame.grid(row=row+4, column=0, columnspan=2, sticky="ew", pady=(0, 8))
        
        self.optional_total_label = ctk.CTkLabel(
            optional_budget_frame,
            text="Optional Budget: $0",
            font=("SF Pro Display", 11, "bold"),
            text_color="#6B7280",  # Grey color to distinguish from main budget
            fg_color="#F9FAFB",
            corner_radius=8
        )
        self.optional_total_label.pack(fill="x")
        
        
    def setup_form_fields(self, parent):
        current_row = 0

        # Create two-column layout for form sections
        left_column = ctk.CTkFrame(parent, fg_color="transparent")
        left_column.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        
        right_column = ctk.CTkFrame(parent, fg_color="transparent")
        right_column.grid(row=0, column=1, sticky="nsew", padx=(10, 0))

        # Configure column weights for responsive layout
        parent.columnconfigure(0, weight=1)
        parent.columnconfigure(1, weight=1)
        parent.rowconfigure(0, weight=1)
        
        # Configure internal column weights for each section
        left_column.columnconfigure(1, weight=1)
        right_column.columnconfigure(1, weight=1)

        # LEFT COLUMN - Client Information
        left_row = 0
        self.create_compact_section_header(left_column, "Project Information", left_row)
        left_row += 1

        # Client Company label
        ctk.CTkLabel(
            left_column,
            text="Client Company",
            font=("SF Pro Display", 12, "bold"),
            text_color=self.text_dark
        ).grid(row=left_row, column=0, sticky="w", pady=8)

        # Create container frame for client company field and checkbox
        client_company_container = ctk.CTkFrame(left_column, fg_color="transparent")
        client_company_container.grid(row=left_row, column=1, sticky="ew", pady=8, padx=(10, 0))
        client_company_container.grid_columnconfigure(0, weight=1)

        # Create dropdown for Client Company (expandable width)
        self.client_company_var = ctk.StringVar(value="Select Client Company")
        self.client_company_entry = ModernOptionMenu(
            client_company_container,
            values=self.client_companies,
            variable=self.client_company_var,
            command=self._on_client_company_change
            # Remove fixed width to allow expansion
        )
        self.client_company_entry.grid(row=0, column=0, sticky="ew", padx=(0, 10))

        # Create text entry for new companies (initially hidden)
        self.client_company_text_entry = ModernEntry(
            client_company_container,
            placeholder_text="Enter new company name..."
            # Remove fixed width to allow expansion
        )
        # Don't grid it initially - it will be shown/hidden by checkbox

        # Create modern "New Company" toggle button
        self.new_company_var = ctk.BooleanVar(value=False)
        self.new_company_toggle = ModernButton(
            client_company_container,
            text="➕ New Company",
            command=self._toggle_client_company_mode,
            width=120,
            height=32,
            font=("SF Pro Display", 11, "italic"),
            fg_color="#F7F7F7",  # Light gray like Quick Paste button
            hover_color="#E8E8E8",
            text_color="grey",  # Grey text like Quick Paste button
            corner_radius=8
        )
        self.new_company_toggle.grid(row=0, column=1, sticky="w", padx=(10, 0))
        
        # Initialize button to correct state
        self._update_new_company_button_state()
        left_row += 1

        left_row = self.create_compact_form_row(
            left_column, "Indication", "indication_entry", left_row, required=True, width=350, fixed_width=False
        )
        left_row = self.create_compact_form_row(
            left_column, "Treatment Name", "treatment_entry", left_row, required=True, width=350, fixed_width=False
        )

        # Client Lead & Role fields first
        left_row = self.create_compact_dual_entry_row(
            left_column,
            "Client Lead", "lead_entry",
            "Role",        "client_role_entry",
            left_row,
            width=149,
            fixed_width=False
        )
        
        # Client Email with Phone button next to it - using a custom layout
        ctk.CTkLabel(
            left_column,
            text="Client Email",
            font=("SF Pro Display", 12, "bold"),
            text_color=self.text_dark
        ).grid(row=left_row, column=0, sticky="w", pady=8)
        
        # Create a container frame for email field and button
        email_container = ctk.CTkFrame(left_column, fg_color="transparent")
        email_container.grid(row=left_row, column=1, sticky="ew", pady=8, padx=(10, 0))
        
        # Configure email container for responsive layout
        email_container.columnconfigure(0, weight=1)  # Email field can expand
        
        # Email entry field - responsive
        self.client_email_entry = ModernEntry(email_container, height=35)
        self.client_email_entry.grid(row=0, column=0, sticky="ew", padx=(0, 10))
        
        # Add Phone button immediately after the email field
        self.client_phone_btn = ModernButton(
            email_container,
            text="Add Client Contact #",
            command=self._show_phone_dialog,
            width=180,
            height=34,
            fg_color="#EBEBEB",
            hover_color="#F7FFFD",
            text_color="black"
        )
        # Grid button after email field
        self.client_phone_btn.grid(row=0, column=1, sticky="e")
        
        # Create a hidden entry to store the phone number
        self.client_phone_entry = ctk.CTkEntry(left_column)
        self.client_phone_entry.grid_remove()  # Hide the entry
        
        left_row += 1

        # Team Members dropdown - right below Client Email
        ctk.CTkLabel(
            left_column,
            text="Team Members",
            font=("SF Pro Display", 12, "bold"),
            text_color=self.text_dark
        ).grid(row=left_row, column=0, sticky="w", pady=8)

        # Create the multi-select dropdown for team members
        self.team_dropdown = ModernMultiSelectDropdown(
            left_column,
            values=self.team_members,
            width=None,  # Allow responsive width
            height=35
        )
        self.team_dropdown.grid(row=left_row, column=1, sticky="ew", pady=8, padx=(10, 0))

        left_row += 1

        # RIGHT COLUMN - Proposal Details (unchanged)
        right_row = 0
        
        
        self.create_compact_section_header(right_column, "Proposal Details", right_row)
        
        # Create custom button with rectangular top and curved bottom
        quick_paste_btn = ModernButton(
            right_column,
            text="",
            command=self._show_quick_paste_dialog,
            width=200,
            height=28,
            fg_color="#F7F7F7",
            hover_color="#F7F7F7",
            text_color="grey",
            font=("SF Pro Display", 11, "italic"),
            corner_radius=8
        )
        
        # Create overlay frame to make top half rectangular
        top_overlay = ctk.CTkFrame(
            quick_paste_btn,
            width=200,
            height=14,
            fg_color="#F7F7F7",
                        corner_radius=0
        )
        # Define functions for cursor change indicator
        def show_clickable_state(e):
            # Change cursor to pointer
            e.widget.configure(cursor="hand2")
        
        def hide_clickable_state(e):
            # Reset cursor
            e.widget.configure(cursor="")
        top_overlay.place(x=0, y=0)
        # Make overlay clickable too
        top_overlay.bind("<Button-1>", lambda e: self._show_quick_paste_dialog())
        top_overlay.bind("<Enter>", show_clickable_state)
        top_overlay.bind("<Leave>", hide_clickable_state)
        # Add text label on top of overlay to ensure visibility
        text_label = ctk.CTkLabel(
            quick_paste_btn,

            text="Quick Paste from Proposal Bot",
            font=("SF Pro Display", 11, "italic"),
            text_color="grey",
            fg_color="transparent"
        )
        text_label.place(relx=0.5, rely=0.5, anchor="center")
        # Make text label clickable too
        text_label.bind("<Button-1>", lambda e: self._show_quick_paste_dialog())
        text_label.bind("<Enter>", show_clickable_state)
        text_label.bind("<Leave>", hide_clickable_state)
        # Use place() to position without affecting grid layout
        quick_paste_btn.place(relx=1.0, y=22, anchor="ne")
        quick_paste_btn.bind("<Enter>", show_clickable_state)
        quick_paste_btn.bind("<Leave>", hide_clickable_state)
        quick_paste_btn.tkraise()
        right_row += 1
        

        right_row = self.create_compact_form_row(
            right_column, "Proposal Title", "title_entry", right_row, required=True, width=300, fixed_width=False
        )

        # Proposal Writer
        right_row = self.create_compact_dropdown_row(
            right_column, "Proposal Writer", "writer_var", right_row,
            values=[
                "Select Proposal Writer",
                "Jaymin Patel, PharmD",
                "Fadi Manuel, PharmD"
            ], width=300, fixed_width=False
        )

        # Proposal Type
        right_row = self.create_compact_dropdown_row(
            right_column, "Proposal Type", "proposal_type_var", right_row,
            values=[
                "Select Proposal Type",
                "Budget Impact Model (BIM)",
                "Cost Calculator",
                "IEGP",
                "PIE",
                "Medical Writing",
                "Advisory Board & Payer Research",
                "Dossiers",
                "Systematic Literature Review (SLR)",
                "Targeted Literature Review (TLR)"
            ], width=300, fixed_width=False
        )

        # Proposal Number and Date in same row
        right_row = self.create_compact_dual_entry_row(
            right_column,
            "Proposal #", "number_entry",
            "Date",       "date_entry",
            right_row,
            width=140,
            fixed_width=False
        )
            
        right_row = self.create_compact_dropdown_row(
            right_column,
            "Proposal Template",
            "template_var",
            right_row,
            values=[
                "Select Template",
                "AESARA Proposal Template",
                "Client Proposal Template",
            ],
            required=True,
            width=300,
            fixed_width=False
        )
        
        # NEW: Add Project Dates section (initially hidden)
        self.project_dates_frame = ctk.CTkFrame(right_column, fg_color="transparent")
        self.project_dates_frame.grid(row=right_row, column=0, columnspan=2, sticky="ew", pady=(10, 0))
        self.project_dates_frame.grid_remove()  # Initially hidden
        
        # NEW: Add Project Dates in one row (always visible but initially disabled)
        right_row = self.create_compact_dual_entry_row(
            right_column,
            "Project Start Date", "project_start_entry",
            "End Date",             "project_end_entry",
            right_row,
            width=140,
            fixed_width=False
        )

        # Set default dates and initial disabled state with visual feedback
        self.project_start_entry.insert(0, date.today().strftime("%m-%d-%Y"))
        end_date = date.today().replace(month=date.today().month + 3) if date.today().month <= 9 else date.today().replace(year=date.today().year + 1, month=date.today().month - 9)
        self.project_end_entry.insert(0, end_date.strftime("%m-%d-%Y"))

        # Initially disable the fields with greyed out appearance
        self.project_start_entry.configure(
            state="disabled",
            fg_color="#E6E6E8",  # Light grey background
            text_color="#9CA3AF",  # Grey text
            border_color="#D1D5DB"  # Grey border
        )
        self.project_end_entry.configure(
            state="disabled",
            fg_color="#E6E6E8",  # Light grey background
            text_color="#9CA3AF",  # Grey text
            border_color="#D1D5DB"  # Grey border
        )

        # Add trace to template variable to enable/disable project dates
        self.template_var.trace_add("write", self._on_template_change)

        self.template_var.trace_add("write", self._on_template_change)
        
        # TASK MANAGEMENT AND BUDGET SECTIONS WITH SEPARATE HEADERS - ROW 1
        current_row = 1

        # Create two-column layout for Task Management and Budget - same width as top sections
        task_budget_left = ctk.CTkFrame(parent, fg_color="transparent")
        task_budget_left.grid(row=current_row, column=0, sticky="nsew", padx=(0, 10))

        task_budget_right = ctk.CTkFrame(parent, fg_color="transparent")
        task_budget_right.grid(row=current_row, column=1, sticky="nsew", padx=(10, 0))

        # LEFT HALF - Task Management with its own header
        self.create_compact_section_header(task_budget_left, "Task Management", 0)
        self.create_task_management_content_only_no_modify(task_budget_left, 1)

        # RIGHT HALF - Budget Per Task with its own header
        self.create_compact_section_header(task_budget_right, "Budget Per Task", 0)
        self.create_budget_timeline_content_only(task_budget_right, 1)

        # SUGGESTED TEMPLATES SECTION - FULL WIDTH
        current_row += 1
        
        # Templates header above the list - spans full width
        version_row = current_row
        self.version_label = ctk.CTkLabel(
            parent,
            text="Suggested Templates",
            font=("SF Pro Display", 15, "bold"),
            text_color=self.text_dark
        )
        self.version_label.grid(
            row=version_row, column=0, columnspan=2, sticky="w", pady=(20, 5)
        )

        # Templates scroll-frame sits below it - spans full width
        self.version_frame = ctk.CTkScrollableFrame(
            parent, fg_color="#F8FAFC", corner_radius=10, height=100  # Reduced height for more compact layout
        )
        self.version_frame.grid(
            row=version_row + 1, column=0, columnspan=2, sticky="ew", pady=(0, 5)  # Reduced bottom padding
        )

        # MODIFY BUTTON AND SEARCH BAR SECTION - Below Suggested Templates
        modify_row = version_row + 2  # Position right after the version frame
        self.modify_frame = ctk.CTkFrame(parent, fg_color="transparent")
        self.modify_frame.grid(row=modify_row, column=0, columnspan=2, sticky="ew", pady=(0, 5))  # Reduced bottom padding

        # Create a container frame for the entire section
        main_container = ctk.CTkFrame(self.modify_frame, fg_color="transparent")
        main_container.pack(fill="x", expand=True)

        # Top row: Modify button
        button_row = ctk.CTkFrame(main_container, fg_color="transparent")
        button_row.pack(fill="x", pady=(15, 20))  # Minimal top padding, consistent spacing

        self.preview_task_btn = ModernButton(
            button_row,
            text="Preview/Edit Selected Template",
            command=self.preview_section,
            width=200,
            height=40,
            fg_color="#020071",
            hover_color="#DDDEF8",
            text_color="white"
        )
        self.preview_task_btn.pack(side="left")

        # Bottom row: Search bar
        search_row = ctk.CTkFrame(main_container, fg_color="#F8FAFC", corner_radius=10)
        search_row.pack(fill="x", pady=(4, 2))  # Reduced bottom padding

        # Search bar content
        search_content = ctk.CTkFrame(search_row, fg_color="transparent")
        search_content.pack(fill="x", padx=15, pady=8)  # Reduced vertical padding

        # Search label
        search_label = ctk.CTkLabel(
            search_content,
            text="🔍 Quick Search:",
            font=("SF Pro Display", 12, "bold"),
            text_color=self.text_dark
        )
        search_label.pack(side="left", padx=(0, 10))

        # Search entry
        self.quick_search_entry = ModernEntry(
            search_content,
            width=300,
            height=35,
            placeholder_text="Type to search task directory..."
        )
        self.quick_search_entry.pack(side="left", padx=(0, 10))

        # Search button
        search_button = ModernButton(
            search_content,
            text="🔍 Search",
            text_color="#7A7A7A",
            width=80,
            height=35,
            fg_color="#E4EDF9",
            hover_color="#F3F9FF",
            command=self._perform_quick_search
        )
        search_button.pack(side="left", padx=(0, 10))

        # Search mode selector (compact)
        mode_frame = ctk.CTkFrame(search_content, fg_color="transparent")
        mode_frame.pack(side="left", padx=(0, 10))

        ctk.CTkLabel(
            mode_frame,
            text="Mode:",
            font=("SF Pro Display", 10),
            text_color=self.text_light
        ).pack(side="left", padx=(0, 5))

        self.search_mode_var = ctk.StringVar(value="AND")
        mode_selector = ctk.CTkSegmentedButton(
            mode_frame,
            values=["AND", "OR"],
            variable=self.search_mode_var,
            width=80,
            height=25,
            selected_color="#1E3B5C"
        )
        mode_selector.pack(side="left")

        # Results dropdown area (initially hidden)
        self.search_results_frame = ctk.CTkFrame(main_container, fg_color="white", corner_radius=10)
        # Don't pack initially - will be shown when there are results

        # Bind search events
        self.quick_search_entry.bind("<Return>", self._on_search_enter)
        # Remove KeyRelease binding - search only triggers on button click or Enter key

        # Initially hide all template-related sections
        self.version_label.grid_remove()
        self.version_frame.grid_remove()
        self.modify_frame.grid_remove()

        # Bind events AFTER all UI components are created
        self.proposal_type_var.trace_add("write", self._on_proposal_type_change)
        
        # Only add trace for task_var if it exists
        if hasattr(self, 'task_var'):
            self.task_var.trace_add("write", self.update_versions)
        
        # Only add trace for version_var if it exists  
        if hasattr(self, 'version_var'):
            self.version_var.trace_add("write", self.update_fmv)

        # Call update_versions only if task_var exists
        if hasattr(self, 'task_var'):
            self.update_versions()

    def _on_client_company_change(self, client_name):
        """Handle client company changes and auto-set template"""
        if not client_name or client_name.strip() == "":
            return
            
        # Check if the client name is in our predefined list (excluding "Select Client Company")
        predefined_clients = [client for client in self.client_companies if client != "Select Client Company"]
        
        if client_name not in predefined_clients:
            # This is a new/custom client - automatically set template to AESARA
            if hasattr(self, 'template_var'):
                self.template_var.set("AESARA Proposal Template")
        # If it's a predefined client, leave template selection to user

    def _update_new_company_button_state(self):
        """Update the visual state of the new company toggle button"""
        is_new_company = self.new_company_var.get()
        
        if is_new_company:
            # Active state - same styling as Quick Paste button with checkmark
            self.new_company_toggle.configure(
                text="✅ New Company",
                fg_color="#F7F7F7",  # Light gray like Quick Paste button
            hover_color="#E8E8E8",
                text_color="grey"  # Grey text like Quick Paste button
            )
        else:
            # Inactive state - same styling as Quick Paste button with plus icon
            self.new_company_toggle.configure(
                text="➕ New Company",
                fg_color="#F7F7F7",  # Light gray like Quick Paste button
            hover_color="#E8E8E8",
                text_color="grey"  # Grey text like Quick Paste button
            )
    def _toggle_client_company_mode(self):
        """Toggle between dropdown and text entry for client company"""
        # Manually toggle the boolean variable since we're using a button now
        current_state = self.new_company_var.get()
        self.new_company_var.set(not current_state)
        is_new_company = self.new_company_var.get()
        
        # Update button appearance based on state
        self._update_new_company_button_state()
        
        if is_new_company:
            # Hide dropdown, show text entry
            self.client_company_entry.grid_remove()
            self.client_company_text_entry.grid(row=0, column=0, sticky="ew", padx=(0, 10))
            # Clear any previous selection and focus on text entry
            self.client_company_text_entry.focus()
            
            # Automatically set template to AESARA Proposal Template
            if hasattr(self, 'template_var'):
                self.template_var.set("AESARA Proposal Template")
            
            # Update template dropdown to exclude Client Proposal Template
            if hasattr(self, 'template_dropdown'):
                self.template_dropdown.configure(values=[
                    "Select Template",
                    "AESARA Proposal Template"
                ])
        else:
            # Hide text entry, show dropdown
            self.client_company_text_entry.grid_remove()
            self.client_company_entry.grid(row=0, column=0, sticky="ew", padx=(0, 10))
            # Reset to default dropdown value
            self.client_company_var.set("Select Client Company")
            
            # Restore full template dropdown options
            if hasattr(self, 'template_dropdown'):
                self.template_dropdown.configure(values=[
                    "Select Template",
                    "AESARA Proposal Template",
                    "Client Proposal Template"
                ])

    def _get_client_company_value(self):
        """Get the current client company value from either dropdown or text entry"""
        if hasattr(self, 'new_company_var') and self.new_company_var.get():
            # New company mode - get from text entry
            return self.client_company_text_entry.get().strip() if hasattr(self, 'client_company_text_entry') else ""
        else:
            # Dropdown mode - get from dropdown
            return self.client_company_var.get().strip() if hasattr(self, 'client_company_var') else ""
    
    def _on_template_change(self, *args):
        """Enable/disable project date fields based on template selection with visual feedback"""
        template_selection = self.template_var.get()
        
        # Prevent Client Proposal Template selection when New Company is checked
        if (template_selection == "Client Proposal Template" and 
            hasattr(self, 'new_company_var') and self.new_company_var.get()):
            # Reset to AESARA Proposal Template
            self.template_var.set("AESARA Proposal Template")
            template_selection = "AESARA Proposal Template"
        
        if template_selection == "Client Proposal Template":
            # Enable project date fields with normal appearance
            self.project_start_entry.configure(
                state="normal",
                fg_color="#FFFFFF",  # White background
                text_color="#1F2937",  # Dark text
                border_color="#E5E7EB"  # Normal border
            )
            self.project_end_entry.configure(
                state="normal",
                fg_color="#FFFFFF",  # White background
                text_color="#1F2937",  # Dark text
                border_color="#E5E7EB"  # Normal border
            )
        else:
            # Disable project date fields with greyed out appearance
            self.project_start_entry.configure(
                state="disabled",
                fg_color="#E6E6E8",  # Light grey background
                text_color="#9CA3AF",  # Grey text
                border_color="#D1D5DB"  # Grey border
            )
            self.project_end_entry.configure(
                state="disabled",
                fg_color="#E6E6E8",  # Light grey background
                text_color="#9CA3AF",  # Grey text
                border_color="#D1D5DB"  # Grey border
            )
            
    def _on_objective_version_change(self):
        """Track when objective version changes"""
        if self.task_var.get() == "Objective":
            try:
                self.last_objective_version = int(self.version_var.get())
            except ValueError:
                self.last_objective_version = 0

    # Removed _on_search_keyrelease method - search now only triggers on button click or Enter key

    def _on_search_enter(self, event):
        """Handle Enter key in search box"""
        self._perform_quick_search()

    # Removed _on_search_mode_change method - search mode changes no longer trigger automatic search

    def _perform_quick_search(self):
        """Perform the actual search"""
        search_input = self.quick_search_entry.get().strip()
        
        # Hide results if search is empty
        if not search_input:
            self.search_results_frame.pack_forget()
            return
        
        # Show loading in results area
        self._show_search_loading()
        
        # Perform search in background
        def search_background():
            try:
                # Load quick search cache if not already loaded
                if not self.quick_search_cache:
                    self.quick_search_cache = self._load_quick_search_tasks()
                
                # Filter results
                search_keywords = [kw.strip().lower() for kw in search_input.split(';') if kw.strip()]
                search_mode = self.search_mode_var.get()
                
                filtered_results = []
                for task_data in self.quick_search_cache:
                    # Skip Objectives - they won't appear in Quick Search
                    if task_data.get('type') == 'Objective':
                        continue
                        
                    title = task_data['title'].lower()
                    header = task_data.get('header', '').lower()
                    body = task_data.get('body', '').lower()
                    table_name = task_data.get('table_name', '').lower()
                    
                    searchable_text = f"{title} {header} {body} {table_name}"
                    
                    if search_mode == "AND":
                        match = all(kw in searchable_text for kw in search_keywords)
                    else:  # OR
                        match = any(kw in searchable_text for kw in search_keywords)
                    
                    if match:
                        filtered_results.append(task_data)
                
                # Limit results to top 5 for dropdown
                limited_results = filtered_results[:5]
                
                # Update UI in main thread
                self.root.after(0, lambda: self._display_search_dropdown(limited_results, len(filtered_results)))
                
            except Exception as e:
                self.root.after(0, lambda: self._show_search_error(str(e)))
        
        import threading
        thread = threading.Thread(target=search_background, daemon=True)
        thread.start()

    def _load_quick_search_tasks(self):
        """Load tasks for quick search functionality"""
        import sqlite3
        
        conn = sqlite3.connect(self.db_path)
        cur = conn.cursor()
        
        try:
            # Get all table names
            cur.execute("""
                SELECT name FROM sqlite_master 
                WHERE type='table' AND name NOT LIKE 'sqlite_%'
                ORDER BY name
            """)
            table_names = [row[0] for row in cur.fetchall()]
            
            if not table_names:
                return []
            
            all_tasks = []
            
            # Process each table
            for table_name in table_names:
                try:
                    # Get all data from table
                    cur.execute(f"""
                        SELECT type, header, body, fmv, version, task_number
                        FROM [{table_name}]
                        ORDER BY type DESC, task_number, version
                    """)
                    rows = cur.fetchall()
                    
                    for row in rows:
                        task_type, header, body, fmv, version, task_number = row
                        
                        # Create task data
                        if task_type == 'objective':
                            task_data = {
                                'type': 'Objective',
                                'title': f"{header} (v{version})",
                                'task_id': f"{table_name}_obj_{version}",
                                'header': header,
                                'body': body,
                                'fmv': fmv,
                                'table_name': table_name
                            }
                        else:  # task
                            # Clean up header
                            import re
                            cleaned_header = re.sub(r'^Task\s+\d+:\s*', '', header)
                            fmv_info = f" - FMV: {fmv}" if fmv else ""
                            task_data = {
                                'type': 'Task',
                                'title': f"{cleaned_header} (v{version}){fmv_info}",
                                'task_id': f"{table_name}_task_{task_number}_{version}",
                                'header': cleaned_header,
                                'body': body,
                                'fmv': fmv,
                                'table_name': table_name
                            }
                        
                        all_tasks.append(task_data)
                
                except Exception as table_error:
                    print(f"Error processing table {table_name}: {table_error}")
                    continue
            
            conn.close()
            return all_tasks
            
        except Exception as e:
            conn.close()
            raise e

    def _show_search_loading(self):
        """Show loading state in search results"""
        # Clear existing results
        for widget in self.search_results_frame.winfo_children():
            widget.destroy()
        
        # Show the results frame
        self.search_results_frame.pack(fill="x", pady=(10, 0))
        
        # Loading indicator
        loading_frame = ctk.CTkFrame(self.search_results_frame, fg_color="transparent")
        loading_frame.pack(fill="x", padx=15, pady=10)
        
        ctk.CTkLabel(
            loading_frame,
            text="🔍 Searching...",
            font=("SF Pro Display", 12),
            text_color=self.primary_color
        ).pack(side="left")

    def _display_search_dropdown(self, results, total_count):
        """Display search results in dropdown format"""
        # Clear existing results
        for widget in self.search_results_frame.winfo_children():
            widget.destroy()
        
        if not results:
            # Show no results message
            no_results_frame = ctk.CTkFrame(self.search_results_frame, fg_color="transparent")
            no_results_frame.pack(fill="x", padx=15, pady=10)
            
            ctk.CTkLabel(
                no_results_frame,
                text="❌ No tasks found",
                font=("SF Pro Display", 12),
                text_color=self.text_light
            ).pack(side="left")
            
            return
        
        # Show results header
        header_frame = ctk.CTkFrame(self.search_results_frame, fg_color="transparent")
        header_frame.pack(fill="x", padx=15, pady=(10, 5))
        
        results_text = f"Found {total_count} tasks" + (f" (showing top {len(results)})" if total_count > len(results) else "")
        ctk.CTkLabel(
            header_frame,
            text=results_text,
            font=("SF Pro Display", 10, "bold"),
            text_color=self.success_color
        ).pack(side="left")
        
        # Add note that Objectives are not included in search
        note_label = ctk.CTkLabel(
            header_frame,
            text="(Objectives not included in Quick Search)",
            font=("SF Pro Display", 9, "italic"),
            text_color=self.text_light
        )
        note_label.pack(side="left", padx=(10, 0))
        
        if total_count > len(results):
            ctk.CTkLabel(
                header_frame,
                text="- refine search for more specific results",
                font=("SF Pro Display", 9),
                text_color=self.text_light
            ).pack(side="left", padx=(5, 0))
        
        # Show results
        for i, task_data in enumerate(results):
            self._create_search_dropdown_item(task_data, i == 0)

    def _create_search_dropdown_item(self, task_data, is_first=False):
        """Create a compact search result item for dropdown"""
        item_frame = ctk.CTkFrame(
            self.search_results_frame, 
            fg_color="#FAFAFA" if task_data['type'] == 'Objective' else "white", 
            corner_radius=5
        )
        item_frame.pack(fill="x", padx=15, pady=2)
        
        content_frame = ctk.CTkFrame(item_frame, fg_color="transparent")
        content_frame.pack(fill="x", padx=10, pady=6)
        
        # Left side: Type badge and title
        left_frame = ctk.CTkFrame(content_frame, fg_color="transparent")
        left_frame.pack(side="left", fill="x", expand=True)
        
        # Type badge - show proposal type for tasks, "Obj" for objectives
        type_color = self.primary_color if task_data['type'] == "Objective" else self.secondary_color
        if task_data['type'] == "Objective":
            badge_text = "Obj"
            badge_width = 30
        else:
            # Show the proposal type (table name) for tasks
            badge_text = task_data['table_name']
            # Make badge longer to accommodate proposal type names
            badge_width = max(80, len(badge_text) * 7)  # Dynamic width based on text length
        
        type_label = ctk.CTkLabel(
            left_frame,
            text=badge_text,
            font=("SF Pro Display", 8, "bold"),
            text_color="white",
            fg_color=type_color,
            corner_radius=3,
            width=badge_width,
            height=18
        )
        type_label.pack(side="left", padx=(0, 8))
        
        # Title (truncated)
        title_text = task_data['title']
        if len(title_text) > 60:
            title_text = title_text[:60] + "..."
        
        title_label = ctk.CTkLabel(
            left_frame,
            text=title_text,
            font=("SF Pro Display", 11, "bold"),
            text_color=self.text_dark,
            anchor="w"
        )
        title_label.pack(side="left", fill="x", expand=True)
        
        # Right side: Action buttons (smaller)
        button_frame = ctk.CTkFrame(content_frame, fg_color="transparent")
        button_frame.pack(side="right")
        
        # Get current selection for better button text
        current_selection = self.task_var.get()
        
        if current_selection == "Objective":
            button_text = "+ to Obj"
            tooltip_text = f"Add as version to {current_selection}"
        elif current_selection.startswith("Task"):
            button_text = f"Add"
            tooltip_text = f"Add as version to {current_selection}"
        else:
            button_text = "+ New"
            tooltip_text = "Add as new task"
        
        # Add button with dynamic text
        add_btn = ctk.CTkButton(
            button_frame,
            text=button_text,
            command=lambda: self._add_task_from_search(task_data),
            fg_color=self.success_color,
            hover_color="#059669",
            width=60,
            height=25,
            font=("SF Pro Display", 9, "bold")
        )
        add_btn.pack(side="left", padx=2)
        
        # Preview button
        preview_btn = ctk.CTkButton(
            button_frame,
            text="👁️",
            command=lambda: self._preview_task_from_search(task_data),
            fg_color=self.warning_color,
            hover_color="#D97706",
            width=30,
            height=25,
            font=("SF Pro Display", 9)
        )
        preview_btn.pack(side="left", padx=2)

    def _add_task_from_search(self, task_data):
        """Add task from search results as a version to the currently selected task - FIXED VERSION"""
        try:
            header = task_data.get('header', '')
            body = task_data.get('body', '')
            fmv = task_data.get('fmv', '')
            
            # Get the currently selected task/section
            current_selection = self.task_var.get()
            
            if current_selection == "Objective":
                # ... existing objective code ...
                pass
            else:
                # Add to the currently selected task as a new version
                if current_selection.startswith("Task"):
                    task_number = int(current_selection.split()[1])
                    task_index = task_number - 1
                    
                    if 0 <= task_index < len(self.task_blocks):
                        # Add as new version to existing task
                        task_block = self.task_blocks[task_index]
                        
                        # Create version title with task number prefix
                        version_title = f"Task {task_number}: {header}"
                        
                        # Add the new version
                        task_block.version_titles.append(version_title)
                        task_block.version_bodies.append(body)
                        task_block.version_fmvs.append(fmv or "")
                        
                        # FIXED: Set the new version as selected
                        new_version_index = len(task_block.version_titles) - 1
                        task_block.selected_version_index = new_version_index
                        task_block.selected_text = f"{version_title}\n\n{body}".strip()
                        
                        success_message = f"Added '{header}' as new version to {current_selection}!"
                    else:
                        # Fallback: create new task if index is invalid
                        self._create_new_task_from_search(task_data)
                        return
                else:
                    # Fallback: create new task if no valid selection
                    self._create_new_task_from_search(task_data)
                    return
            
            # Update the templates display to show new versions
            self.update_versions()
            
            # Clear search and hide results
            self.quick_search_entry.delete(0, "end")
            self.search_results_frame.pack_forget()
            
            # Show brief success message
            self._show_quick_success_message(success_message)
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to add task version: {str(e)}")

    def _create_new_task_from_search(self, task_data):
        """Fallback method to create a new task (original behavior)"""
        header = task_data.get('header', '')
        body = task_data.get('body', '')
        
        # Add as new task (original behavior)
        new_task_number = len(self.task_blocks) + 1
        task_title_with_number = f"Task {new_task_number}: {header}"
        
        new_block = TaskBlock(
            version_titles=[task_title_with_number],
            version_bodies=[body], 
            version_fmvs=[""]
        )
        self.task_blocks.append(new_block)
        self.rebuild_task_labels()
        
        success_message = f"Added '{header}' as new Task {new_task_number}!"
        self._show_quick_success_message(success_message)
        
    def _preview_task_from_search(self, task_data):
        """Preview task from search results"""
        self.preview_repository_task(
            task_data['task_id'], 
            task_data.get('header', ''), 
            task_data.get('body', ''), 
            task_data.get('fmv', '')
        )

    def _show_search_error(self, error_msg):
        """Show search error in dropdown"""
        # Clear existing results
        for widget in self.search_results_frame.winfo_children():
            widget.destroy()
        
        error_frame = ctk.CTkFrame(self.search_results_frame, fg_color="transparent")
        error_frame.pack(fill="x", padx=15, pady=10)
        
        ctk.CTkLabel(
            error_frame,
            text=f"❌ Search error: {error_msg}",
            font=("SF Pro Display", 11),
            text_color=self.danger_color
        ).pack(side="left")

    def _show_quick_success_message(self, message):
        """Show a brief success message"""
        # Create a temporary success label that fades away
        success_label = ctk.CTkLabel(
            self.modify_frame,
            text=f"✅ {message}",
            font=("SF Pro Display", 11, "bold"),
            text_color=self.success_color,
            fg_color="#ECFDF5",
            corner_radius=5
        )
        success_label.pack(side="right", padx=(10, 0))
        
        # Remove after 3 seconds
        self.root.after(3000, success_label.destroy)

    # 3. ALSO UPDATE THE _on_proposal_type_change method to handle the new search bar

    def _on_proposal_type_change(self, *args):
        proposal_type = self.proposal_type_var.get()
        
        if proposal_type != "Select Proposal Type":
            # Load data for the selected proposal type
            self._load_proposal_type_data(proposal_type)
            
            # Show templates and modify section (including search bar)
            self.version_label.grid()
            self.version_frame.grid()
            self.modify_frame.grid()  # Show entire modify section with search bar
            self.update_versions()
        else:
            # Hide templates and modify section
            self.version_label.grid_remove()
            self.version_frame.grid_remove()
            self.modify_frame.grid_remove()  # Hide entire modify section
            
            # Also hide search results if visible
            if hasattr(self, 'search_results_frame'):
                self.search_results_frame.pack_forget()



    def create_task_management_content_only_no_modify(self, parent, row):
        """Create task management controls without header and without modify button"""
        # Configure parent columns to match the Client Information layout
        parent.columnconfigure(0, weight=0)
        parent.columnconfigure(1, weight=1)
        
        ctk.CTkLabel(
            parent,
            text="Select Section",
            font=("SF Pro Display", 12, "bold"),
            text_color=self.text_dark
        ).grid(row=row, column=0, sticky="w", pady=8)

        # Task selector - REMOVE color overrides to use grey defaults
        self.task_var = ctk.StringVar(value=self.task_labels[0])
        self.task_menu = ModernOptionMenu(
            parent,
            variable=self.task_var,
            values=self.task_labels,
            height=35
        )
        self.task_menu.grid(row=row, column=1, sticky="ew", pady=8, padx=(20, 0))

        # Task action buttons (WITHOUT MODIFY BUTTON)
        button_frame = ctk.CTkFrame(parent, fg_color="transparent")
        button_frame.grid(row=row+1, column=0, columnspan=2, sticky="ew", pady=10)

        self.remove_task_btn = ModernButton(
            button_frame,
            text="🗑 Remove",
            command=self.remove_task,
            width=80,
            height=35,
            fg_color="#6600FF",
            hover_color="#E2C4FF",
            text_color="white"
        )
        self.remove_task_btn.configure(width=90)
        self.remove_task_btn.pack(side="right", padx=(0, 0))
        
        self.add_task_btn = ModernButton(
            button_frame,
            text="➕ New Task",
            command=self.add_task,
            width=80,
            height=35,
            fg_color="#00B7AA",
            hover_color="#A7FBE1",
            text_color="white"
        )
        self.add_task_btn.pack(side="right", padx=(0, 12))

        self.rearrange_task_btn = ModernButton(
            button_frame,
            text="🔄 Reorder",
            command=self.open_rearrange_tasks,
            width=113,
            height=35,
            fg_color="#1F7CFF",
            hover_color="#B1CCF3",
            text_color="white"
        )
        self.rearrange_task_btn.pack(side="right", padx=(0, 12))

    def create_task_management_content_only(self, parent, row):
        """Create task management controls without header"""
        # Configure parent columns to match the Client Information layout
        parent.columnconfigure(0, weight=0)
        parent.columnconfigure(1, weight=1)
        
        ctk.CTkLabel(
            parent,
            text="Select Section",
            font=("SF Pro Display", 12, "bold"),
            text_color=self.text_dark
        ).grid(row=row, column=0, sticky="w", pady=8)

        # Task selector
        self.task_var = ctk.StringVar(value=self.task_labels[0])
        self.task_menu = ModernOptionMenu(
            parent,
            variable=self.task_var,
            values=self.task_labels,
            height=35
        )
        self.task_menu.grid(row=row, column=1, sticky="ew", pady=8, padx=(20, 0))

        # Task action buttons
        button_frame = ctk.CTkFrame(parent, fg_color="transparent")
        button_frame.grid(row=row+1, column=0, columnspan=2, sticky="ew", pady=10)

        self.add_task_btn = ModernButton(
            button_frame,
            text="➕ Add",
            command=self.add_task,
            width=80,
            height=35,
            fg_color=self.success_color,
            hover_color="#A7FBE1",
            text_color="white"
        )
        self.add_task_btn.pack(side="left", padx=(0, 15))

        self.remove_task_btn = ModernButton(
            button_frame,
            text="🗑 Remove Task",
            command=self.remove_task,
            width=809,
            height=35,
            fg_color=self.danger_color,
            hover_color="#FFB4B4",
            text_color="white"
        )
        self.remove_task_btn.configure(width=800)
        self.remove_task_btn.pack(side="left", padx=15)

        self.rearrange_task_btn = ModernButton(
            button_frame,
            text="🔄 Rearrange Tasks",
            command=self.open_rearrange_tasks,
            width=300,
            height=35,
            fg_color="#040A51",
            hover_color="#B5D0FF",
            text_color="white"
        )
        # Calculate position based on other buttons
        self.rearrange_task_btn.place(x=400, y=0, width=300, height=35)

    def create_budget_timeline_content_only(self, parent, row):
        """Create budget and timeline controls without header"""
        # Configure parent columns to match top sections
        parent.columnconfigure(0, weight=0)
        parent.columnconfigure(1, weight=1)
        
        # Budget
        ctk.CTkLabel(
            parent,
            text="Budget (US$)",
            font=("SF Pro Display", 12, "bold"),
            text_color=self.text_dark
        ).grid(row=row, column=0, sticky="w", pady=8)

        self.budget_entry = ModernEntry(parent, width=300, height=35)
        self.budget_entry.grid(row=row, column=1, sticky="ew", pady=8, padx=(23, 0))
        self.budget_entry.insert(0, "$")
        self.budget_entry.bind("<KeyRelease>", self._on_budget_keyrelease)

        # Timeline
        ctk.CTkLabel(
            parent,
            text="Timeline (weeks)",
            font=("SF Pro Display", 12, "bold"),
            text_color=self.text_dark
        ).grid(row=row+1, column=0, sticky="w", pady=8)

        self.timeline_entry = ModernEntry(parent, width=300, height=35)
        self.timeline_entry.grid(row=row+1, column=1, sticky="ew", pady=8, padx=(23, 0))
        self.timeline_entry.bind("<KeyRelease>", self._on_timeline_change)
        
        # Optional Task checkbox
        ctk.CTkLabel(
            parent,
            text="Optional Task",
            font=("SF Pro Display", 12, "bold"),
            text_color=self.text_dark
        ).grid(row=row+2, column=0, sticky="w", pady=8)

        self.optional_var = ctk.BooleanVar()
        self.optional_checkbox = ctk.CTkCheckBox(
            parent,
            text="This task is optional (excluded from main budget)",
            variable=self.optional_var,
            command=self._on_optional_change,
            font=("SF Pro Display", 11),
            text_color=self.text_dark
        )
        self.optional_checkbox.grid(row=row+2, column=1, sticky="w", pady=8, padx=(23, 0))
        
        # Initially disable with greyed appearance
        self.optional_checkbox.configure(state="disabled")
        
        # FMV and Total Budget on the same row
        fmv_total_frame = ctk.CTkFrame(parent, fg_color="transparent")
        fmv_total_frame.grid(row=row+3, column=0, columnspan=2, sticky="ew", pady=8)
        
        fmv_total_frame.columnconfigure(0, weight=1)
        fmv_total_frame.columnconfigure(1, weight=1)

        # FMV Label
        self.fmv_label = ctk.CTkLabel(
            fmv_total_frame,
            text="FMV: N/A",
            font=("SF Pro Display", 12, "bold"),
            text_color=self.success_color,
            fg_color="#ECFDF5",
            corner_radius=8
        )
        self.fmv_label.grid(row=0, column=0, sticky="ew", padx=(0, 5))

        # Total budget display
        self.total_label = ctk.CTkLabel(
            fmv_total_frame,
            text="Total Budget: $0",
            font=("SF Pro Display", 12, "bold"),
            text_color=self.primary_color,
            fg_color="#F3F4F6",
            corner_radius=8
        )
        self.total_label.grid(row=0, column=1, sticky="ew", padx=(5, 0))
        
        # Optional Budget display (new row)
        optional_budget_frame = ctk.CTkFrame(parent, fg_color="transparent")
        optional_budget_frame.grid(row=row+4, column=0, columnspan=2, sticky="ew", pady=(0, 8))
        
        self.optional_total_label = ctk.CTkLabel(
            optional_budget_frame,
            text="Optional Budget: $0",
            font=("SF Pro Display", 11, "bold"),
            text_color="#6B7280",  # Grey color to distinguish from main budget
            fg_color="#F9FAFB",
            corner_radius=8
        )
        self.optional_total_label.pack(fill="x")

        # Milestone Distribution Button - positioned to align with Total Budget
        milestone_button = ModernButton(
            fmv_total_frame,
            text="Milestone Distribution",
            command=self.open_milestone_distribution,
            fg_color="#E5E7EB",  # Light grey color to blend in
            hover_color="#F3F4F6",  # Slightly lighter on hover
            width=200,
            height=30,
            text_color="#6B7280"  # Darker grey text for good contrast
        )
        milestone_button.grid(row=1, column=1, sticky="e", pady=(8, 0), padx=(5, 0))




    def setup_actions(self, parent):
        """Create the action buttons section"""
        actions_content = ctk.CTkFrame(parent, fg_color="transparent")
        actions_content.pack(fill="x", padx=30, pady=20)

        # Action buttons with modern styling and icons
        button_frame = ctk.CTkFrame(actions_content, fg_color="transparent")
        button_frame.pack(fill="x")
        
        # All buttons in the same container
        button_container = ctk.CTkFrame(button_frame, fg_color="transparent")
        button_container.pack(fill="x", expand=True)
        
        # Generate Proposal button on the right
        ModernButton(
            button_container,
            text="Generate Proposal",
            command=self.run_generator,
            fg_color="#1F7CFF",  # Blue color
            hover_color="#9BC5FF",
            width=220,
            height=50,
            text_color="white"
        ).pack(side="right", padx=10)
        
        # Settings button on the left with dropdown
        settings_button = ModernButton(
            button_container,
            text="⚙️ More Features",
            command=lambda: self.toggle_settings_dropdown(settings_button, settings_dropdown),
            fg_color="#EBEBEB",
            bg_color="#FFFFFF",
            hover_color="#F1F1F1",
            width=220,  # Same width as Generate Proposal button
            height=50,
            text_color="black"
        )
        settings_button.pack(side="left", padx=10)
        
        # Create settings dropdown (initially hidden)
        # Use the root window as parent to ensure it appears on top
        DROPDOWN_WIDTH = 220  # Match the button width
        settings_dropdown = ctk.CTkFrame(self.root, fg_color="white", corner_radius=10)
        

        
        # Save Project option
        ModernButton(
            settings_dropdown,
            text="💾 Save Project (Ctrl+S)",
            command=lambda: self.handle_dropdown_option(settings_dropdown, self.save_project),
            fg_color="#EBEBEB",
            bg_color="#EBEBEB",
            hover_color="#F4F4F1",
            width=DROPDOWN_WIDTH - 10,  # Account for padding
            height=25,
            text_color="black"
        ).pack(fill="x", padx=5, pady=2)
        
        # Load Project option
        ModernButton(
            settings_dropdown,
            text="📂 Load Project (Ctrl+O)",
            command=lambda: self.handle_dropdown_option(settings_dropdown, self.load_project),
            fg_color="#EBEBEB",
            bg_color="#EBEBEB",
            hover_color="#F4F4F1",
            width=DROPDOWN_WIDTH - 10,  # Account for padding
            height=25,
            text_color="black"
        ).pack(fill="x", padx=5, pady=(2, 2))
        
        # Check for Updates option
        ModernButton(
            settings_dropdown,
            text="🔄 Check for Updates",
            command=lambda: self.handle_dropdown_option(settings_dropdown, self.check_for_updates),
            fg_color="#EBEBEB",
            bg_color="#EBEBEB",
            hover_color="#F4F4F1",
            width=DROPDOWN_WIDTH - 10,  # Account for padding
            height=25,
            text_color="black"
        ).pack(fill="x", padx=5, pady=(2, 5))
        

        
        # Force the dropdown to calculate its size
        # Initially hide the dropdown
        settings_dropdown.place_forget()
        
        # Store references to the button and dropdown for later use
        self.settings_button = settings_button
        self.settings_dropdown = settings_dropdown     
        
    def toggle_settings_dropdown(self, button, dropdown):
        """Toggle the visibility of the settings dropdown"""
        if dropdown.winfo_ismapped():
            dropdown.place_forget()
        else:
            # Force dropdown to update its size first
            dropdown.update_idletasks()
            
            # Get absolute positions relative to root window
            abs_x = button.winfo_rootx() - self.root.winfo_rootx()
            # Position dropdown above the button instead of below
            abs_y = button.winfo_rooty() - self.root.winfo_rooty() - dropdown.winfo_reqheight()
            
            # Debug info
            print(f"Button position: x={abs_x}, y={abs_y}")
            print(f"Root window position: x={self.root.winfo_x()}, y={self.root.winfo_y()}")
            print(f"Dropdown dimensions: w={dropdown.winfo_width()}, h={dropdown.winfo_height()}")
            
            # Position dropdown directly in the root window
            dropdown.lift()  # Bring to front
            dropdown.place(x=abs_x, y=abs_y)
            
            # Bind click outside to close dropdown
            self.root.after(100, lambda: self._bind_click_outside_settings(button, dropdown))
    
    def _bind_click_outside_settings(self, button, dropdown):
        """Bind click outside to close the dropdown"""
        def check_click_outside(event):
            # Get mouse position relative to root window
            mouse_x = self.root.winfo_pointerx() - self.root.winfo_rootx()
            mouse_y = self.root.winfo_pointery() - self.root.winfo_rooty()
            
            # Get button position relative to root window
            button_x = button.winfo_rootx() - self.root.winfo_rootx()
            button_y = button.winfo_rooty() - self.root.winfo_rooty()
            
            # Get dropdown position relative to root window
            dropdown_x = dropdown.winfo_rootx() - self.root.winfo_rootx()
            dropdown_y = dropdown.winfo_rooty() - self.root.winfo_rooty()
            
            # Check if click is outside button and dropdown
            in_button = (button_x <= mouse_x <= button_x + button.winfo_width() and 
                        button_y <= mouse_y <= button_y + button.winfo_height())
            
            in_dropdown = (dropdown_x <= mouse_x <= dropdown_x + dropdown.winfo_width() and 
                          dropdown_y <= mouse_y <= dropdown_y + dropdown.winfo_height())
            
            if not (in_button or in_dropdown):
                dropdown.place_forget()
                try:
                    self.root.unbind("<Button-1>", self._click_outside_id)
                except Exception:
                    # Ignore unbinding errors
                    pass
        
        # Store binding ID to unbind later
        self._click_outside_id = self.root.bind("<Button-1>", check_click_outside, add="+")
        
    def handle_dropdown_option(self, dropdown, command_func):
        """Handle dropdown option selection by hiding dropdown and executing command"""
        # Hide the dropdown
        dropdown.place_forget()
        
        # Execute the command function after a short delay
        self.root.after(100, command_func)
    
    def open_rearrange_tasks(self):
        """Open the task rearrangement window with manual ordering"""
        if not self.task_blocks:
            messagebox.showinfo("No Tasks", "No tasks available to rearrange. Please add some tasks first.")
            return
        
        # Create rearrange window
        rearrange_window = ctk.CTkToplevel(self.root)
        rearrange_window.transient(self.root)
        rearrange_window.attributes('-topmost', True)
        rearrange_window.grab_set()
        rearrange_window.title("Rearrange Tasks")
        rearrange_window.geometry("1000x900")  # Further increased height for better visibility of all elements
        rearrange_window.configure(fg_color="#F8FAFC")
        rearrange_window.minsize(1000, 900)  # Set minimum size to ensure buttons are visible
        
        # Center the window
        rearrange_window.update_idletasks()
        root_x = self.root.winfo_x()
        root_y = self.root.winfo_y()
        rearrange_window.geometry(f"1000x900+{root_x + 50}+{root_y + 30}")

        # Header
        header_frame = ModernCard(rearrange_window, fg_color="white", corner_radius=15)
        header_frame.pack(fill="x", padx=20, pady=(20, 10))

        ctk.CTkLabel(
            header_frame,
            text="🔄 Rearrange Tasks",
            font=("SF Pro Display", 28, "bold"),
            text_color=self.text_dark
        ).pack(pady=15)

        ctk.CTkLabel(
            header_frame,
            text="Set the position number for each task to reorder them.",
            font=("SF Pro Display", 16),
            text_color=self.text_light
        ).pack(pady=(0, 15))

        # Main content area with scrollable task list - limited expansion
        content_frame = ModernCard(rearrange_window, fg_color="white", corner_radius=15)
        content_frame.pack(fill="both", expand=False, padx=20, pady=10)

        # Instructions
        instructions_frame = ctk.CTkFrame(content_frame, fg_color="#FBFDFF", corner_radius=10)
        instructions_frame.pack(fill="x", padx=20, pady=(15, 10))
        
        ctk.CTkLabel(
            instructions_frame,
            text="💡 How to use: Enter a new position number for each task, then click 'Apply Changes'",
            font=("SF Pro Display", 14, "bold"),
            text_color="#4C4C4C"
        ).pack(pady=15)

        # Column headers
        header_container = ctk.CTkFrame(content_frame, fg_color="transparent")
        header_container.pack(fill="x", padx=20, pady=(10, 0))
        
        # Task column header
        ctk.CTkLabel(
            header_container,
            text="Task Title",
            font=("SF Pro Display", 14, "bold"),
            text_color=self.text_dark
        ).pack(side="left", padx=(115, 0))
        
        # Position column header (moved to right)
        ctk.CTkLabel(
            header_container,
            text="Position",
            font=("SF Pro Display", 14, "bold"),
            text_color=self.text_dark
        ).pack(side="right", padx=(0, 25))

        # Scrollable task list - reduced height to leave room for buttons
        task_list_frame = ctk.CTkScrollableFrame(
            content_frame,
            fg_color="#F8FAFC",
            corner_radius=10,
            height=350  # Reduced height to ensure buttons are visible
        )
        task_list_frame.pack(fill="both", expand=False, padx=20, pady=(5, 20))

        # Store task items and position entries for reordering
        self.rearrange_task_items = []
        self.position_entries = []
        
        # Create task items with position inputs
        self._create_manual_order_items(task_list_frame)
        
        # Create a dedicated frame at the bottom of the window for buttons
        bottom_frame = ModernCard(rearrange_window, fg_color="white", corner_radius=15)
        bottom_frame.pack(fill="x", padx=20, pady=(10, 20))
        
        # Validate button only - removed Move Up/Down buttons
        order_controls_frame = ctk.CTkFrame(bottom_frame, fg_color="transparent")
        order_controls_frame.pack(fill="x", padx=20, pady=(10, 5))  # Reduced padding
        
        # Create a visual border around the controls
        controls_border = ctk.CTkFrame(order_controls_frame, fg_color="#E5E7EB", corner_radius=10)
        controls_border.pack(fill="x", padx=5, pady=5)
        
        controls_inner = ctk.CTkFrame(controls_border, fg_color="#F8FAFC", corner_radius=8)
        controls_inner.pack(fill="x", padx=2, pady=2)
        
        controls_padding = ctk.CTkFrame(controls_inner, fg_color="transparent")
        controls_padding.pack(fill="x", padx=10, pady=10)
        
        # Validate and apply button
        validate_button = ModernButton(
            controls_padding,
            text="✓ Validate Order",
            command=lambda: self._validate_task_order(task_list_frame),
            fg_color="#EEECEC",
            hover_color="#FCFCFC",
            width=150,
            height=40,
            font=("SF Pro Display", 14, "bold"),
            text_color="#2E2E2E"
        )
        validate_button.pack(side="right", padx=5)

        # Buttons - using a more prominent layout with increased size
        button_frame = ctk.CTkFrame(bottom_frame, fg_color="transparent")
        button_frame.pack(pady=(10, 10))  # Reduced padding

        ModernButton(
            button_frame,
            text="💾 Apply Changes",
            command=lambda: self._apply_manual_task_reorder(rearrange_window),
            fg_color=self.success_color,
            hover_color="#C6F3F0",
            width=200,  # Reduced width
            height=45,  # Reduced height
            font=("SF Pro Display", 15, "bold"),  # Smaller font
            text_color="white"
        ).pack(side="left", padx=15)  # Reduced padding

        ModernButton(
            button_frame,
            text="🔄 Reset Order",
            command=lambda: self._reset_manual_task_order(task_list_frame),
            fg_color="#EFEFEF",
            hover_color="#FEFEFF",
            width=180,  # Reduced width
            height=45,  # Reduced height
            font=("SF Pro Display", 15, "bold"),  # Smaller font
            text_color="black"
        ).pack(side="left", padx=15)  # Reduced padding

        ModernButton(
            button_frame,
            text="❌ Cancel",
            command=rearrange_window.destroy,
            fg_color="#FDF1F1",
            hover_color="#F9F9F9",
            width=150,  # Reduced width
            height=45,  # Reduced height
            font=("SF Pro Display", 15, "bold"),  # Smaller font
            text_color="#444444"
        ).pack(side="left", padx=15)  # Reduced padding

    def _create_draggable_task_items(self, parent):
        """Create draggable task items in the rearrange window"""
        self.rearrange_task_items.clear()
        
        # Clear existing items
        for widget in parent.winfo_children():
            widget.destroy()
        
        for i, task_block in enumerate(self.task_blocks):
            # Get task title (first line of selected_text or from version_titles)
            if hasattr(task_block, 'selected_text') and task_block.selected_text:
                title_line = task_block.selected_text.split('\n')[0].strip()
            elif task_block.version_titles:
                title_line = task_block.version_titles[0]
            else:
                title_line = f"Task {i+1}"
            
            # Create task item frame
            task_item = self._create_draggable_task_item(parent, i, title_line, task_block)
            self.rearrange_task_items.append({
                'frame': task_item,
                'index': i,
                'task_block': task_block,
                'title': title_line
            })

    def _create_draggable_task_item(self, parent, index, title, task_block):
        """Create a single draggable task item"""
        # Main item frame with hover effect
        item_frame = ctk.CTkFrame(parent, fg_color="white", corner_radius=10, height=80)  # Increased height
        item_frame.pack(fill="x", padx=8, pady=8)  # Increased padding
        item_frame.pack_propagate(False)
        
        # Add a subtle border to make items more distinct
        border_frame = ctk.CTkFrame(item_frame, fg_color="#E5E7EB", corner_radius=10)
        border_frame.pack(fill="both", expand=True, padx=1, pady=1)
        
        # Content frame
        content_frame = ctk.CTkFrame(border_frame, fg_color="white", corner_radius=9)
        content_frame.pack(fill="both", expand=True)
        
        # Inner content frame for proper padding
        inner_frame = ctk.CTkFrame(content_frame, fg_color="transparent")
        inner_frame.pack(fill="both", expand=True, padx=15, pady=12)  # Increased padding
        
        # Drag handle - more visible
        drag_handle = ctk.CTkLabel(
            inner_frame,
            text="⋮⋮",
            font=("SF Pro Display", 24, "bold"),  # Increased size
            text_color=self.primary_color,  # Changed color to primary
            width=40,  # Increased width
            cursor="arrow"
        )
        drag_handle.pack(side="left", padx=(0, 20))  # Increased padding
        
        # Task number badge - larger and more visible
        number_badge = ctk.CTkLabel(
            inner_frame,
            text=f"#{index + 1}",
            font=("SF Pro Display", 14, "bold"),  # Increased font size
            text_color="#4E4E4E",
            fg_color="#DDF9F4",
            corner_radius=15,
            width=45,  # Increased width
            height=35  # Increased height
        )
        number_badge.pack(side="left", padx=(0, 20))  # Increased padding
        
        # Task title - larger font
        title_label = ctk.CTkLabel(
            inner_frame,
            text=title,
            font=("SF Pro Display", 16, "bold"),  # Increased font size
            text_color=self.text_dark,
            anchor="w"
        )
        title_label.pack(side="left", fill="x", expand=True)
        
        # Task info - improved formatting
        info_text = f"Budget: ${task_block.budget}" if task_block.budget else "Budget: Not set"
        if task_block.timeline:
            info_text += f" | Timeline: {task_block.timeline} weeks"
        
        info_label = ctk.CTkLabel(
            inner_frame,
            text=info_text,
            font=("SF Pro Display", 13),  # Increased font size
            text_color=self.text_light,
            anchor="e"
        )
        info_label.pack(side="right", padx=(15, 0))
        
        # Visual feedback for draggable items
        def on_hover_enter(e):
            if not hasattr(item_frame, "_dragging") or not item_frame._dragging:
                border_frame.configure(fg_color=self.primary_color)
                content_frame.configure(fg_color="#F0F9FF")  # Light blue background on hover
        
        def on_hover_leave(e):
            if not hasattr(item_frame, "_dragging") or not item_frame._dragging:
                border_frame.configure(fg_color="#E5E7EB")
                content_frame.configure(fg_color="white")
        
        # Bind hover events to the item frame
        item_frame.bind("<Enter>", on_hover_enter)
        item_frame.bind("<Leave>", on_hover_leave)
        
        # Make the entire row draggable
        for widget in [item_frame, border_frame, content_frame, inner_frame, drag_handle, title_label, number_badge]:
            self._bind_drag_events(item_frame, widget)
        
        return item_frame

    def _bind_drag_events(self, item_frame, drag_widget):
        """Bind drag and drop events to a widget"""
        def on_drag_start(event):
            # Store the widget being dragged and starting position
            item_frame._drag_start_y = event.y_root
            item_frame._dragging = True
            item_frame._original_parent = item_frame.master
            
            # Change appearance to indicate active dragging
            for child in item_frame.winfo_children():
                if isinstance(child, ctk.CTkFrame):
                    child.configure(fg_color="#8C52FF")  # Primary color border
                    for grandchild in child.winfo_children():
                        if isinstance(grandchild, ctk.CTkFrame):
                            grandchild.configure(fg_color="#F0F9FF")  # Light blue background
            
            # Change cursor to indicate dragging
            item_frame.configure(cursor="arrow")  # Use standard arrow cursor
            for widget in item_frame.winfo_children():
                widget.configure(cursor="arrow")
            
        def on_drag_motion(event):
            if hasattr(item_frame, '_dragging') and item_frame._dragging:
                # Calculate movement
                delta_y = event.y_root - item_frame._drag_start_y
                
                # Get all task items
                all_items = [item['frame'] for item in self.rearrange_task_items]
                current_index = all_items.index(item_frame)
                
                # Use a smaller threshold for more responsive dragging
                threshold = 25  # Reduced from 40
                
                # Determine if we should swap positions
                if abs(delta_y) > threshold:
                    if delta_y > 0:  # Moving down
                        target_index = min(current_index + 1, len(all_items) - 1)
                    else:  # Moving up
                        target_index = max(current_index - 1, 0)
                    
                    if target_index != current_index:
                        # Visual feedback before swap
                        target_frame = all_items[target_index]
                        
                        # Perform the swap
                        self._swap_task_items(current_index, target_index)
                        
                        # Update drag start position
                        item_frame._drag_start_y = event.y_root
        
        def on_drag_end(event):
            if hasattr(item_frame, '_dragging'):
                item_frame._dragging = False
                
                # Restore normal appearance
                for child in item_frame.winfo_children():
                    if isinstance(child, ctk.CTkFrame):
                        child.configure(fg_color="#E5E7EB")  # Restore border color
                        for grandchild in child.winfo_children():
                            if isinstance(grandchild, ctk.CTkFrame):
                                grandchild.configure(fg_color="white")  # Restore background

                # Reset cursor
                item_frame.configure(cursor="")
                for widget in item_frame.winfo_children():
                    widget.configure(cursor="")
                
                # Show a brief highlight effect to indicate the drop
                def restore_normal():
                    if item_frame.winfo_exists():
                        for child in item_frame.winfo_children():
                            if isinstance(child, ctk.CTkFrame) and child.winfo_exists():
                                child.configure(fg_color="#E5E7EB")
                
                # Flash effect on successful drop
                for child in item_frame.winfo_children():
                    if isinstance(child, ctk.CTkFrame):
                        child.configure(fg_color="#10B981")  # Success color
                
                # Schedule restoration after brief delay
                item_frame.after(300, restore_normal)
        
        # Bind events to the widget
        drag_widget.bind("<Button-1>", on_drag_start)
        drag_widget.bind("<B1-Motion>", on_drag_motion)
        drag_widget.bind("<ButtonRelease-1>", on_drag_end)

    def _swap_task_items(self, index1, index2):
        """Swap two task items in the rearrange list"""
        if 0 <= index1 < len(self.rearrange_task_items) and 0 <= index2 < len(self.rearrange_task_items):
            # Swap in the data structure
            self.rearrange_task_items[index1], self.rearrange_task_items[index2] = \
                self.rearrange_task_items[index2], self.rearrange_task_items[index1]
            
            # Update the visual order
            frame1 = self.rearrange_task_items[index1]['frame']
            frame2 = self.rearrange_task_items[index2]['frame']
            
            # Get pack info
            pack_info1 = frame1.pack_info()
            pack_info2 = frame2.pack_info()
            
            # Repack in swapped order
            if index1 < index2:
                frame1.pack_forget()
                frame2.pack_forget()
                frame2.pack(**pack_info1)
                frame1.pack(**pack_info2)
            else:
                frame2.pack_forget()
                frame1.pack_forget()
                frame1.pack(**pack_info2)
                frame2.pack(**pack_info1)
            
            # Update the visual numbering
            self._update_task_numbering()

    def _update_task_numbering(self):
        """Update the visual numbering of tasks after reordering"""
        for i, item in enumerate(self.rearrange_task_items):
            frame = item['frame']
            # Find the number badge in the frame and update it
            for child in frame.winfo_children():
                if isinstance(child, ctk.CTkFrame):
                    for grandchild in child.winfo_children():
                        if isinstance(grandchild, ctk.CTkLabel) and grandchild.cget("text").startswith("#"):
                            grandchild.configure(text=f"#{i + 1}")
                            break

    def _apply_task_reorder(self, rearrange_window):
        """Apply the new task order to the main proposal"""
        try:
            # Reorder the task_blocks based on the rearrange_task_items order
            new_task_blocks = []
            for item in self.rearrange_task_items:
                new_task_blocks.append(item['task_block'])
            
            # Update the main task_blocks list
            self.task_blocks = new_task_blocks
            
            # Renumber the tasks to match their new order
            self._renumber_tasks()
            
            # Rebuild task labels and update UI
            self.rebuild_task_labels()
            
            # Update task selection to Task 1 if available
            if self.task_blocks:
                self.task_var.set("Task 1")
            else:
                self.task_var.set("Objective")
            self.update_versions()
            
            # Show success message using the modern success message
            self._show_quick_success_message("Task order updated successfully")
            
            # Close the rearrange window
            rearrange_window.destroy()
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to apply task reordering: {str(e)}")

    def _reset_task_order(self, task_list_frame):
        """Reset tasks to their original order"""
        # Sort by original index
        self.rearrange_task_items.sort(key=lambda x: x['index'])
        
        # Recreate the visual list
        self._create_draggable_task_items(task_list_frame)

    def _create_manual_order_items(self, parent):
        """Create task items with position inputs for manual reordering"""
        self.rearrange_task_items.clear()
        self.position_entries.clear()
        
        # Clear existing items
        for widget in parent.winfo_children():
            widget.destroy()
        
        for i, task_block in enumerate(self.task_blocks):
            # Get task title (first line of selected_text or from version_titles)
            if hasattr(task_block, 'selected_text') and task_block.selected_text:
                title_line = task_block.selected_text.split('\n')[0].strip()
            elif task_block.version_titles:
                title_line = task_block.version_titles[0]
            else:
                title_line = f"Task {i+1}"
            
            # Create task item frame - more compact now that radio button is removed
            item_frame = ctk.CTkFrame(parent, fg_color="white", corner_radius=12, height=65)  # Reduced height
            item_frame.pack(fill="x", padx=12, pady=8)  # Adjusted padding
            item_frame.pack_propagate(False)
            
            # Add a subtle border
            border_frame = ctk.CTkFrame(item_frame, fg_color="#E5E7EB", corner_radius=12)
            border_frame.pack(fill="both", expand=True, padx=2, pady=2)  # Slightly thicker border
            
            # Content frame
            content_frame = ctk.CTkFrame(border_frame, fg_color="white", corner_radius=10)
            content_frame.pack(fill="both", expand=True)
            
            # Inner content frame for proper padding
            inner_frame = ctk.CTkFrame(content_frame, fg_color="transparent")
            inner_frame.pack(fill="both", expand=True, padx=18, pady=12)  # Increased padding
            
            # Radio button for selection removed
            
            # Position entry - Create a dropdown with numbers 1 to len(self.task_blocks)
            position_var = ctk.StringVar(value=str(i+1))
            position_values = [str(j+1) for j in range(len(self.task_blocks))]
            position_menu = ctk.CTkOptionMenu(
                inner_frame,
                variable=position_var,
                values=position_values,
                width=70,
                height=38,
                fg_color="#FFFFFF",
                button_color="#FFFFFF",
                button_hover_color="#FBFBFB",
                dropdown_fg_color="#FFFFFF",
                dropdown_hover_color="#F0F9FF",
                dropdown_text_color=self.text_dark,
                font=("SF Pro Display", 16),
                text_color="black",
                dynamic_resizing=False
            )
            position_menu.pack(side="right", padx=(0, 10))  # Moved to right side
            
            # Store the position entry for later access (removed selection variables)
            self.position_entries.append({
                'var': position_var,
                'menu': position_menu,
                'index': i
            })
            
            # Task number badge
            number_badge = ctk.CTkLabel(
                inner_frame,
                text=f"Task {i+1}",
                font=("SF Pro Display", 16, "bold"),
                text_color="#272727",
                fg_color="#F4FBF9",
                corner_radius=18,
                width=90,
                height=38
            )
            number_badge.pack(side="left", padx=(5, 15))
            
            # Task title
            title_label = ctk.CTkLabel(
                inner_frame,
                text=title_line,
                font=("SF Pro Display", 16),
                text_color=self.text_dark,
                anchor="w"
            )
            title_label.pack(side="left", fill="x", expand=True, padx=(0, 15))
            
            # Task info - only showing timeline, budget removed
            if task_block.timeline:
                info_text = f"Timeline: {task_block.timeline} weeks"
                info_label = ctk.CTkLabel(
                    inner_frame,
                    text=info_text,
                    font=("SF Pro Display", 14),
                    text_color=self.text_light,
                    anchor="e"
                )
                info_label.pack(side="right", padx=(0, 15))  # Adjusted padding to make room for position dropdown
            
            # Store task item data
            self.rearrange_task_items.append({
                'frame': item_frame,
                'index': i,
                'task_block': task_block,
                'title': title_line,
                'position_var': position_var
            })
            
            # Add hover effect
            def on_hover_enter(e, bf=border_frame, cf=content_frame):
                bf.configure(fg_color="#FFFFFF")
                cf.configure(fg_color="#FFFFFF")
            
            def on_hover_leave(e, bf=border_frame, cf=content_frame):
                bf.configure(fg_color="#FFFFFF")
                cf.configure(fg_color="white")
            
            # Bind hover events
            for widget in [item_frame, border_frame, content_frame, inner_frame]:
                widget.bind("<Enter>", on_hover_enter)
                widget.bind("<Leave>", on_hover_leave)

    def _validate_task_order(self, task_list_frame):
        """Validate and visualize the new task order"""
        # Get all positions
        positions = []
        for entry in self.position_entries:
            try:
                pos = int(entry['var'].get())
                if pos < 1 or pos > len(self.task_blocks):
                    messagebox.showerror("Invalid Position", f"Position must be between 1 and {len(self.task_blocks)}.")
                    return False
                positions.append(pos)
            except ValueError:
                messagebox.showerror("Invalid Position", "Position must be a number.")
                return False
        
        # Check for duplicates
        if len(set(positions)) != len(positions):
            messagebox.showerror("Duplicate Positions", "Each task must have a unique position number.")
            return False
        
        # Highlight the new order
        for i, item in enumerate(self.rearrange_task_items):
            new_pos = int(item['position_var'].get())
            frame = item['frame']
            
            # Find all child frames
            for child in frame.winfo_children():
                if isinstance(child, ctk.CTkFrame):
                    # Set color based on whether position changed
                    if new_pos != i + 1:
                        child.configure(fg_color="#10B981")  # Success color for changed items
                    else:
                        child.configure(fg_color="#E5E7EB")  # Default color for unchanged
        
        # Show success message
        self._show_quick_success_message("Order validated successfully")
        return True

    def _apply_manual_task_reorder(self, rearrange_window):
        """Apply the manually set task order"""
        try:
            # Validate the order first
            if not self._validate_task_order(None):
                return
            
            # Create a new ordered list of task blocks
            new_task_blocks = [None] * len(self.task_blocks)
            
            # Place each task in its new position
            for item in self.rearrange_task_items:
                new_pos = int(item['position_var'].get()) - 1  # Convert to 0-based index
                new_task_blocks[new_pos] = item['task_block']
            
            # Update the main task_blocks list
            self.task_blocks = new_task_blocks
            
            # Renumber the tasks to match their new order
            self._renumber_tasks()
            
            # Rebuild task labels and update UI
            self.rebuild_task_labels()
            
            # Update task selection to Task 1 if available
            if self.task_blocks:
                self.task_var.set("Task 1")
            else:
                self.task_var.set("Objective")
            self.update_versions()
            
            # Show success message
            self._show_quick_success_message("Task order updated successfully")
            
            # Close the rearrange window
            rearrange_window.destroy()
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to apply task reordering: {str(e)}")

    def _reset_manual_task_order(self, task_list_frame):
        """Reset tasks to their original order in the manual ordering interface"""
        # Reset all position values to match original indices
        for entry in self.position_entries:
            original_index = entry['index']
            entry['var'].set(str(original_index + 1))
        
        # Recreate the visual list to show original order
        self._create_manual_order_items(task_list_frame)
        
        # Show success message
        self._show_quick_success_message("Order reset to original")

    def create_compact_section_header(self, parent, title, row, full_width=True):
        """Create a compact section header"""
        header_frame = ctk.CTkFrame(parent, fg_color="transparent", height=35)
        header_frame.grid(row=row, column=0, columnspan=3, sticky="ew", pady=(20, 10))
        header_frame.grid_propagate(False)

        # Accent line - conditional width based on full_width parameter
        if full_width:
            # Full width line for right side sections
            accent_line = ctk.CTkFrame(header_frame, fg_color="#1E40AF", height=2, corner_radius=1)
            accent_line.pack(fill="x", side="top")
        else:
            # Fixed width line for left side sections
            accent_line = ctk.CTkFrame(header_frame, fg_color="#1E40AF", height=2, corner_radius=1, width=450)
            accent_line.pack(side="top", anchor="w")

        # Title
        title_label = ctk.CTkLabel(
            header_frame,
            text=title,
            font=("SF Pro Display", 16, "bold"),
            text_color=self.text_dark
        )
        title_label.pack(side="left", pady=(8, 0))
        


    def create_compact_form_row(self, parent, label_text, entry_attr, row, required=False, width=300, fixed_width=False):
        """Create a compact form row"""
        # Ensure row is a valid number
        if row is None:
            row = 0
            
        # Configure parent columns for proper stretching only if not fixed width
        if not fixed_width:
            parent.columnconfigure(1, weight=1)
        
        # Label - CHANGED: Use black text instead of red for required fields
        ctk.CTkLabel(
            parent,
            text=label_text,
            font=("SF Pro Display", 12, "bold"),
            text_color=self.text_dark  # Changed from conditional color to always black
        ).grid(row=row, column=0, sticky="w", pady=8)

        # Entry field - use sticky="w" for fixed width, "ew" for stretching
        entry = ModernEntry(parent, width=width, height=35)
        if fixed_width:
            entry.grid(row=row, column=1, sticky="w", pady=8, padx=(10, 0))
        else:
            entry.grid(row=row, column=1, sticky="ew", pady=8, padx=(10, 0))
        
        # Special handling for date entry
        if entry_attr == "date_entry":
            entry.insert(0, date.today().strftime("%m-%d-%Y"))
        
        # Add event handler to clear error highlighting when user types
        entry.bind("<KeyRelease>", lambda e: self._clear_field_error_on_change(entry_attr))
        
        setattr(self, entry_attr, entry)
        return row + 1

    def create_compact_dropdown_row(self, parent, label_text, var_attr, row, values, required=True, width=300, fixed_width=False):
        """Create a compact dropdown row"""
        # Always configure parent columns for proper stretching when not fixed width
        if not fixed_width:
            parent.columnconfigure(1, weight=1, minsize=width)
        
        # Label - CHANGED: Use black text instead of red for required fields
        ctk.CTkLabel(
            parent,
            text=label_text,
            font=("SF Pro Display", 12, "bold"),
            text_color=self.text_dark  # Changed from conditional color to always black
        ).grid(row=row, column=0, sticky="w", pady=8)

        # Variable and dropdown
        var = ctk.StringVar(value=values[0])
        setattr(self, var_attr, var)
        
        # Add trace to clear error highlighting when selection changes
        var.trace_add("write", lambda *args: self._clear_dropdown_error_on_change(var_attr))

        if fixed_width:
            # Fixed width behavior - REMOVE the color parameters to use defaults
            dropdown = ModernOptionMenu(
                parent,
                variable=var,
                values=values,
                width=width,
                height=35
            )
            dropdown.grid(row=row, column=1, sticky="w", pady=8, padx=(10, 0))
        else:
            # Stretching behavior - REMOVE the color parameters to use defaults
            dropdown = ModernOptionMenu(
                parent,
                variable=var,
                values=values,
                height=35
                # No width parameter for stretching!
            )
            dropdown.grid(row=row, column=1, sticky="ew", pady=8, padx=(10, 0))
        
        if var_attr == "proposal_type_var":
            self.proposal_type_menu = dropdown
        elif var_attr == "writer_var":
            self.writer_dropdown = dropdown
        elif var_attr == "template_var":
            self.template_dropdown = dropdown

        return row + 1



    def create_compact_dual_entry_row(self, parent, label1, entry1_attr, label2, entry2_attr, row, width=140, fixed_width=False):
        """Create a compact row with two entries side by side"""
        # First entry label - CHANGED: Use black text instead of red
        ctk.CTkLabel(
            parent,
            text=label1,
            font=("SF Pro Display", 12, "bold"),
            text_color=self.text_dark  # Changed from danger_color to text_dark
        ).grid(row=row, column=0, sticky="w", pady=8)

        # Container for the dual entries
        dual_frame = ctk.CTkFrame(parent, fg_color="transparent")
        if fixed_width:
            dual_frame.grid(row=row, column=1, sticky="w", pady=8, padx=(10, 0))
            # Use pack for fixed width
            entry1 = ModernEntry(dual_frame, width=width, height=35)
            entry1.pack(side="left")
            setattr(self, entry1_attr, entry1)

            ctk.CTkLabel(
                dual_frame,
                text=label2 + ":",
                font=("SF Pro Display", 12, "bold"),
                text_color=self.text_dark
            ).pack(side="left", padx=(15, 8))

            entry2 = ModernEntry(dual_frame, width=width, height=35)
            entry2.pack(side="left")
            
            # Special handling for date entry
            if entry2_attr == "date_entry":
                entry2.insert(0, date.today().strftime("%m-%d-%Y"))
                
            setattr(self, entry2_attr, entry2)
        else:
            dual_frame.grid(row=row, column=1, sticky="ew", pady=8, padx=(10, 0))
            # Use grid for stretching - configure columns
            dual_frame.columnconfigure(0, weight=1)  # First entry can expand
            dual_frame.columnconfigure(2, weight=1)  # Second entry can expand
            
            entry1 = ModernEntry(dual_frame, width=width, height=35)
            entry1.grid(row=0, column=0, sticky="ew", padx=(0, 8))
            setattr(self, entry1_attr, entry1)

            ctk.CTkLabel(
                dual_frame,
                text=label2 + ":",
                font=("SF Pro Display", 12, "bold"),
                text_color=self.text_dark
            ).grid(row=0, column=1, padx=(8, 8))

            entry2 = ModernEntry(dual_frame, width=width, height=35)
            entry2.grid(row=0, column=2, sticky="ew")
            
            # Special handling for date entry
            if entry2_attr == "date_entry":
                entry2.insert(0, date.today().strftime("%m-%d-%Y"))
                
            setattr(self, entry2_attr, entry2)

        return row + 1

    def create_section_header(self, parent, title, row):
        """Create a modern section header with gradient accent"""
        header_frame = ctk.CTkFrame(parent, fg_color="transparent", height=50)
        header_frame.grid(row=row, column=0, columnspan=3, sticky="ew", pady=(30, 15))
        header_frame.grid_propagate(False)

        # Accent line
        accent_line = ctk.CTkFrame(header_frame, fg_color=self.primary_color, height=3, corner_radius=2)
        accent_line.pack(fill="x", side="top")

        # Title
        ctk.CTkLabel(
            header_frame,
            text=title,
            font=self.heading_font,
            text_color=self.text_dark
        ).pack(side="left", pady=(10, 0))
        







        







    def preview_repository_task(self, task_id, header, body, fmv=None):
        """Preview and edit a task from the repository"""
        # Create preview window
        preview_window = ctk.CTkToplevel(self.root)
        preview_window.transient(self.root)
        preview_window.attributes('-topmost', True)
        preview_window.grab_set()
        preview_window.title(f"Preview & Edit: {header}")
        preview_window.geometry("1100x900")
        preview_window.configure(fg_color="#F8FAFC")
        
        # Center the window on screen
        preview_window.update_idletasks()
        window_width = 1100
        window_height = 900
        screen_width = preview_window.winfo_screenwidth()
        screen_height = preview_window.winfo_screenheight()
        center_x = int(screen_width/2 - window_width/2)
        center_y = int(screen_height/2 - window_height/2)
        preview_window.geometry(f"{window_width}x{window_height}+{center_x}+{center_y}")

        # Header
        header_frame = ModernCard(preview_window, fg_color="white", corner_radius=15)
        header_frame.pack(fill="x", padx=20, pady=20)

        # Title (editable)
        ctk.CTkLabel(
            header_frame,
            text="📝 Task Title:",
            font=("SF Pro Display", 14, "bold"),
            text_color=self.text_dark
        ).pack(anchor="w", padx=20, pady=(15, 5))

        title_entry = ModernEntry(
            header_frame,
            width=980,
            height=60,
            font=("SF Pro Display", 16, "bold")
        )
        title_entry.pack(padx=20, pady=(0, 10))
        title_entry.insert(0, header)

        # FMV section (if applicable)
        if fmv:
            fmv_frame = ctk.CTkFrame(header_frame, fg_color="#F0F9FF", corner_radius=10)
            fmv_frame.pack(fill="x", padx=20, pady=(0, 15))
            
            ctk.CTkLabel(
                fmv_frame,
                text="Fair Market Value (FMV):",
                font=("SF Pro Display", 12, "bold"),
                text_color=self.text_dark
            ).pack(anchor="w", padx=15, pady=(10, 5))
            
            fmv_entry = ModernEntry(
                fmv_frame,
                width=300,
                height=35
            )
            fmv_entry.pack(anchor="w", padx=15, pady=(0, 10))
            fmv_entry.insert(0, fmv)
        else:
            fmv_entry = None

        # Mode selector
        mode_var = ctk.StringVar(value="Preview Mode")
        mode_frame = ctk.CTkFrame(header_frame, fg_color="transparent")
        mode_frame.pack(pady=(0, 15))

        ctk.CTkSegmentedButton(
            mode_frame,
            values=["Preview Mode", "Edit Mode"],
            variable=mode_var,
            command=lambda m: switch_preview_mode(m),
            selected_color=self.primary_color,
            selected_hover_color="#1D4ED8"
        ).pack()

        # Content section
        content_frame = ModernCard(preview_window, fg_color="white", corner_radius=15)
        content_frame.pack(fill="both", expand=True, padx=20, pady=(0, 20))

        ctk.CTkLabel(
            content_frame,
            text="📄 Task Content:",
            font=("SF Pro Display", 14, "bold"),
            text_color=self.text_dark
        ).pack(anchor="w", padx=20, pady=(15, 5))

        content_text = ctk.CTkTextbox(
            content_frame,
            font=("SF Pro Display", 14),
            wrap="word",
            corner_radius=10
        )
        content_text.pack(fill="both", expand=True, padx=20, pady=(0, 20))
        
        # Function to format and insert text with capitalized words highlighted
        def format_and_insert_text(text_widget, text_content):
            """Format text with specific capitalized words in sky blue"""
            import re
            
            # Clear the text widget
            text_widget.delete("0.0", "end")
            
            # Configure text tags for capitalized content
            text_widget.tag_config("capitalized", foreground="#0EA5E9")
            text_widget.tag_config("normal", foreground="black")
            
            # Find specific capitalized words only
            caps_pattern = r'\b(YEAR|SEARCH|DATABASE|DATE|COMPETITOR|VALUE)\b'
            last_end = 0
            
            for match in re.finditer(caps_pattern, text_content):
                start_pos = match.start()
                end_pos = match.end()
                
                # Insert normal text before the capitalized word
                if start_pos > last_end:
                    normal_text = text_content[last_end:start_pos]
                    text_widget.insert("end", normal_text, "normal")
                
                # Insert the capitalized word with sky blue formatting
                caps_word = match.group(0)
                text_widget.insert("end", caps_word, "capitalized")
                
                last_end = end_pos
            
            # Insert any remaining normal text
            if last_end < len(text_content):
                remaining_text = text_content[last_end:].rstrip()  # Remove trailing whitespace
                if remaining_text:  # Only insert if there's actual content
                    text_widget.insert("end", remaining_text, "normal")
        
        # Insert and format the content
        format_and_insert_text(content_text, body or "No content available")

        # Action buttons frame
        button_frame = ctk.CTkFrame(content_frame, fg_color="transparent")
        button_frame.pack(pady=(0, 20))

        # Save changes button (initially hidden)
        save_changes_btn = ModernButton(
            button_frame,
            text="💾 Save Changes",
            command=lambda: save_task_changes(),
            fg_color=self.success_color,
            hover_color="#059669",
            width=140
        )

        # Copy to proposal button
        copy_btn = ModernButton(
            button_frame,
            text="📋 Copy to Proposal",
            command=lambda: copy_current_content(),
            fg_color=self.primary_color,
            hover_color="#1D4ED8",
            width=160
        )

        # Close button
        close_btn = ModernButton(
            button_frame,
            text="❌ Close",
            command=preview_window.destroy,
            fg_color=self.danger_color,
            hover_color="#DC2626",
            width=100
        )

        def switch_preview_mode(mode):
            """Switch between preview and edit modes"""
            if mode == "Preview Mode":
                # Read-only mode
                content_text.configure(state="disabled")
                title_entry.configure(state="disabled")
                if fmv_entry:
                    fmv_entry.configure(state="disabled")
                
                # Hide save button, show copy and close
                save_changes_btn.pack_forget()
                copy_btn.pack(side="left", padx=10)
                close_btn.pack(side="left", padx=10)
                
            else:  # Edit Mode
                # Editable mode
                content_text.configure(state="normal")
                title_entry.configure(state="normal")
                if fmv_entry:
                    fmv_entry.configure(state="normal")
                
                # Show all buttons
                save_changes_btn.pack(side="left", padx=10)
                copy_btn.pack(side="left", padx=10)
                close_btn.pack(side="left", padx=10)

        def save_task_changes():
            """Save the edited task back to the database"""
            try:
                import sqlite3
                
                # Get the edited content
                new_title = title_entry.get().strip()
                new_content = content_text.get("0.0", "end-1c").strip()
                new_fmv = fmv_entry.get().strip() if fmv_entry else None
                
                if not new_title or not new_content:
                    messagebox.showwarning("Warning", "Title and content cannot be empty.")
                    return
                
                # Parse task_id to determine what to update
                db_path = DB_PATH
                try:
                    if not os.path.exists(db_path):
                        messagebox.showerror("Error", f"Database file not found at {db_path}")
                        return
                    
                    conn = sqlite3.connect(db_path)
                    cur = conn.cursor()
                except Exception as e:
                    messagebox.showerror("Error", f"Error connecting to database: {e}")
                    return
                
                if task_id.startswith("obj_"):
                    # Update objective
                    version = task_id.split("_")[1]
                    cur.execute("""
                        UPDATE project_data 
                        SET header = ?, body = ? 
                        WHERE type = 'objective' AND version = ?
                    """, (new_title, new_content, version))
                    
                elif task_id.startswith("task_"):
                    # Update task
                    parts = task_id.split("_")
                    task_number = parts[1]
                    version = parts[2]
                    
                    if new_fmv is not None:
                        cur.execute("""
                            UPDATE project_data 
                            SET header = ?, body = ?, fmv = ? 
                            WHERE type = 'task' AND task_number = ? AND version = ?
                        """, (new_title, new_content, new_fmv, task_number, version))
                    else:
                        cur.execute("""
                            UPDATE project_data 
                            SET header = ?, body = ? 
                            WHERE type = 'task' AND task_number = ? AND version = ?
                        """, (new_title, new_content, task_number, version))
                
                conn.commit()
                conn.close()
                
                # Create a custom success dialog that stays on top
                success_dialog = ctk.CTkToplevel(preview_window)
                success_dialog.transient(preview_window)
                success_dialog.attributes('-topmost', True)
                success_dialog.grab_set()
                success_dialog.title("Success")
                success_dialog.geometry("400x200")
                success_dialog.configure(fg_color="#F8FAFC")
                success_dialog.resizable(False, False)
                
                # Center the success dialog
                success_dialog.update_idletasks()
                dialog_width = 400
                dialog_height = 200
                screen_width = success_dialog.winfo_screenwidth()
                screen_height = success_dialog.winfo_screenheight()
                center_x = int(screen_width/2 - dialog_width/2)
                center_y = int(screen_height/2 - dialog_height/2)
                success_dialog.geometry(f"{dialog_width}x{dialog_height}+{center_x}+{center_y}")
                
                # Success dialog content
                content_frame = ctk.CTkFrame(success_dialog, fg_color="white", corner_radius=15)
                content_frame.pack(fill="both", expand=True, padx=20, pady=20)
                
                # Success icon and message
                ctk.CTkLabel(
                    content_frame,
                    text="✅",
                    font=("SF Pro Display", 40),
                    text_color=self.success_color
                ).pack(pady=(20, 10))
                
                ctk.CTkLabel(
                    content_frame,
                    text="Task Saved Successfully!",
                    font=("SF Pro Display", 18, "bold"),
                    text_color=self.text_dark
                ).pack(pady=(0, 10))
                
                ctk.CTkLabel(
                    content_frame,
                    text="Your changes have been saved to the database.",
                    font=("SF Pro Display", 14),
                    text_color=self.text_light
                ).pack(pady=(0, 20))
                
                # OK button
                ok_btn = ctk.CTkButton(
                    content_frame,
                    text="OK",
                    command=success_dialog.destroy,
                    fg_color=self.success_color,
                    hover_color="#059669",
                    width=100,
                    height=35
                )
                ok_btn.pack(pady=(0, 20))
                
                # Auto-close after 3 seconds or when OK is clicked
                def auto_close():
                    if success_dialog.winfo_exists():
                        success_dialog.destroy()
                
                success_dialog.after(3000, auto_close)  # Auto-close after 3 seconds
                
                # Wait for the dialog to close, then switch back to preview mode
                success_dialog.wait_window()
                
                # Switch back to preview mode
                mode_var.set("Preview Mode")
                switch_preview_mode("Preview Mode")
                
            except Exception as e:
                # Also ensure error dialogs stay on top
                error_dialog = ctk.CTkToplevel(preview_window)
                error_dialog.transient(preview_window)
                error_dialog.attributes('-topmost', True)
                error_dialog.grab_set()
                error_dialog.title("Error")
                error_dialog.geometry("450x250")
                error_dialog.configure(fg_color="#F8FAFC")
                error_dialog.resizable(False, False)
                
                # Center the error dialog
                error_dialog.update_idletasks()
                dialog_width = 450
                dialog_height = 250
                screen_width = error_dialog.winfo_screenwidth()
                screen_height = error_dialog.winfo_screenheight()
                center_x = int(screen_width/2 - dialog_width/2)
                center_y = int(screen_height/2 - dialog_height/2)
                error_dialog.geometry(f"{dialog_width}x{dialog_height}+{center_x}+{center_y}")
                
                # Error dialog content
                content_frame = ctk.CTkFrame(error_dialog, fg_color="white", corner_radius=15)
                content_frame.pack(fill="both", expand=True, padx=20, pady=20)
                
                # Error icon and message
                ctk.CTkLabel(
                    content_frame,
                    text="❌",
                    font=("SF Pro Display", 40),
                    text_color=self.danger_color
                ).pack(pady=(20, 10))
                
                ctk.CTkLabel(
                    content_frame,
                    text="Error Saving Changes",
                    font=("SF Pro Display", 18, "bold"),
                    text_color=self.text_dark
                ).pack(pady=(0, 10))
                
                ctk.CTkLabel(
                    content_frame,
                    text=f"Failed to save changes:\n{str(e)}",
                    font=("SF Pro Display", 12),
                    text_color=self.text_light,
                    wraplength=400
                ).pack(pady=(0, 20))
                
                # OK button
                ctk.CTkButton(
                    content_frame,
                    text="OK",
                    command=error_dialog.destroy,
                    fg_color=self.danger_color,
                    hover_color="#DC2626",
                    width=100,
                    height=35
                ).pack(pady=(0, 20))

        def copy_current_content():
            """Copy the current (possibly edited) content to proposal"""
            current_title = title_entry.get().strip()
            current_content = content_text.get("0.0", "end-1c").strip()
            
            if not current_title or not current_content:
                messagebox.showwarning("Warning", "Cannot copy empty content.")
                return
            
            # Close preview window and call the copy function
            preview_window.destroy()
            self.copy_task_to_proposal(task_id, current_title, current_content)

        # Initialize in preview mode
        switch_preview_mode(mode_var.get())
        
    def copy_task_to_proposal(self, task_id, header, body):
        """Copy a task from repository to current proposal with user-specified task assignment"""
        # Check if this is an objective
        is_objective = task_id.startswith("obj_")
        
        if is_objective:
            # Special handling for objectives
            # Standardize placeholders in header and body
            standardized_header = header
            standardized_body = body
            
            # Standardize Client placeholders using unique temporary placeholders
            for placeholder in ["[Client]", "[CLIENT]"]:
                standardized_header = standardized_header.replace(placeholder, "CLIENT_PLACEHOLDER")
                standardized_body = standardized_body.replace(placeholder, "CLIENT_PLACEHOLDER")
                
            # Standardize Treatment placeholders using unique temporary placeholders
            for placeholder in ["[Treatment]", "[TREATMENT]", "Treatment", "treatment"]:
                standardized_header = standardized_header.replace(placeholder, "TREATMENT_PLACEHOLDER")
                standardized_body = standardized_body.replace(placeholder, "TREATMENT_PLACEHOLDER")
                
            # Standardize Indication placeholders using unique temporary placeholders
            for placeholder in ["[Indication]", "[INDICATION]", "Indication", "indication"]:
                standardized_header = standardized_header.replace(placeholder, "INDICATION_PLACEHOLDER")
                standardized_body = standardized_body.replace(placeholder, "INDICATION_PLACEHOLDER")
            
            # Add as a new version of objective
            if not self.objectives_titles or not self.objectives_titles[0]:
                self.objectives_titles = [[standardized_header]]
                self.objectives_versions = [[standardized_body]]
            else:
                self.objectives_titles[0].append(standardized_header)
                self.objectives_versions[0].append(standardized_body)
            
            # Set as the current version
            new_version_idx = len(self.objectives_titles[0]) - 1
            self.last_objective_version = new_version_idx
            self.version_var.set(str(new_version_idx))
            
            # Update UI
            self.update_versions()
            
            # Show success message
            messagebox.showinfo("Success", f"Added '{standardized_header}' as a new objective version!")
            return
        
        # Regular task handling - Create a modern dialog window - INCREASED SIZE FURTHER
        dialog = ctk.CTkToplevel(self.root)
        dialog.transient(self.root)
        dialog.attributes('-topmost', True)
        dialog.grab_set()
        dialog.title("Assign Task")
        dialog.geometry("700x550")  # Increased further to ensure buttons are visible
        dialog.configure(fg_color="#F8FAFC")
        dialog.resizable(True, True)  # Allow resizing in case content is still too large
        dialog.minsize(700, 550)  # Set minimum size
        
        # Center the dialog - UPDATED FOR NEW SIZE
        dialog.update_idletasks()
        window_width = 700
        window_height = 550
        screen_width = dialog.winfo_screenwidth()
        screen_height = dialog.winfo_screenheight()
        center_x = int(screen_width/2 - window_width/2)
        center_y = int(screen_height/2 - window_height/2)
        dialog.geometry(f"{window_width}x{window_height}+{center_x}+{center_y}")
        
        result = {"action": None, "task_index": None}
        
        # Header
        header_frame = ctk.CTkFrame(dialog, fg_color="white", corner_radius=15)
        header_frame.pack(fill="x", padx=20, pady=(20, 10))
        
        ctk.CTkLabel(
            header_frame,
            text="📋 Assign Task to Proposal",
            font=("SF Pro Display", 20, "bold"),  # Increased font size
            text_color=self.text_dark
        ).pack(pady=15)
        
        ctk.CTkLabel(
            header_frame,
            text=f"Task: {header}",
            font=("SF Pro Display", 15),  # Increased font size
            text_color=self.text_light,
            wraplength=580  # Increased wrap length
        ).pack(pady=(0, 15))
        
        # Content frame - ENSURE PROPER SIZING
        content_frame = ctk.CTkFrame(dialog, fg_color="white", corner_radius=15)
        content_frame.pack(fill="both", expand=True, padx=20, pady=10)
        
        # Make content scrollable if needed
        scrollable_content = ctk.CTkScrollableFrame(content_frame, fg_color="transparent")
        scrollable_content.pack(fill="both", expand=True, padx=10, pady=10)
        
        # Instructions
        ctk.CTkLabel(
            scrollable_content,
            text="Choose how to add this task:",
            font=("SF Pro Display", 16, "bold"),  # Increased font size
            text_color=self.text_dark
        ).pack(pady=(10, 15))
        
        # Options frame - INCREASED SIZE
        options_frame = ctk.CTkFrame(scrollable_content, fg_color="transparent")
        options_frame.pack(pady=15, fill="x", padx=10)
        
        action_var = ctk.StringVar(value="new")
        
        # Option 1: Create new task - LARGER
        new_task_frame = ctk.CTkFrame(options_frame, fg_color="#F0F9FF", corner_radius=12, height=60)
        new_task_frame.pack(fill="x", pady=8)
        new_task_frame.pack_propagate(False)
        
        ctk.CTkRadioButton(
            new_task_frame,
            text="➕ Create as new task",
            variable=action_var,
            value="new",
            font=("SF Pro Display", 15, "bold"),  # Increased font size
            radiobutton_width=22,  # Larger radio button
            radiobutton_height=22
        ).pack(anchor="w", padx=20, pady=15)
        
        # Option 2: Replace existing task - LARGER
        if len(self.task_blocks) > 0:
            replace_task_frame = ctk.CTkFrame(options_frame, fg_color="#FEF3F2", corner_radius=12)
            replace_task_frame.pack(fill="x", pady=8)
            
            replace_radio = ctk.CTkRadioButton(
                replace_task_frame,
                text="🔄 Replace existing task:",
                variable=action_var,
                value="replace",
                font=("SF Pro Display", 15, "bold"),  # Increased font size
                radiobutton_width=22,  # Larger radio button
                radiobutton_height=22
            )
            replace_radio.pack(anchor="w", padx=20, pady=(15, 10))
            
            # Dropdown for existing tasks - LARGER
            task_options = [f"Task {i+1}" for i in range(len(self.task_blocks))]
            task_var = ctk.StringVar(value=task_options[0] if task_options else "")
            
            task_dropdown = ctk.CTkOptionMenu(
                replace_task_frame,
                variable=task_var,
                values=task_options,
                fg_color=self.primary_color,
                button_color=self.primary_color,
                text_color="white",
                width=300,  # Increased width
                height=40,  # Increased height
                font=("SF Pro Display", 14)  # Larger font
            )
            task_dropdown.pack(padx=35, pady=(0, 15))
            
            def on_replace_selected():
                action_var.set("replace")
                
            task_dropdown.configure(command=lambda x: on_replace_selected())
        else:
            task_var = ctk.StringVar(value="")
        
        # Buttons frame - ENSURE VISIBILITY AT BOTTOM
        button_frame = ctk.CTkFrame(scrollable_content, fg_color="transparent")
        button_frame.pack(pady=30, side="bottom")  # Use side="bottom" to ensure it's at the bottom
        
        def apply_task():
            action = action_var.get()
            
            if action == "new":
                # Create new task
                try:
                    new_task_number = len(self.task_blocks) + 1
                    task_title_with_number = f"Task {new_task_number}: {header}"
                    
                    new_block = TaskBlock(
                        version_titles=[task_title_with_number],
                        version_bodies=[body], 
                        version_fmvs=[""]
                    )
                    self.task_blocks.append(new_block)
                    self.rebuild_task_labels()
                    
                    result["action"] = "new"
                    result["task_index"] = new_task_number
                    
                    # Custom success dialog that stays on top
                    show_success_dialog(f"'{header}' has been added as Task {new_task_number} to your proposal!", dialog)
                    
                except Exception as e:
                    show_error_dialog(f"Failed to add task: {str(e)}", dialog)
                    
            elif action == "replace" and len(self.task_blocks) > 0:
                # Replace existing task
                try:
                    selected_task = task_var.get()
                    task_index = int(selected_task.split()[-1]) - 1  # Extract task number
                    task_number = task_index + 1  # Convert back to 1-based numbering
                    
                    # Add task number prefix to the header
                    task_title_with_number = f"Task {task_number}: {header}"
                    
                    # Replace the task block directly without confirmation
                    self.task_blocks[task_index] = TaskBlock(
                        version_titles=[task_title_with_number],
                        version_bodies=[body], 
                        version_fmvs=[""]
                    )
                    self.rebuild_task_labels()
                    
                    result["action"] = "replace"
                    result["task_index"] = task_number
                    
                    show_success_dialog(f"'{header}' has replaced {selected_task} in your proposal!", dialog)
                        
                except Exception as e:
                    show_error_dialog(f"Failed to replace task: {str(e)}", dialog)
        
        def cancel_dialog():
            dialog.destroy()
        
        def show_success_dialog(message, parent_window):
            """Show a custom success dialog that stays on top"""
            success_dialog = ctk.CTkToplevel(parent_window)
            success_dialog.transient(parent_window)
            success_dialog.attributes('-topmost', True)
            success_dialog.grab_set()
            success_dialog.title("Success")
            success_dialog.geometry("600x300")  # Increased from 500x250 to 600x300
            success_dialog.configure(fg_color="#F8FAFC")
            success_dialog.resizable(False, False)
            
            # Center the dialog
            success_dialog.update_idletasks()
            dialog_width = 600  # Updated to match new width
            dialog_height = 300  # Updated to match new height
            screen_width = success_dialog.winfo_screenwidth()
            screen_height = success_dialog.winfo_screenheight()
            center_x = int(screen_width/2 - dialog_width/2)
            center_y = int(screen_height/2 - dialog_height/2)
            success_dialog.geometry(f"{dialog_width}x{dialog_height}+{center_x}+{center_y}")
            
            # Success dialog content
            content_frame = ctk.CTkFrame(success_dialog, fg_color="white", corner_radius=15)
            content_frame.pack(fill="both", expand=True, padx=20, pady=20)
            
            ctk.CTkLabel(
                content_frame,
                text="✅",
                font=("SF Pro Display", 50),
                text_color=self.success_color
            ).pack(pady=(20, 10))
            
            ctk.CTkLabel(
                content_frame,
                text="Task Applied Successfully!",
                font=("SF Pro Display", 18, "bold"),
                text_color=self.text_dark
            ).pack(pady=(0, 10))
            
            ctk.CTkLabel(
                content_frame,
                text=message,
                font=("SF Pro Display", 14),
                text_color=self.text_light,
                wraplength=450
            ).pack(pady=(0, 20))
            
            def close_and_parent():
                success_dialog.destroy()
                parent_window.destroy()
            
            ctk.CTkButton(
                content_frame,
                text="OK",
                command=close_and_parent,
                fg_color=self.success_color,
                hover_color="#059669",
                width=150,  # Increased from 150 to 200
                height=45,  # Increased from 45 to 50
                font=("SF Pro Display", 14, "bold")  # Increased font size from 14 to 16
            ).pack(pady=(0, 20))
        
        def show_error_dialog(message, parent_window):
            """Show a custom error dialog that stays on top"""
            error_dialog = ctk.CTkToplevel(parent_window)
            error_dialog.transient(parent_window)
            error_dialog.attributes('-topmost', True)
            error_dialog.grab_set()
            error_dialog.title("Error")
            error_dialog.geometry("500x250")
            error_dialog.configure(fg_color="#F8FAFC")
            error_dialog.resizable(False, False)
            
            # Center the dialog
            error_dialog.update_idletasks()
            dialog_width = 500
            dialog_height = 250
            screen_width = error_dialog.winfo_screenwidth()
            screen_height = error_dialog.winfo_screenheight()
            center_x = int(screen_width/2 - dialog_width/2)
            center_y = int(screen_height/2 - dialog_height/2)
            error_dialog.geometry(f"{dialog_width}x{dialog_height}+{center_x}+{center_y}")
            
            # Error dialog content
            content_frame = ctk.CTkFrame(error_dialog, fg_color="white", corner_radius=15)
            content_frame.pack(fill="both", expand=True, padx=20, pady=20)
            
            ctk.CTkLabel(
                content_frame,
                text="❌",
                font=("SF Pro Display", 50),
                text_color=self.danger_color
            ).pack(pady=(20, 10))
            
            ctk.CTkLabel(
                content_frame,
                text="Error",
                font=("SF Pro Display", 18, "bold"),
                text_color=self.text_dark
            ).pack(pady=(0, 10))
            
            ctk.CTkLabel(
                content_frame,
                text=message,
                font=("SF Pro Display", 14),
                text_color=self.text_light,
                wraplength=450
            ).pack(pady=(0, 20))
            
            ctk.CTkButton(
                content_frame,
                text="OK",
                command=error_dialog.destroy,
                fg_color=self.danger_color,
                hover_color="#DC2626",
                width=120,
                height=40,
                font=("SF Pro Display", 14, "bold")
            ).pack(pady=(0, 20))
        
        def show_confirmation_dialog(message, parent_window):
            """Show a custom confirmation dialog that stays on top"""
            confirm_dialog = ctk.CTkToplevel(parent_window)
            confirm_dialog.transient(parent_window)
            confirm_dialog.attributes('-topmost', True)
            confirm_dialog.grab_set()
            confirm_dialog.title("Confirm")
            confirm_dialog.geometry("500x300")  # Increased height from 250 to 300
            confirm_dialog.configure(fg_color="#F8FAFC")
            confirm_dialog.resizable(False, False)
            
            # Center the dialog
            confirm_dialog.update_idletasks()
            dialog_width = 500
            dialog_height = 300  # Updated to match new height
            screen_width = confirm_dialog.winfo_screenwidth()
            screen_height = confirm_dialog.winfo_screenheight()
            center_x = int(screen_width/2 - dialog_width/2)
            center_y = int(screen_height/2 - dialog_height/2)
            confirm_dialog.geometry(f"{dialog_width}x{dialog_height}+{center_x}+{center_y}")
            
            result = {"confirmed": False}
            
            # Confirmation dialog content
            content_frame = ctk.CTkFrame(confirm_dialog, fg_color="white", corner_radius=15)
            content_frame.pack(fill="both", expand=True, padx=20, pady=20)
            
            ctk.CTkLabel(
                content_frame,
                text="⚠️",
                font=("SF Pro Display", 50),
                text_color=self.warning_color
            ).pack(pady=(20, 10))
            
            ctk.CTkLabel(
                content_frame,
                text="Confirm Replacement",
                font=("SF Pro Display", 18, "bold"),
                text_color=self.text_dark
            ).pack(pady=(0, 10))
            
            ctk.CTkLabel(
                content_frame,
                text=message,
                font=("SF Pro Display", 14),
                text_color=self.text_light,
                wraplength=450
            ).pack(pady=(0, 20))
            
            button_frame = ctk.CTkFrame(content_frame, fg_color="transparent")
            button_frame.pack(pady=(0, 20))
            
            def confirm_yes():
                result["confirmed"] = True
                confirm_dialog.destroy()
            
            def confirm_no():
                result["confirmed"] = False
                confirm_dialog.destroy()
            
            ctk.CTkButton(
                button_frame,
                text="Yes",
                command=confirm_yes,
                fg_color=self.success_color,
                hover_color="#059669",
                width=120,  # Increased from 100 to 120
                height=45   # Increased from 40 to 45
            ).pack(side="left", padx=15)  # Increased padding from 10 to 15
            
            ctk.CTkButton(
                button_frame,
                text="No",
                command=confirm_no,
                fg_color=self.danger_color,
                hover_color="#DC2626",
                width=120,  # Increased from 100 to 120
                height=45   # Increased from 40 to 45
            ).pack(side="left", padx=15)  # Increased padding from 10 to 15
            
            confirm_dialog.wait_window()
            return result["confirmed"]
        
        # Apply button - LARGER
        apply_btn = ctk.CTkButton(
            button_frame,
            text="✅ Apply",
            command=apply_task,
            fg_color=self.success_color,
            hover_color="#059669",
            width=140,  # Increased width
            height=45,  # Increased height
            font=("SF Pro Display", 16, "bold")  # Larger font
        )
        apply_btn.pack(side="left", padx=15)
        
        # Cancel button - LARGER
        cancel_btn = ctk.CTkButton(
            button_frame,
            text="❌ Cancel",
            command=cancel_dialog,
            fg_color=self.danger_color,
            hover_color="#DC2626",
            width=140,  # Increased width
            height=45,  # Increased height
            font=("SF Pro Display", 16, "bold")  # Larger font
        )
        cancel_btn.pack(side="left", padx=15)
        
        # Wait for dialog to close
        dialog.wait_window()
        
        # Update the task management UI if a task was added/replaced
        if result["action"] is not None:
            # Update the task dropdown in the main UI
            self.task_var.set(f"Task {result['task_index']}")
            self.update_versions()    

    def add_task(self):
        """FIXED: Properly initialize new tasks"""
        new_task_number = len(self.task_blocks) + 1
        new_title = f"Task {new_task_number}: New Task"
        default_body = "Enter task details here."
        
        new_block = TaskBlock(
            version_titles=[new_title],
            version_bodies=[default_body], 
            version_fmvs=[""]
        )
        # FIXED: Initialize selected_text properly
        new_block.selected_text = f"{new_title}\n\n{default_body}"
        
        self.task_blocks.append(new_block)
        self.rebuild_task_labels()
        
        # FIXED: Automatically select the new task
        self.task_var.set(f"Task {new_task_number}")
        self.update_versions()    

    def remove_task(self):
        sel_label = self.task_var.get()
        if sel_label.startswith("Task"):
            idx = int(sel_label.split()[1]) - 1
            
            # Show custom confirmation dialog instead of messagebox.askyesno
            def show_confirmation_dialog(message, parent_window):
                """Show a custom confirmation dialog that stays on top"""
                confirm_dialog = ctk.CTkToplevel(parent_window)
                confirm_dialog.transient(parent_window)
                confirm_dialog.attributes('-topmost', True)
                confirm_dialog.grab_set()
                confirm_dialog.title("Confirm")
                confirm_dialog.geometry("500x300")
                confirm_dialog.configure(fg_color="#F8FAFC")
                confirm_dialog.resizable(False, False)
                
                # Center the dialog
                confirm_dialog.update_idletasks()
                dialog_width = 500
                dialog_height = 300
                screen_width = confirm_dialog.winfo_screenwidth()
                screen_height = confirm_dialog.winfo_screenheight()
                center_x = int(screen_width/2 - dialog_width/2)
                center_y = int(screen_height/2 - dialog_height/2)
                confirm_dialog.geometry(f"{dialog_width}x{dialog_height}+{center_x}+{center_y}")
                
                result = {"confirmed": False}
                
                # Confirmation dialog content
                content_frame = ctk.CTkFrame(confirm_dialog, fg_color="white", corner_radius=15)
                content_frame.pack(fill="both", expand=True, padx=20, pady=20)
                
                ctk.CTkLabel(
                    content_frame,
                    text="⚠️",
                    font=("SF Pro Display", 50),
                    text_color=self.warning_color
                ).pack(pady=(20, 10))
                
                ctk.CTkLabel(
                    content_frame,
                    text="Confirm Task Removal",
                    font=("SF Pro Display", 18, "bold"),
                    text_color=self.text_dark
                ).pack(pady=(0, 10))
                
                ctk.CTkLabel(
                    content_frame,
                    text=message,
                    font=("SF Pro Display", 14),
                    text_color=self.text_light,
                    wraplength=450
                ).pack(pady=(0, 20))
                
                button_frame = ctk.CTkFrame(content_frame, fg_color="transparent")
                button_frame.pack(pady=(0, 20))
                
                def confirm_yes():
                    result["confirmed"] = True
                    confirm_dialog.destroy()
                
                def confirm_no():
                    result["confirmed"] = False
                    confirm_dialog.destroy()
                
                ctk.CTkButton(
                    button_frame,
                    text="Yes",
                    command=confirm_yes,
                    fg_color=self.success_color,
                    hover_color="#059669",
                    width=120,
                    height=45
                ).pack(side="left", padx=15)
                
                ctk.CTkButton(
                    button_frame,
                    text="No",
                    command=confirm_no,
                    fg_color=self.danger_color,
                    hover_color="#DC2626",
                    width=120,
                    height=45
                ).pack(side="left", padx=15)
                
                confirm_dialog.wait_window()
                return result["confirmed"]
            
            # Use the custom confirmation dialog
            confirm = show_confirmation_dialog(f"Are you sure you want to remove {sel_label}?", self.root)
            if not confirm:
                return
                
            # Remove the task
            self.task_blocks.pop(idx)
            
            # Renumber the remaining tasks
            self._renumber_tasks()
            
            # Rebuild task labels and update UI
            self.rebuild_task_labels()
            
            # Show success message
            self._show_quick_success_message(f"{sel_label} removed successfully")
        else:
            messagebox.showerror("Error", "Cannot remove Objective. Select a Task to remove.")

    def _renumber_tasks(self):
        """Renumber task titles after a task is removed"""
        for i, task_block in enumerate(self.task_blocks):
            # Get current task number (Task X: ...)
            for j, title in enumerate(task_block.version_titles):
                if ":" in title:
                    task_num_str = title.split(":", 1)[0].strip()
                    if task_num_str.startswith("Task "):
                        # Update the task number in the title
                        new_title = f"Task {i+1}:{title.split(':', 1)[1]}"
                        task_block.version_titles[j] = new_title
                        
                        # Also update selected_text if it starts with the old title
                        if task_block.selected_text.startswith(title):
                            task_block.selected_text = task_block.selected_text.replace(title, new_title, 1)
                else:
                    # If no colon, just replace the entire title if it starts with "Task"
                    if title.startswith("Task "):
                        new_title = f"Task {i+1}"
                        task_block.version_titles[j] = new_title
                        
                        # Also update selected_text if it starts with the old title
                        if task_block.selected_text.startswith(title):
                            task_block.selected_text = task_block.selected_text.replace(title, new_title, 1)

    def _load_proposal_type_data(self, proposal_type):
        """Load objectives and tasks for the selected proposal type"""
        # Check if we need to reload data
        if proposal_type == self.current_proposal_type:
            return  # Data already loaded for this type
        
        # Get the table name for this proposal type
        table_name = self.proposal_type_tables.get(proposal_type)
        if not table_name:
            print(f"Warning: No table mapping found for proposal type '{proposal_type}'")
            return
        
        # Load data from the specific table
        obj_titles, obj_bodies, raw_titles, raw_bodies, raw_fmvs = load_from_proposal_table(self.db_path, table_name)
        
        # Update objectives
        if obj_titles and obj_bodies:
            self.objectives_titles = [obj_titles]
            self.objectives_versions = [obj_bodies]
        else:
            self.objectives_titles = [[]]
            self.objectives_versions = [[]]
        
        # Update task blocks
        self.task_blocks = [
            TaskBlock(titles, bodies, fmvs)
            for titles, bodies, fmvs in zip(raw_titles, raw_bodies, raw_fmvs)
        ]
        
        # Rebuild task labels and update cached text
        self.rebuild_task_labels()
        self.cached_task_text = self._build_cached_text_from_table(table_name)
        
        # Update current proposal type
        self.current_proposal_type = proposal_type
        
        print(f"Loaded data from table: {table_name}")
        print(f"Objectives: {len(obj_titles)}, Tasks: {len(self.task_blocks)}")

    def _update_custom_result_box(self, result_box, text, mode_var):
        result_box.configure(state="normal")
        result_box.delete("0.0", "end")
        result_box.insert("0.0", text)
        mode_var.set("Manual Edit")


        
    def rebuild_task_labels(self):
        self.task_labels = ["Objective"] + [f"Task {i+1}" for i in range(len(self.task_blocks))]
        self.task_menu.configure(values=self.task_labels)

        if self.prev_selection_label not in self.task_labels:
            self.task_var.set("Objective")
        self.update_versions()

    def _on_budget_keyrelease(self, event):
        """Optimized budget field changes with formatting and total update"""
        def execute_budget_update():
            sel_label = self.task_var.get()
            if sel_label == "Objective":
                return  # Don't process budget changes for Objective

            text = self.budget_entry.get()
            if not text.startswith("$"):
                text = "$" + text.lstrip("$")
            numeric_part = text.lstrip("$").replace(",", "")
            digits = "".join(ch for ch in numeric_part if ch.isdigit())
            if digits:
                formatted = f"{int(digits):,}"
            else:
                formatted = ""
            new_text = f"${formatted}"
            if new_text != text:
                self.budget_entry.delete(0, "end")
                self.budget_entry.insert(0, new_text)
            self.budget_entry.icursor(len(new_text))

            # Save the budget immediately to the current task
            if sel_label.startswith("Task"):
                t_idx = int(sel_label.split()[1]) - 1
                if 0 <= t_idx < len(self.task_blocks):
                    self.task_blocks[t_idx].budget = digits if digits else ""

            self.update_total()
            
        # Execute budget update immediately - removed throttling
        execute_budget_update()

    def _on_timeline_change(self, event):
        """Optimized timeline changes handler"""
        def execute_timeline_update():
            sel_label = self.task_var.get()
            if sel_label == "Objective":
                return  # Don't process timeline changes for Objective
                
            if sel_label.startswith("Task"):
                t_idx = int(sel_label.split()[1]) - 1
                if 0 <= t_idx < len(self.task_blocks):
                    self.task_blocks[t_idx].timeline = self.timeline_entry.get().strip()
                
        # Execute timeline update immediately - removed throttling
        execute_timeline_update()

    def _on_optional_change(self):
        """Handle optional task checkbox changes"""
        if not hasattr(self, 'optional_var'):
            return
            
        sel_label = self.task_var.get()
        if sel_label.startswith("Task"):
            idx = int(sel_label.split()[1]) - 1
            if 0 <= idx < len(self.task_blocks):
                self.task_blocks[idx].is_optional = self.optional_var.get()
                # Update total budget display when optional status changes
                self.update_total()


    def update_total(self):
        total = 0
        optional_total = 0
        for block in self.task_blocks:
            # Clean the budget string to extract just the numeric value
            budget_str = str(block.budget).replace("$", "").replace(",", "").strip()
            if budget_str.isdigit():
                if getattr(block, 'is_optional', False):
                    optional_total += int(budget_str)
                else:
                    total += int(budget_str)
        
        formatted = f"{total:,}" if total else "0"
        optional_formatted = f"{optional_total:,}" if optional_total else "0"
        
        # Update the main total budget display
        self.total_label.configure(text=f"Total Budget: ${formatted}")
        
        # Update optional budget display if it exists
        if hasattr(self, 'optional_total_label'):
            self.optional_total_label.configure(text=f"Optional Budget: ${optional_formatted}")

    def _throttled_update_versions(self, *args):
        """Simplified version update - removed complex throttling"""
        self.update_versions(*args)

    def _throttled_update_fmv(self, *args):
        """Simplified FMV update - removed complex throttling"""
        self.update_fmv(*args)

    def update_versions(self, *args):
        old_label = self.prev_selection_label
        if old_label.startswith("Task"):
            old_idx = int(old_label.split()[1]) - 1
            if 0 <= old_idx < len(self.task_blocks):
                # FIXED: Save the current version selection for the old task
                try:
                    self.task_blocks[old_idx].selected_version_index = int(self.version_var.get())
                except (ValueError, IndexError):
                    pass
                
                # Save budget and timeline for the OLD task before switching
                raw_budget = self.budget_entry.get().strip().lstrip("$").replace(",", "")
                self.task_blocks[old_idx].budget = raw_budget
                self.task_blocks[old_idx].timeline = self.timeline_entry.get().strip()

        sel_label = self.task_var.get()
        sel_idx = self.task_labels.index(sel_label)

        for w in self.version_frame.winfo_children():
            w.destroy()

        if sel_label == "Objective":
            if self.objectives_titles:
                for i, title in enumerate(self.objectives_titles[0]):
                    radio_frame = ctk.CTkFrame(self.version_frame, fg_color="white", corner_radius=8)
                    radio_frame.pack(fill="x", padx=10, pady=5)
                    
                    ctk.CTkRadioButton(
                        radio_frame,
                        text=title,
                        variable=self.version_var,
                        value=str(i),
                        font=("SF Pro Display", 13),
                        radiobutton_width=18,
                        radiobutton_height=18,
                        command=self._on_objective_version_change  # Track changes
                    ).pack(anchor="w", padx=15, pady=8)
            self.version_var.set(str(self.last_objective_version))
            
        # For Objective, clear and DISABLE the budget and timeline fields with visual feedback
        # Enable fields with normal styling
            self.budget_entry.configure(
                state="normal",
                fg_color="#ECECEC",  # White background
                text_color="#1F2937",  # Dark text
                border_color="#E5E7EB"  # Normal border
            )
            self.timeline_entry.configure(
                state="normal",
                fg_color="#FCFCFC",  # White background
                text_color="#1F2937",  # Dark text
                border_color="#E5E7EB"  # Normal border
            )
            self.budget_entry.delete(0, "end")
            self.timeline_entry.delete(0, "end")
                
        # Apply disabled styling
            self.budget_entry.configure(
                state="disabled",
                fg_color="#E6E6E8",  # Light grey background
                text_color="#9CA3AF",  # Grey text
                border_color="#D1D5DB"  # Grey border
            )
            self.timeline_entry.configure(
                state="disabled",
                fg_color="#E6E6E8",  # Light grey background
                text_color="#9CA3AF",  # Grey text
                border_color="#D1D5DB"  # Grey border
                )
            
            # Disable optional checkbox for Objective
            if hasattr(self, 'optional_checkbox'):
                self.optional_checkbox.configure(state="disabled")
            if hasattr(self, 'optional_var'):
                self.optional_var.set(False)
            
        else:
            t_idx = sel_idx - 1
            if 0 <= t_idx < len(self.task_blocks):
                block = self.task_blocks[t_idx]
                
                # Enable fields with normal styling
                self.budget_entry.configure(
                    state="normal",
                    fg_color="#F5F5F5",  # White background
                    text_color="#1F2937",  # Dark text
                    border_color="#E5E7EB"  # Normal border
                )
                self.timeline_entry.configure(
                    state="normal",
                    fg_color="#F5F5F5",  # White background
                    text_color="#1F2937",  # Dark text
                    border_color="#E5E7EB"  # Normal border
                )
                
                for i, title in enumerate(block.version_titles):
                    radio_frame = ctk.CTkFrame(self.version_frame, fg_color="white", corner_radius=8)
                    radio_frame.pack(fill="x", padx=10, pady=5)
                    
                    ctk.CTkRadioButton(
                        radio_frame,
                        text=title,
                        variable=self.version_var,
                        value=str(i),
                        font=("SF Pro Display", 13),
                        radiobutton_width=18,
                        radiobutton_height=18,
                        command=lambda: self._update_selected_text_from_version()
                    ).pack(anchor="w", padx=15, pady=8)
                
                # FIXED: Use the stored version selection for this task
                if 0 <= block.selected_version_index < len(block.version_titles):
                    self.version_var.set(str(block.selected_version_index))
                else:
                    self.version_var.set("0")
                    block.selected_version_index = 0
                    
                # Update selected_text after setting version
                self._update_selected_text_from_version()
                
                # Load budget for the NEW task
                self.budget_entry.delete(0, "end")
                if block.budget:
                    try:
                        # Clean and format the budget
                        numeric_budget = str(block.budget).replace("$", "").replace(",", "").strip()
                        if numeric_budget.isdigit() and int(numeric_budget) > 0:
                            budget_display = f"${int(numeric_budget):,}"
                        else:
                            budget_display = "$"
                    except:
                        budget_display = "$"
                else:
                    budget_display = "$"
                self.budget_entry.insert(0, budget_display)
                
                # Load timeline for the NEW task
                self.timeline_entry.delete(0, "end")
                if block.timeline:
                    self.timeline_entry.insert(0, block.timeline)
                
                # Enable and update optional checkbox for the NEW task
                if hasattr(self, 'optional_checkbox'):
                    self.optional_checkbox.configure(state="normal")
                if hasattr(self, 'optional_var'):
                    self.optional_var.set(block.is_optional)

        # Update total budget display
        self.update_total()
        
        self.prev_selection_label = sel_label

    def _update_selected_text_from_version(self):
        """Update the selected_text property based on current version selection"""
        sel_label = self.task_var.get()
        
        if sel_label == "Objective":
            return  # Objectives don't use selected_text
        
        try:
            t_idx = self.task_labels.index(sel_label) - 1
            if 0 <= t_idx < len(self.task_blocks):
                block = self.task_blocks[t_idx]
                try:
                    v_idx = int(self.version_var.get())
                except ValueError:
                    v_idx = 0
                
                # Build selected_text from the current version
                if 0 <= v_idx < len(block.version_titles) and 0 <= v_idx < len(block.version_bodies):
                    title = block.version_titles[v_idx]
                    body = block.version_bodies[v_idx]
                    block.selected_text = f"{title}\n\n{body}".strip()
        except (ValueError, IndexError):
            pass
        
    def update_fmv(self, *args):
        sel_label = self.task_var.get()
        if sel_label == "Objective":
            self.fmv_label.configure(text="FMV: N/A")
            return

        t_idx = self.task_labels.index(sel_label) - 1
        block = self.task_blocks[t_idx]
        try:
            v_idx = int(self.version_var.get())
        except ValueError:
            v_idx = 0

        fmv_value = ""
        if 0 <= v_idx < len(block.version_fmvs):
            fmv_value = block.version_fmvs[v_idx]

        display_text = f"FMV: {fmv_value}" if fmv_value else "FMV: N/A"
        self.fmv_label.configure(text=display_text)
        self._update_selected_text_from_version()
        
    def _get_custom_client_name(self):
        """Get custom client name when 'Other (Custom)' is selected"""
        dialog = ctk.CTkInputDialog(
            text="Enter Client Company Name:",
            title="Custom Client Company"
        )
        custom_name = dialog.get_input()
        return custom_name.strip() if custom_name else ""        
        
    def _on_objective_version_change(self):
        """Track when objective version changes"""
        if self.task_var.get() == "Objective":
            try:
                self.last_objective_version = int(self.version_var.get())
            except ValueError:
                self.last_objective_version = 0        

    def preview_section(self):
        # Check if required attributes exist before proceeding
        if not hasattr(self, 'task_var') or not hasattr(self, 'task_labels'):
            messagebox.showerror("Error", "Please wait for the application to fully load before using this feature.")
            return
            
        # Check if Client Company is selected
        client_value = self._get_client_company_value()
        if not client_value or client_value == "Select Client Company":
            self._show_client_company_required_popup()
            return
            
        # Show warning dialog on first use
        if not self.preview_warning_shown:
            should_proceed = self._show_preview_warning()
            self.preview_warning_shown = True
            # If user chose to go back, exit preview
            if not should_proceed:
                return
            
        sel_label = self.task_var.get()
        sel_idx = self.task_labels.index(sel_label)

        if sel_label == "Objective":
            if not self.objectives_versions:
                return
            v_idx = int(self.version_var.get())
            title = self.objectives_titles[0][v_idx]
            body  = self.objectives_versions[0][v_idx]
            # We'll handle title and body separately for objectives
            is_objective = True
        else:
            t_idx = sel_idx - 1
            block = self.task_blocks[t_idx]
            v_idx = int(self.version_var.get())
            title = block.version_titles[v_idx]
            body  = block.version_bodies[v_idx]
            
            # Parse the body to separate the main content from deliverable
            body_lines = body.splitlines()
            deliverable = ""
            
            # Check if the last line is a deliverable
            if body_lines and body_lines[-1].strip().startswith("Deliverable"):
                deliverable = body_lines[-1].strip()
                # Remove the deliverable from the body
                body_lines = body_lines[:-1]
                # Remove any trailing empty lines
                while body_lines and not body_lines[-1].strip():
                    body_lines.pop()
            
            body = "\n".join(body_lines)
            raw = f"{title}\n\n{body}\n\n{deliverable}"
            is_objective = False

        # FIX: Use the correct attribute names from your form setup
        client_value = self._get_client_company_value() or "[Client]"
        if client_value == "Other (Custom)":
            client_value = self._get_custom_client_name()
        
        # Check if these attributes exist before using them
        client = client_value
        treatment = self.treatment_entry.get() if hasattr(self, 'treatment_entry') else "[Treatment]"
        indication = self.indication_entry.get() if hasattr(self, 'indication_entry') else "[Indication]"
        
        # Alternative: If the attribute names are different, update them:
        # Based on your create_compact_form_row calls, they might be:
        # treatment = self.treatment_name_entry.get() if hasattr(self, 'treatment_name_entry') else "[Treatment]"
        # indication = self.indication_name_entry.get() if hasattr(self, 'indication_name_entry') else "[Indication]"
        
        # Apply replacements
        if is_objective:
            # Make sure we're actually replacing the placeholders
            # Convert all variations of the placeholders to a standard form first
            # This handles cases where the placeholders might be in different formats
            standardized_title = title
            standardized_body = body
            
            # Standardize Client placeholders - only bracketed versions
            for placeholder in ["[Client]", "[CLIENT]"]:
                standardized_title = standardized_title.replace(placeholder, "CLIENT_PLACEHOLDER")
                standardized_body = standardized_body.replace(placeholder, "CLIENT_PLACEHOLDER")
                
            # Standardize Treatment placeholders - both with and without brackets
            for placeholder in ["[Treatment]", "[TREATMENT]", "Treatment", "treatment"]:
                standardized_title = standardized_title.replace(placeholder, "TREATMENT_PLACEHOLDER")
                standardized_body = standardized_body.replace(placeholder, "TREATMENT_PLACEHOLDER")
                
            # Standardize Indication placeholders - both with and without brackets
            for placeholder in ["[Indication]", "[INDICATION]", "Indication", "indication"]:
                standardized_title = standardized_title.replace(placeholder, "INDICATION_PLACEHOLDER")
                standardized_body = standardized_body.replace(placeholder, "INDICATION_PLACEHOLDER")
                
            # Now do the actual replacements - without brackets
            replaced_title = standardized_title.replace("CLIENT_PLACEHOLDER", client).replace("TREATMENT_PLACEHOLDER", treatment).replace("INDICATION_PLACEHOLDER", indication)
            replaced_body = standardized_body.replace("CLIENT_PLACEHOLDER", client).replace("TREATMENT_PLACEHOLDER", treatment).replace("INDICATION_PLACEHOLDER", indication)
        else:
            # For non-objective content
            standardized_title = title
            standardized_body = body
            standardized_deliverable = deliverable
            
            # Standardize all placeholders using unique temporary placeholders
            for placeholder in ["[Client]", "[CLIENT]"]:
                standardized_title = standardized_title.replace(placeholder, "CLIENT_PLACEHOLDER")
                standardized_body = standardized_body.replace(placeholder, "CLIENT_PLACEHOLDER")
                standardized_deliverable = standardized_deliverable.replace(placeholder, "CLIENT_PLACEHOLDER")
                
            for placeholder in ["[Treatment]", "[TREATMENT]", "Treatment", "treatment"]:
                standardized_title = standardized_title.replace(placeholder, "TREATMENT_PLACEHOLDER")
                standardized_body = standardized_body.replace(placeholder, "TREATMENT_PLACEHOLDER")
                standardized_deliverable = standardized_deliverable.replace(placeholder, "TREATMENT_PLACEHOLDER")
                
            for placeholder in ["[Indication]", "[INDICATION]", "Indication", "indication"]:
                standardized_title = standardized_title.replace(placeholder, "INDICATION_PLACEHOLDER")
                standardized_body = standardized_body.replace(placeholder, "INDICATION_PLACEHOLDER")
                standardized_deliverable = standardized_deliverable.replace(placeholder, "INDICATION_PLACEHOLDER")
                
            replaced_title = standardized_title.replace("CLIENT_PLACEHOLDER", client).replace("TREATMENT_PLACEHOLDER", treatment).replace("INDICATION_PLACEHOLDER", indication).strip()
            replaced_body = standardized_body.replace("CLIENT_PLACEHOLDER", client).replace("TREATMENT_PLACEHOLDER", treatment).replace("INDICATION_PLACEHOLDER", indication).strip()
            replaced_deliverable = standardized_deliverable.replace("CLIENT_PLACEHOLDER", client).replace("TREATMENT_PLACEHOLDER", treatment).replace("INDICATION_PLACEHOLDER", indication).strip()

        # Function to format and insert text with capitalized words highlighted
        def format_and_insert_text(text_widget, text_content):
            """Format text with specific capitalized words in sky blue"""
            import re
            
            # Clear the text widget
            text_widget.delete("0.0", "end")
            
            # Configure text tags for capitalized content
            text_widget.tag_config("capitalized", foreground="#0EA5E9")
            text_widget.tag_config("normal", foreground="black")
            
            # Find specific capitalized words only
            caps_pattern = r'\b(YEAR|SEARCH|DATABASE|DATE|COMPETITOR|VALUE)\b'
            last_end = 0
            
            for match in re.finditer(caps_pattern, text_content):
                start_pos = match.start()
                end_pos = match.end()
                
                # Insert normal text before the capitalized word
                if start_pos > last_end:
                    normal_text = text_content[last_end:start_pos]
                    text_widget.insert("end", normal_text, "normal")
                
                # Insert the capitalized word with sky blue formatting
                caps_word = match.group(0)
                text_widget.insert("end", caps_word, "capitalized")
                
                last_end = end_pos
            
            # Insert any remaining normal text
            if last_end < len(text_content):
                remaining_text = text_content[last_end:].rstrip()  # Remove trailing whitespace
                if remaining_text:  # Only insert if there's actual content
                    text_widget.insert("end", remaining_text, "normal")

        # Modern popup window
        popup = ctk.CTkToplevel(self.root)
        popup.transient(self.root)
        popup.attributes('-topmost', True)
        popup.grab_set()
        popup.title(f"{sel_label} Version {v_idx+1}")
        # grab the main window's current x/y so we can offset
        root_x = self.root.winfo_x()
        root_y = self.root.winfo_y()
        
        # Calculate appropriate window height based on content type - compact tasks, original objectives
        if sel_label == "Objective":
            # Objective needs: header(~140px) + title(~120px) + body(~300px) + controls(~120px) + padding
            window_height = 900  # Original size for objectives
        else:
            # Tasks need: header(~140px) + title(~120px) + body(~300px) + deliverable(~100px) + controls(~120px) + minimal padding
            window_height = 880  # Reduced from 1150 to 800
        
        # Ensure minimum height and adjust for screen size
        screen_height = popup.winfo_screenheight()
        max_height = int(screen_height * 0.85)  # Use 85% of screen height max to ensure controls fit
        window_height = min(window_height, max_height)
        
        # e.g. place 100px right of root, and same Y
        popup.geometry(f"1100x{window_height}+{root_x + 25}+{root_y}")
        popup.configure(fg_color="#F8FAFC", corner_radius=20)
        
        # Make window resizable so users can adjust if needed
        popup.resizable(True, True)
        if sel_label == "Objective":
            popup.minsize(900, 500)  # Original minimum size for objectives
        else:
            popup.minsize(900, 500)  # Compact minimum size for tasks

        # Header
        header_frame = ModernCard(popup, fg_color="white", corner_radius=15)
        header_frame.pack(fill="x", padx=20, pady=(20, 10))

        ctk.CTkLabel(
            header_frame,
            text=f"Editing: {sel_label} Version {v_idx+1}",
            font=("SF Pro Display", 20, "bold"),
            text_color=self.text_dark
        ).pack(pady=20)

        # Mode selector
        mode_var = ctk.StringVar(value="Manual Edit")
        mode_frame = ctk.CTkFrame(header_frame, fg_color="transparent")
        mode_frame.pack(pady=(0, 15))

        ctk.CTkSegmentedButton(
            mode_frame,
            values=["Manual Edit", "AI Editing", "AI Research Assistant"],
            text_color="#000000",
            variable=mode_var,
            command=lambda m: switch_mode(m),
            selected_color="#E8F6F6",
            selected_hover_color="#EDF7F7"
        ).pack()

        # Create main content container to manage layout properly
        main_container = ctk.CTkFrame(popup, fg_color="transparent")
        main_container.pack(fill="both", expand=True, padx=20, pady=(10, 0))
        
        # Content area - limit expansion to prevent pushing controls out of view
        content_frame = ModernCard(main_container, fg_color="white", corner_radius=15)
        if sel_label == "Objective":
            # For objectives, don't expand since controls are inside body_frame
            content_frame.pack(fill="x", pady=(0, 0))
        else:
            # For tasks, allow expansion since controls are separate
            content_frame.pack(fill="both", expand=True, pady=(0, 0))

        if is_objective:
            # For objectives, create separate sections for title and body
            
            # Title section
            title_frame = ctk.CTkFrame(content_frame, fg_color="#F3F3F4", corner_radius=10)
            title_frame.pack(fill="x", padx=20, pady=(20, 0))
            
            ctk.CTkLabel(
                title_frame,
                text="Objective Title:",
                font=("SF Pro Display", 14, "bold"),
                text_color=self.text_dark
            ).pack(anchor="w", padx=15, pady=(10, 5))
            
            title_textbox = ctk.CTkTextbox(
                title_frame,
                width=980,
                height=60,
                font=("SF Pro Display", 14, "bold"),
                wrap="word",
                corner_radius=10
            )
            title_textbox.pack(fill="x", padx=15, pady=(0, 10))
            
            format_and_insert_text(title_textbox, replaced_title)
            
            # Body section
            body_frame = ctk.CTkFrame(content_frame, fg_color="#FFFFFF", corner_radius=10)
            body_frame.pack(fill="both", expand=True, padx=20, pady=(10, 0))
            
            ctk.CTkLabel(
                body_frame,
                text="Objective Body:",
                font=("SF Pro Display", 14, "bold"),
                text_color=self.text_dark
            ).pack(anchor="w", padx=15, pady=(10, 5))
            
            # Add formatting toolbar for objective body right after label (initially hidden)
            obj_body_toolbar = self._create_formatting_toolbar(body_frame, None)
            obj_body_toolbar.pack(fill="x", padx=15, pady=(0, 5))
            obj_body_toolbar.pack_forget()  # Initially hidden
            
            body_textbox = ctk.CTkTextbox(
                body_frame,
                width=980,
                height=300,  # Original height for objective body
                font=("SF Pro Display", 14),
                wrap="word",
                corner_radius=10
            )
            body_textbox.pack(fill="x", padx=15, pady=(0, 5))
            
            # Enable undo for body textbox
            try:
                body_textbox._textbox.configure(undo=True, maxundo=20)
            except:
                pass
            
            # Link toolbar to textbox after creation
            obj_body_toolbar.target_textbox = body_textbox
            
            format_and_insert_text(body_textbox, replaced_body)
            
            # For objectives, add controls directly within the body_frame to eliminate gap
            objective_controls_frame = ctk.CTkFrame(body_frame, fg_color="transparent", height=100)
            objective_controls_frame.pack(fill="x", padx=15, pady=(20, 20))
            objective_controls_frame.pack_propagate(False)  # Prevent frame from shrinking
            
            # Set the textbox and toolbar variables for later reference
            textbox = [title_textbox, body_textbox]
            toolbars = [obj_body_toolbar]  # Only body toolbar for objectives
            controls_frame = objective_controls_frame  # Use the objective controls frame
        else:
            # For regular tasks, create three separate sections for title, body, and deliverable
            
            # Title section
            title_frame = ctk.CTkFrame(content_frame, fg_color="#F3F3F4", corner_radius=10)
            title_frame.pack(fill="x", padx=20, pady=(20, 0))
            
            ctk.CTkLabel(
                title_frame,
                text="Task Title:",
                font=("SF Pro Display", 14, "bold"),
                text_color=self.text_dark
            ).pack(anchor="w", padx=15, pady=(10, 5))
            
            title_textbox = ctk.CTkTextbox(
                title_frame,
                width=980,
                height=60,
                font=("SF Pro Display", 14, "bold"),
                wrap="word",
                corner_radius=10
            )
            title_textbox.pack(fill="x", padx=15, pady=(0, 10))
            
            format_and_insert_text(title_textbox, replaced_title)
            
            # Body section with fixed height container
            body_frame = ctk.CTkFrame(content_frame, fg_color="#FFFFFF", corner_radius=10, height=280)
            body_frame.pack(fill="x", padx=20, pady=(10, 0))
            body_frame.pack_propagate(False)  # Prevent frame from shrinking/expanding
            
            ctk.CTkLabel(
                body_frame,
                text="Task Body:",
                font=("SF Pro Display", 14, "bold"),
                text_color=self.text_dark
            ).pack(anchor="w", padx=15, pady=(10, 5))
            
            # Add formatting toolbar for task body right after label (initially hidden)
            task_body_toolbar = self._create_formatting_toolbar(body_frame, None)
            task_body_toolbar.pack(fill="x", padx=15, pady=(0, 5))
            task_body_toolbar.pack_forget()  # Initially hidden
            
            # Create a scrollable frame for the body content
            body_textbox = ctk.CTkTextbox(
                body_frame,
                width=980,
                height=210,  # Compact height for task body
                font=("SF Pro Display", 14),
                wrap="word",
                corner_radius=10
            )
            body_textbox.pack(fill="x", padx=15, pady=(0, 15))
            
            # Enable undo for task body textbox
            try:
                body_textbox._textbox.configure(undo=True, maxundo=20)
            except:
                pass
            
            # Link toolbar to textbox after creation
            task_body_toolbar.target_textbox = body_textbox
            
            # Use formatted text insertion
            format_and_insert_text(body_textbox, replaced_body)
            
            # Deliverable section with fixed positioning
            deliverable_frame = ctk.CTkFrame(content_frame, fg_color="#F3F3F4", corner_radius=10)
            deliverable_frame.pack(fill="x", padx=20, pady=(5, 0))
            
            ctk.CTkLabel(
                deliverable_frame,
                text="🎯 Task Deliverable:",
                font=("SF Pro Display", 14, "bold"),
                text_color=self.text_dark
            ).pack(anchor="w", padx=15, pady=(10, 5))
            
            deliverable_textbox = ctk.CTkTextbox(
                deliverable_frame,
                width=980,
                height=50,
                font=("SF Pro Display", 14),
                wrap="word",
                corner_radius=10
            )
            deliverable_textbox.pack(fill="x", padx=15, pady=(0, 0))
            
            format_and_insert_text(deliverable_textbox, replaced_deliverable)
            
            # For tasks, add controls directly within the content frame like objectives
            task_controls_frame = ctk.CTkFrame(content_frame, fg_color="transparent", height=100)
            task_controls_frame.pack(fill="x", padx=20, pady=(0, 0))
            task_controls_frame.pack_propagate(False)  # Prevent frame from shrinking
            
            # Set the textbox and toolbar variables for later reference
            textbox = [title_textbox, body_textbox, deliverable_textbox]
            toolbars = [task_body_toolbar]  # Only body toolbar for tasks
            controls_frame = task_controls_frame  # Use the task controls frame

        # Create a button container for proper alignment
        button_container = ctk.CTkFrame(controls_frame, fg_color="transparent")
        button_container.pack(fill="x", pady=(0, 0))
        
        # Create AI Assistant interface (initially hidden) - place in main container
        ai_assistant_frame = self._create_ai_assistant_interface(main_container)
        ai_assistant_frame.pack(fill="both", expand=True, pady=(10, 0))
        ai_assistant_frame.pack_forget()  # Initially hidden

        entry = ModernEntry(button_container, width=520, placeholder_text="Enter your instructions and click Submit..")
        
        send_btn = ModernButton(
            button_container,
            text="Submit",
            command=lambda: self._handle_chat_popup_streaming(entry, textbox, sel_label, send_btn),
            fg_color="#005763",  # Same blue as Generate Proposal button
            hover_color="#E8F7F4",
            width=110,
            height=35,
            font=("SF Pro Display", 12),
            text_color="#FFFFFF"
        )
        
        save_btn = ModernButton(
            button_container,
            text="💾 Save & Close",
            command=lambda: self._save_edited_section(textbox, sel_label, popup),
            fg_color="#00B7AA",
            hover_color="#9EEAE5",
            width=110,
            height=35,
            font=("SF Pro Display", 12),
            text_color="white"
        )

        def switch_mode(mode):
            if mode == "Manual Edit":
                # Hide AI Assistant interface first
                ai_assistant_frame.pack_forget()
                
                # Restore content frame
                if is_objective:
                    content_frame.pack(fill="x", pady=(0, 0))
                else:
                    content_frame.pack(fill="both", expand=True, pady=(0, 0))
                
                # Ensure controls frame is visible
                controls_frame.pack(fill="x", pady=(10, 20))
                
                # Enable textboxes and show toolbar
                if is_objective:
                    # For objectives with separate title and body textboxes
                    textbox[0].configure(state="normal")
                    textbox[1].configure(state="normal")
                    # Show formatting toolbar for body before the textbox
                    toolbars[0].pack(fill="x", padx=15, pady=(0, 5), before=textbox[1])
                else:
                    # For tasks with separate title, body and deliverable textboxes
                    textbox[0].configure(state="normal")
                    textbox[1].configure(state="normal")
                    textbox[2].configure(state="normal")
                    # Show formatting toolbar for body before the textbox
                    toolbars[0].pack(fill="x", padx=15, pady=(0, 5), before=textbox[1])
                
                # Hide the AI entry and send button, but keep button_container
                entry.pack_forget()
                send_btn.pack_forget()
                
                # Configure controls frame height
                controls_frame.configure(height=80)
                controls_frame.pack_propagate(False)
                
                # Make sure button_container is visible (closer to content for objectives)
                if is_objective:
                    button_container.pack(fill="x", pady=(0, 0))  # Minimal padding for objectives
                else:
                    button_container.pack(fill="x", pady=(5, 0))  # Normal padding for tasks
                
                # Reset button packing first to clear any side="left" configuration
                save_btn.pack_forget()
                
                # Configure and center the save button in button_container (thicker for better text coverage)
                if is_objective:
                    save_btn.configure(width=140, height=40, font=("SF Pro Display", 12, "bold"))
                    save_btn.pack(pady=8, padx=50)  # Less vertical padding for objectives
                else:
                    save_btn.configure(width=140, height=35, font=("SF Pro Display", 12, "bold"))
                    save_btn.pack(pady=15, padx=50)  # Normal padding for tasks
                
            elif mode == "AI Editing":
                # Hide AI Assistant interface first
                ai_assistant_frame.pack_forget()
                
                # Restore content frame
                if is_objective:
                    content_frame.pack(fill="x", pady=(0, 0))
                else:
                    content_frame.pack(fill="both", expand=True, pady=(0, 0))
                
                # Ensure controls frame is visible
                controls_frame.pack(fill="x", pady=(10, 20))
                
                # Disable textboxes and hide toolbar
                if is_objective:
                    # For objectives with separate title and body textboxes
                    textbox[0].configure(state="disabled")
                    textbox[1].configure(state="disabled")
                    # Hide formatting toolbar
                    toolbars[0].pack_forget()
                else:
                    # For tasks with separate title, body and deliverable textboxes
                    textbox[0].configure(state="disabled")
                    textbox[1].configure(state="disabled")
                    textbox[2].configure(state="disabled")
                    # Hide formatting toolbar
                    toolbars[0].pack_forget()
                
                # Reset controls frame configuration back to normal  
                controls_frame.configure(height=70)
                controls_frame.pack_propagate(False)
                
                # Make sure button_container is visible
                button_container.pack(fill="x", pady=(10, 0))
                
                # Reset button packing first to clear any previous configuration
                save_btn.pack_forget()
                entry.pack_forget()
                send_btn.pack_forget()
                
                # Reset save button for AI editing mode and pack all controls
                save_btn.configure(width=130, height=35, font=("SF Pro Display", 12, "bold"))
                save_btn.pack(side="left", padx=(0, 15))
                entry.pack(side="left", padx=(5, 15), fill="x", expand=True)
                send_btn.pack(side="left", padx=(0, 0))
                
            elif mode == "AI Research Assistant":
                # Hide the entire content frame with all textboxes
                content_frame.pack_forget()
                
                # Hide the controls frame
                for widget in controls_frame.winfo_children():
                    widget.pack_forget()
                
                # Show AI Assistant interface filling the main container
                ai_assistant_frame.pack(fill="both", expand=True, pady=(10, 20))

        switch_mode(mode_var.get())

    def _create_ai_assistant_interface(self, parent):
        """Create AI Assistant chat interface"""
        assistant_frame = ctk.CTkFrame(parent, fg_color="white", corner_radius=10)
        
        # Header with chatbot image
        header_frame = ctk.CTkFrame(assistant_frame, fg_color="transparent")
        header_frame.pack(pady=(15, 15), padx=20, fill="x")
        
        # Load and display chatbot image
        try:
            chatbot_image = ctk.CTkImage(
                light_image=Image.open(CHATBOT_IMAGE),
                dark_image=Image.open(CHATBOT_IMAGE),
                size=(60, 60)
            )
            image_label = ctk.CTkLabel(
                header_frame,
                image=chatbot_image,
                text=""
            )
            image_label.pack(side="left", padx=(0, 15))
        except Exception as e:
            print(f"Could not load chatbot image: {e}")
        
        # Header text
        header_text_frame = ctk.CTkFrame(header_frame, fg_color="transparent")
        header_text_frame.pack(side="left", fill="x", expand=True)
        
        header = ctk.CTkLabel(
            header_text_frame,
            text="AI Research Assistant",
            font=("SF Pro Display", 18, "bold"),
            text_color="#1F2937",
            anchor="w"
        )
        header.pack(anchor="w")
        
        subtitle = ctk.CTkLabel(
            header_text_frame,
            text="Ask me any questions needed to help build the proposal!",
            font=("SF Pro Display", 13),
            text_color="#6B7280",
            anchor="w"
        )
        subtitle.pack(anchor="w", pady=(2, 0))
        
        # Expertise button in top right corner
        expertise_btn = ModernButton(
            header_frame,
            text="📖 Click to see my areas of expertise!",
            command=lambda: self._show_ai_expertise_popup(),
            fg_color="#EAEEFA",
            hover_color="#D2DAFB",
            width=280,
            height=35,
            font=("SF Pro Display", 12, "bold"),
            text_color="#1A1919"
        )
        expertise_btn.pack(side="right", padx=(10, 0))
        
        # Token usage display (hidden but kept for functionality)
        token_display = ctk.CTkLabel(
            assistant_frame,
            text=f"Tokens used: {self.ai_assistant_tokens_used:,} / {self.ai_assistant_token_limit:,}",
            font=("SF Pro Display", 12),
            text_color="#6B7280"
        )
        # Don't pack token_display to hide it
        
        # Chat history area
        chat_frame = ctk.CTkScrollableFrame(assistant_frame, fg_color="#F8FAFC", corner_radius=8)
        chat_frame.pack(fill="both", expand=True, padx=20, pady=(0, 15))
        
        # Input area
        input_frame = ctk.CTkFrame(assistant_frame, fg_color="transparent")
        input_frame.pack(fill="x", padx=20, pady=(0, 15))
        
        # Input entry
        assistant_entry = ctk.CTkEntry(
            input_frame,
            placeholder_text="Input your question here...",
            font=("SF Pro Display", 14),
            height=40
        )
        assistant_entry.pack(side="left", fill="x", expand=True, padx=(0, 10))
        
        # Send button
        assistant_send_btn = ModernButton(
            input_frame,
            text="Send",
            command=lambda: self._handle_ai_assistant_query(assistant_entry, chat_frame, token_display),
            fg_color="#5E61F1",
            hover_color="#D4D4F9",
            width=80,
            height=40,
            font=("SF Pro Display", 12, "bold"),
            text_color="white"
        )
        assistant_send_btn.pack(side="right")
        
        # Bind Enter key to send
        assistant_entry.bind("<Return>", lambda e: self._handle_ai_assistant_query(assistant_entry, chat_frame, token_display))
        
        # Store references for later use
        assistant_frame.chat_frame = chat_frame
        assistant_frame.token_display = token_display
        assistant_frame.entry = assistant_entry
        
        return assistant_frame

    def _show_ai_expertise_popup(self):
        """Show AI Research Assistant areas of expertise in a popup window"""
        # Find the currently active toplevel window (could be preview dialog)
        # to use as parent so popup appears on top
        parent_window = self.root
        for widget in self.root.winfo_children():
            if isinstance(widget, ctk.CTkToplevel) and widget.winfo_viewable():
                parent_window = widget
                break
        
        # Create expertise popup window (initially hidden to prevent flickering)
        expertise_window = ctk.CTkToplevel(parent_window)
        expertise_window.withdraw()  # Hide window during setup
        expertise_window.transient(parent_window)
        expertise_window.attributes('-topmost', True)
        expertise_window.title("AI Research Assistant - Areas of Expertise")
        expertise_window.configure(fg_color="#F8FAFC")
        
        # Calculate position while window is hidden
        window_width = 900
        window_height = 700
        
        # Get parent window position and size
        parent_window.update_idletasks()
        parent_x = parent_window.winfo_x()
        parent_y = parent_window.winfo_y()
        parent_width = parent_window.winfo_width()
        parent_height = parent_window.winfo_height()
        
        # Calculate center position relative to parent window
        center_x = parent_x + int(parent_width/2 - window_width/2)
        center_y = parent_y + int(parent_height/2 - window_height/2)
        
        # Set final geometry while hidden
        expertise_window.geometry(f"{window_width}x{window_height}+{center_x}+{center_y}")
        
        # Update and show window smoothly after everything is configured
        expertise_window.update_idletasks()
        expertise_window.deiconify()  # Show window
        expertise_window.grab_set()
        expertise_window.lift()
        expertise_window.focus_force()

        # Header
        header_frame = ModernCard(expertise_window, fg_color="white", corner_radius=15)
        header_frame.pack(fill="x", padx=20, pady=20)
        
        # Title with icon
        title_frame = ctk.CTkFrame(header_frame, fg_color="transparent")
        title_frame.pack(pady=20, padx=20)
        
        ctk.CTkLabel(
            title_frame,
            text="AI Research Assistant",
            font=("SF Pro Display", 24, "bold"),
            text_color="#1F2937"
        ).pack()
        
        ctk.CTkLabel(
            title_frame,
            text="Specialized Expert in HEOR Research",
            font=("SF Pro Display", 14),
            text_color="#6B7280"
        ).pack(pady=(5, 0))

        # Content area with scrollable expertise sections
        content_frame = ModernCard(expertise_window, fg_color="white", corner_radius=15)
        content_frame.pack(fill="both", expand=True, padx=20, pady=(0, 20))
        
        # Scrollable content
        scrollable_frame = ctk.CTkScrollableFrame(content_frame, fg_color="transparent")
        scrollable_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        # Expertise sections
        expertise_sections = [
            {
                "title": "🏥 Health Economics & Outcomes Research (HEOR)",
                "items": [
                    "Economic modeling (budget impact models, cost-effectiveness analysis, Markov models)",
                    "Systematic Literature Reviews (SLRs) and Targeted Literature Reviews (TLRs)",
                    "Real-world evidence (RWE) generation and analysis",
                    "Health technology assessments (HTAs)",
                    "Value-based healthcare frameworks",
                    "HEOR study design and methodology"
                ]
            },
            {
                "title": "💰 Market Access & Payer Landscape",
                "items": [
                    "US payer landscape (commercial, Medicare, Medicaid, managed care)",
                    "Payer decision-making processes and evidence requirements",
                    "Market access strategy development",
                    "Formulary placement and coverage strategies",
                    "Health technology assessment bodies (ICER, CADTH, NICE, etc.)",
                    "Reimbursement pathways and drug launch strategies"
                ]
            },
            {
                "title": "📋 Regulatory & Clinical Development",
                "items": [
                    "FDA regulatory requirements and pathways (510k, PMA, BLA, NDA)",
                    "Clinical trial design (Phase I-IV, adaptive trials, real-world studies)",
                    "Good Clinical Practice (GCP) and regulatory compliance",
                    "Post-market surveillance and pharmacovigilance",
                    "Breakthrough therapy, fast track, and accelerated approval pathways"
                ]
            },
            {
                "title": "📊 Statistical Methods & Analysis",
                "items": [
                    "Biostatistics and epidemiological methods",
                    "Meta-analysis and network meta-analysis",
                    "Propensity score matching and instrumental variables",
                    "Survival analysis and time-to-event modeling",
                    "Machine learning applications in healthcare",
                    "Sample size calculations and power analysis"
                ]
            },
            {
                "title": "🩺 Disease States & Medical Conditions",
                "items": [
                    "Pathophysiology and disease progression modeling",
                    "Treatment algorithms and clinical guidelines",
                    "Burden of illness studies",
                    "Patient-reported outcomes (PROs) and quality of life measures",
                    "Comorbidity patterns and healthcare utilization"
                ]
            },
            {
                "title": "📝 Proposal Types & Research Methodologies",
                "items": [
                    "Budget Impact Models (BIM)",
                    "Targeted Literature Reviews (TLR)",
                    "Systematic Literature Reviews (SLR)",
                    "Real-world evidence studies",
                    "Health economic evaluations",
                    "Market research and competitive intelligence",
                    "Medical writing and publication strategies"
                ]
            }
        ]
        
        # Create sections
        for section in expertise_sections:
            # Section header
            section_frame = ctk.CTkFrame(scrollable_frame, fg_color="#F0F9FF", corner_radius=10)
            section_frame.pack(fill="x", pady=(0, 15))
            
            ctk.CTkLabel(
                section_frame,
                text=section["title"],
                font=("SF Pro Display", 16, "bold"),
                text_color="#1F2937",
                anchor="w"
            ).pack(anchor="w", padx=15, pady=(10, 5))
            
            # Section items
            for item in section["items"]:
                item_frame = ctk.CTkFrame(section_frame, fg_color="transparent")
                item_frame.pack(fill="x", padx=15, pady=2)
                
                ctk.CTkLabel(
                    item_frame,
                    text=f"• {item}",
                    font=("SF Pro Display", 13),
                    text_color="#374151",
                    anchor="w",
                    justify="left"
                ).pack(anchor="w", padx=10)
            
            # Add padding at bottom of section
            ctk.CTkLabel(section_frame, text="", height=5).pack()
        
        # Close button
        close_btn_frame = ctk.CTkFrame(content_frame, fg_color="transparent")
        close_btn_frame.pack(pady=(0, 20))
        
        ModernButton(
            close_btn_frame,
            text="✅ Got it!",
            command=expertise_window.destroy,
            fg_color="#10B981",
            hover_color="#059669",
            width=120,
            height=40,
            font=("SF Pro Display", 12, "bold"),
            text_color="white"
        ).pack()

    def _handle_ai_assistant_query(self, entry, chat_frame, token_display):
        """Handle AI Assistant queries"""
        query = entry.get().strip()
        if not query:
            return
            
        # Check token limit
        if self.ai_assistant_tokens_used >= self.ai_assistant_token_limit:
            self._show_token_limit_popup()
            return
            
        # Check if API key is available
        if not self.openai_api_key.get():
            messagebox.showwarning("API Key Required", "Please set your OpenAI API key first.")
            return
            
        # Clear input
        entry.delete(0, "end")
        
        # Add user message to chat
        self._add_chat_message(chat_frame, "You", query, "#1F7CFF")
        
        # Add loading message
        loading_label = self._add_chat_message(chat_frame, "AI Research Assistant", "🧩 Synthesizing...", "#10B981")
        
        # Process query in background
        def process_query():
            try:
                # Estimate input tokens (rough approximation: 1 token per 4 characters)
                input_tokens = len(query) // 4
                
                # Check if this query would exceed limit
                if self.ai_assistant_tokens_used + input_tokens > self.ai_assistant_token_limit:
                    def show_limit():
                        loading_label.destroy()
                        self._show_token_limit_popup()
                    self.root.after(0, show_limit)
                    return
                
                # Create AI Research Assistant prompt
                prompt = f"""You are an expert AI research assistant specializing in Health Economics and Outcomes Research (HEOR), with deep expertise across multiple domains critical to medical research and proposal development.

                Your core specializations include:

                **Health Economics & Outcomes Research (HEOR):**
                - Economic modeling (budget impact models, cost-effectiveness analysis, Markov models)
                - Systematic Literature Reviews (SLRs) and Targeted Literature Reviews (TLRs)
                - Real-world evidence (RWE) generation and analysis
                - Health technology assessments (HTAs)
                - Value-based healthcare frameworks
                - HEOR study design and methodology

                **Market Access & Payer Landscape:**
                - US payer landscape (commercial, Medicare, Medicaid, managed care)
                - Payer decision-making processes and evidence requirements
                - Market access strategy development
                - Formulary placement and coverage strategies
                - Health technology assessment bodies (ICER, CADTH, NICE, etc.)
                - Reimbursement pathways and drug launch strategies

                **Regulatory & Clinical Development:**
                - FDA regulatory requirements and pathways (510k, PMA, BLA, NDA)
                - Clinical trial design (Phase I-IV, adaptive trials, real-world studies)
                - Good Clinical Practice (GCP) and regulatory compliance
                - Post-market surveillance and pharmacovigilance
                - Breakthrough therapy, fast track, and accelerated approval pathways

                **Statistical Methods & Analysis:**
                - Biostatistics and epidemiological methods
                - Meta-analysis and network meta-analysis
                - Propensity score matching and instrumental variables
                - Survival analysis and time-to-event modeling
                - Machine learning applications in healthcare
                - Sample size calculations and power analysis

                **Disease States & Medical Conditions:**
                - Pathophysiology and disease progression modeling
                - Treatment algorithms and clinical guidelines
                - Burden of illness studies
                - Patient-reported outcomes (PROs) and quality of life measures
                - Comorbidity patterns and healthcare utilization

                **Proposal Types & Research Methodologies:**
                - Budget Impact Models (BIM)
                - Targeted Literature Reviews (TLR)
                - Systematic Literature Reviews (SLR)
                - Real-world evidence studies
                - Health economic evaluations
                - Market research and competitive intelligence
                - Medical writing and publication strategies

                Please provide expert-level, accurate, and actionable information for their query: {query}

                **SPECIAL INSTRUCTIONS FOR RWE STUDY DESIGN QUESTIONS:**
                If the user's query is about Real World Evidence (RWE) study design, methodology, or best practices, you MUST:
                1. Only reference either ISPOR Good Practices OR STROBE Guidelines (choose the most relevant one)
                2. Start your response with "According to [ISPOR Good Practices/STROBE Guidelines]..."
                3. Focus exclusively on guidance from your chosen source
                4. Do not reference any other guidelines or frameworks for RWE study design questions

                **SPECIAL INSTRUCTIONS FOR AMCP DOSSIER QUESTIONS:**
                If the user's query is about AMCP dossier, AMCP format, or AMCP guidelines, you MUST:
                1. End your response with: "For more details, click here: [AMCP Format 5.0 Guide](https://aesara.sharepoint.com/:b:/r/sites/AESARADrive/ARETE%20Resource/AI%20Proposal%20Tool/AMCP-Format-5.0-JMCP-web_0.pdf?csf=1&web=1&e=qLlsvM)"
                2. This link should appear at the end of every AMCP dossier-related response

                **FORMATTING INSTRUCTIONS:**
                - Use **bold formatting** (with double asterisks) for section titles and important headings
                - Bold titles should be used for main sections like **Introduction**, **Methods**, **Key Findings**, etc.
                - This helps organize information and makes it easier to scan

                RESPONSE STYLE: Keep responses concise and to-the-point by default. Provide brief, clear answers that directly address the question. Only provide detailed explanations if the user specifically asks for "more details," "expand on this," or similar requests for additional information."""
                
                # Get response from OpenAI
                response = self.gpt5_llm.invoke(prompt)
                
                # Estimate response tokens
                response_tokens = len(response) // 4
                total_tokens = input_tokens + response_tokens
                
                # Update token usage
                self.ai_assistant_tokens_used += total_tokens
                
                # Update UI in main thread - dynamically expand the existing container
                def update_ui():
                    try:
                        # Update the existing loading message container with the response
                        if hasattr(loading_label, '_textbox'):
                            textbox = loading_label._textbox
                            # TEMPORARILY bypass message formatting to test links
                            # formatted_response = self._format_chat_message(response)
                            formatted_response = response  # Use raw response to test links
                            
                            # Calculate very generous height to prevent scrollbars
                            text_lines = formatted_response.count('\n') + 1
                            char_count = len(formatted_response)
                            wrapped_lines = max(text_lines, char_count // 50 + 1)  # Very conservative wrapping
                            new_height = max(100, wrapped_lines * 25 + 50)  # Very generous height
                            
                            # Update the textbox using our link-aware formatting function
                            textbox.configure(height=new_height)
                            print(f"DEBUG: AI Response being passed to _insert_formatted_text: {formatted_response}")
                            self._insert_formatted_text(textbox, formatted_response)
                            
                            # Ensure scrollbar stays hidden after update
                            try:
                                textbox._scrollbar.pack_forget()
                                textbox._scrollbar.configure(width=0, height=0)
                            except:
                                pass
                            
                            # Final snap-to-content after a brief delay to ensure text is rendered
                            def final_snap():
                                try:
                                    # Get the actual content size and snap to it precisely
                                    textbox.update_idletasks()  # Ensure text is rendered
                                    
                                    # Creative solution: Measure actual rendered text height
                                    textbox.configure(state="normal")
                                    textbox.update_idletasks()  # Ensure text is fully rendered
                                    
                                    # Get the actual text dimensions from the underlying tkinter widget
                                    try:
                                        # Access the internal text widget to get actual content size
                                        if hasattr(textbox, '_textbox'):
                                            internal_text = textbox._textbox
                                            # Get the actual line count that was rendered
                                            actual_line_count = int(internal_text.index('end-1c').split('.')[0])
                                            # Calculate precise height based on actual rendered lines
                                            precise_height = max(60, actual_line_count * 18 + 25)
                                        else:
                                            # Fallback calculation
                                            actual_lines = formatted_response.count('\n') + 1
                                            precise_height = max(60, actual_lines * 18 + 25)
                                    except:
                                        # Final fallback
                                        actual_lines = formatted_response.count('\n') + 1
                                        precise_height = max(60, actual_lines * 18 + 25)
                                    
                                    textbox.configure(height=precise_height, state="disabled")
                                    
                                    # Ensure scrollbar stays completely hidden after final snap
                                    try:
                                        if hasattr(textbox, '_scrollbar'):
                                            textbox._scrollbar.pack_forget()
                                            textbox._scrollbar.configure(width=0, height=0)
                                    except:
                                        pass
                                    
                                    # Do a second measurement and adjustment if needed
                                    def ultra_precise_snap():
                                        try:
                                            textbox.update_idletasks()
                                            # Check if there's still scrolling needed (indicates too small)
                                            if hasattr(textbox, '_textbox'):
                                                internal_text = textbox._textbox
                                                # If we can scroll, the container is too small
                                                scroll_top, scroll_bottom = internal_text.yview()
                                                if scroll_bottom < 1.0:  # Content is cut off
                                                    # Increase height incrementally until all content fits
                                                    current_height = textbox.cget("height")
                                                    textbox.configure(height=current_height + 30)
                                        except:
                                            pass
                                    
                                    # Schedule ultra-precise adjustment
                                    self.root.after(50, ultra_precise_snap)
                                    
                                    chat_frame._scrollbar.set(1.0, 1.0)
                                except:
                                    pass
                            
                            # Schedule final snap after 100ms
                            self.root.after(100, final_snap)
                            
                            # Scroll to show the expanded content
                            chat_frame._scrollbar.set(1.0, 1.0)
                        else:
                            # Fallback to old method if reference not available
                            loading_label.destroy()
                            self._add_chat_message(chat_frame, "AI Research Assistant", response, "#10B981")
                    except:
                        # Fallback to old method on any error
                        try:
                            loading_label.destroy()
                        except:
                            pass
                        self._add_chat_message(chat_frame, "AI Research Assistant", response, "#10B981")
                    
                    token_display.configure(text=f"Tokens used: {self.ai_assistant_tokens_used:,} / {self.ai_assistant_token_limit:,}")
                    
                self.root.after(0, update_ui)
                
            except Exception as e:
                def show_error():
                    try:
                        # Update the existing loading message container with error
                        if hasattr(loading_label, '_textbox'):
                            textbox = loading_label._textbox
                            error_message = f"Error: {str(e)}"
                            
                            # Update the textbox with error message
                            textbox.configure(state="normal", height=60)
                            textbox.delete("0.0", "end")
                            textbox.insert("0.0", error_message)
                            textbox.configure(state="disabled")
                            
                            # Ensure scrollbar stays hidden for errors too
                            try:
                                textbox._scrollbar.pack_forget()
                                textbox._scrollbar.configure(width=0, height=0)
                            except:
                                pass
                            
                            # Scroll to show the error
                            chat_frame._scrollbar.set(1.0, 1.0)
                        else:
                            # Fallback to old method
                            loading_label.destroy()
                            self._add_chat_message(chat_frame, "AI Research Assistant", f"Error: {str(e)}", "#DC2626")
                    except:
                        # Fallback to old method on any error
                        try:
                            loading_label.destroy()
                        except:
                            pass
                        self._add_chat_message(chat_frame, "AI Research Assistant", f"Error: {str(e)}", "#DC2626")
                self.root.after(0, show_error)
        
        # Start processing in background thread
        import threading
        thread = threading.Thread(target=process_query, daemon=True)
        thread.start()

    def _add_chat_message(self, chat_frame, sender, message, color):
        """Add a message to the chat frame with improved formatting"""
        message_frame = ctk.CTkFrame(chat_frame, fg_color="white", corner_radius=8)
        message_frame.pack(fill="x", padx=10, pady=5)
        
        # Sender label
        sender_label = ctk.CTkLabel(
            message_frame,
            text=f"{sender}:",
            font=("SF Pro Display", 12, "bold"),
            text_color=color
        )
        sender_label.pack(anchor="w", padx=15, pady=(10, 5))
        
        # Check if this is a user message or AI response
        if sender == "You":
            # Use CTkLabel for user questions (simpler, shorter text)
            message_label = ctk.CTkLabel(
                message_frame,
                text=message,
                font=("SF Pro Display", 12),
                text_color="#1F2937",
                fg_color="#F9FAFB",  # Same light gray background as AI responses
                corner_radius=6,
                justify="left",
                anchor="nw",
                wraplength=500,
                height=30,  # Fixed height to make grey area smaller
                padx=3,     # Minimal horizontal padding - text starts closer to left edge
                pady=5      # Add vertical padding inside the grey container
            )
            message_label.pack(padx=(13, 15), pady=(2, 10), anchor="w")
        else:
            # Use CTkTextbox for AI responses (complex formatting needed)
            # TEMPORARILY bypass message formatting to test links
            # formatted_message = self._format_chat_message(message)
            formatted_message = message  # Use raw message to test links
            
            # Start with small size for "thinking" messages, expand for full responses
            if "🧩 Synthesizing..." in message or len(formatted_message.strip()) < 50:
                # Small container for thinking/short messages
                estimated_height = 50
            else:
                # Calculate very generous height to prevent any scrollbars
                text_lines = formatted_message.count('\n') + 1
                char_count = len(formatted_message)
                # Much more generous calculation to ensure no scrollbars
                wrapped_lines = max(text_lines, char_count // 50 + 1)  # Assume only 50 chars per line
                estimated_height = max(100, wrapped_lines * 25 + 50)  # Very generous sizing
            
            message_textbox = ctk.CTkTextbox(
                message_frame,
                height=estimated_height,
                font=("SF Pro Display", 12),
                text_color="#1F2937",
                fg_color="#F9FAFB",  # Light gray background for AI
                corner_radius=6,
                wrap="word"
            )
            message_textbox.pack(fill="x", padx=15, pady=(0, 10))
            
            # Insert formatted text with bold support
            print(f"DEBUG: Text being passed to _insert_formatted_text: {formatted_message}")
            self._insert_formatted_text(message_textbox, formatted_message)
            message_textbox.configure(state="disabled")  # Make read-only
            
            # Completely eliminate scrollbars with multiple approaches
            try:
                # Multiple methods to ensure scrollbars are completely removed
                if hasattr(message_textbox, '_scrollbar'):
                    message_textbox._scrollbar.pack_forget()
                    message_textbox._scrollbar.grid_forget()
                    message_textbox._scrollbar.place_forget()
                    message_textbox._scrollbar.configure(width=0, height=0)
                    message_textbox._scrollbar.destroy()
                
                # Try to access and hide horizontal scrollbar too
                if hasattr(message_textbox, '_scrollbar_horizontal'):
                    message_textbox._scrollbar_horizontal.pack_forget()
                    message_textbox._scrollbar_horizontal.grid_forget()
                    message_textbox._scrollbar_horizontal.destroy()
                
                # Disable scrolling functionality completely
                message_textbox.configure(state="normal")
                message_textbox.bind("<MouseWheel>", lambda e: "break")
                message_textbox.bind("<Button-4>", lambda e: "break")  
                message_textbox.bind("<Button-5>", lambda e: "break")
                message_textbox.bind("<Shift-MouseWheel>", lambda e: "break")
                message_textbox.configure(state="disabled")
                
                # Try to modify the underlying tkinter text widget
                if hasattr(message_textbox, '_textbox'):
                    message_textbox._textbox.configure(yscrollcommand=None, xscrollcommand=None)
                    
            except Exception as e:
                pass
            
            # Store reference for dynamic resizing during streaming
            message_frame._textbox = message_textbox
        
        # Scroll to bottom
        chat_frame._scrollbar.set(1.0, 1.0)
        
        return message_frame

    def _update_chat_message_size(self, message_frame, content):
        """Dynamically update the size of a chat message container based on content"""
        try:
            if hasattr(message_frame, '_textbox'):
                textbox = message_frame._textbox
                formatted_content = self._format_chat_message(content)
                
                # Calculate new height based on content
                text_lines = formatted_content.count('\n') + 1
                char_count = len(formatted_content)
                wrapped_lines = max(text_lines, char_count // 65 + 1)
                new_height = max(60, wrapped_lines * 16 + 15)
                
                # Update textbox height
                textbox.configure(height=new_height)
        except:
            pass  # Ignore errors during dynamic resizing

    def _format_chat_message(self, message):
        """Clean and format markdown text for better readability with spacing and bullets"""
        import re
        
        # Clean up excessive markdown formatting
        formatted = message
        
        # Replace numbered ### headers with cleaner format (e.g., "### 1. **Title**" -> "1. Title")
        formatted = re.sub(r'###\s*(\d+\.)\s*\*\*(.*?)\*\*', r'\1 \2', formatted)
        formatted = re.sub(r'###\s*(\d+\.)\s*(.*?)(?=\n|$)', r'\1 \2', formatted)
        
        # Handle standalone headers (without numbers) - keep as headers, don't add bullets
        # Common headers that should remain as headers
        header_words = ['conclusion', 'introduction', 'summary', 'overview', 'background', 
                       'methodology', 'methods', 'results', 'discussion', 'recommendations',
                       'recommended practices', 'best practices', 'limitations', 'future work',
                       'next steps', 'key findings', 'implications']
        
        # Create pattern for headers that should remain as headers
        header_pattern = r'###\s*(' + '|'.join([h.replace(' ', r'\s+') for h in header_words]) + r')(?=\s*:?\s*(?:\n|$))'
        formatted = re.sub(header_pattern, r'\1', formatted, flags=re.IGNORECASE)
        
        # Convert remaining ### headers to bullet points (these are likely sub-items)
        formatted = re.sub(r'###\s*(.*?)(?=\n|$)', r'• \1', formatted)
        
        # Preserve bold formatting for titles and headings
        # Clean up excessive bold usage but keep important bold formatting
        # Remove bold from labels ending with colon (these are usually field names)
        formatted = re.sub(r'\*\*(.*?)\*\*:', r'\1:', formatted)  # Remove bold from labels ending with :
        formatted = re.sub(r'- \*\*(.*?)\*\*:', r'  • \1:', formatted)  # Clean bullet points
        
        # Keep bold formatting intact for emphasis and titles
        # The _insert_formatted_text method will handle rendering these properly
        
        # Clean up bullet points with better spacing
        formatted = re.sub(r'^- ', r'• ', formatted, flags=re.MULTILINE)
        formatted = re.sub(r'^\s*- ', r'  • ', formatted, flags=re.MULTILINE)
        
        # Add extra spacing around main sections (numbered items)
        formatted = re.sub(r'\n(\d+\.)', r'\n\n\1', formatted)
        
        # Add spacing before standalone headers
        formatted = re.sub(r'\n(Conclusion|Introduction|Summary|Overview|Background|Methodology|Methods|Results|Discussion|Recommendations|Recommended Practices|Best Practices|Limitations|Future Work|Next Steps|Key Findings|Implications)(?=\s*:?\s*(?:\n|$))', r'\n\n\1', formatted, flags=re.IGNORECASE)
        
        # Add extra spacing after bullet points for better readability
        formatted = re.sub(r'(• .+?)(\n)(• )', r'\1\n\n\3', formatted)
        
        # Add spacing around colons (for better separation of labels and content)
        formatted = re.sub(r'([^:\n]+:)(\n)', r'\1\n\n', formatted)
        
        # Improve bullet point hierarchy with better indentation
        formatted = re.sub(r'\n\s*• ', r'\n  • ', formatted)  # Consistent indentation
        
        # Add breathing room between paragraphs
        formatted = re.sub(r'(\w\.)(\n)([A-Z])', r'\1\n\n\3', formatted)  # Add space between sentences ending paragraphs
        
        # Remove excessive newlines but allow for the spacing we added
        formatted = re.sub(r'\n{4,}', r'\n\n\n', formatted)  # Max 3 newlines
        
        return formatted.strip()

    def _insert_formatted_text(self, textbox, text):
        """Insert text with bold formatting and clickable links support into a CTkTextbox"""
        import re
        import webbrowser
        
        # Enable text editing
        textbox.configure(state="normal")
        textbox.delete("1.0", "end")
        
        # Configure tags for formatting (without font - CTkTextbox doesn't allow font in tags)
        textbox.tag_config("bold", foreground="#1F2937")
        textbox.tag_config("normal", foreground="#1F2937")
        textbox.tag_config("link", foreground="#2563EB", underline=True)
        
        # Simple and direct approach - find markdown links in the text
        current_pos = 0
        link_counter = 0
        
        # Find all markdown links [text](url)
        link_pattern = r'\[([^\]]+)\]\(([^)]+)\)'
        print(f"DEBUG: Raw text being processed: {text}")
        
        for match in re.finditer(link_pattern, text):
            # Insert text before the link
            before_link = text[current_pos:match.start()]
            if before_link:
                self._insert_text_with_bold(textbox, before_link)
            
            # Extract link components
            link_text = match.group(1)
            url = match.group(2)
            print(f"DEBUG: Found markdown link - Text: '{link_text}', URL: '{url}'")
            
            # Insert the clickable link text (not the markdown)
            start_pos = textbox.index("end-1c")
            textbox.insert("end", link_text)
            end_pos = textbox.index("end-1c")
            
            # Create a unique tag for this link
            link_tag = f"clickable_link_{link_counter}"
            textbox.tag_add(link_tag, start_pos, end_pos)
            textbox.tag_config(link_tag, foreground="#2563EB", underline=True)
            
            # Bind click event with proper closure
            def make_link_handler(link_url):
                return lambda event: webbrowser.open(link_url)
            
            textbox.tag_bind(link_tag, "<Button-1>", make_link_handler(url))
            textbox.tag_bind(link_tag, "<Enter>", lambda e: textbox.configure(cursor="hand2"))
            textbox.tag_bind(link_tag, "<Leave>", lambda e: textbox.configure(cursor=""))
            
            current_pos = match.end()
            link_counter += 1
        
        # Insert remaining text after the last link
        remaining_text = text[current_pos:]
        if remaining_text:
            self._insert_text_with_bold(textbox, remaining_text)
            
        print(f"DEBUG: Found and processed {link_counter} links")
        
        # Disable editing
        textbox.configure(state="disabled")
    
    def _insert_text_with_bold(self, textbox, text):
        """Helper method to insert text with bold formatting"""
        import re
        import tkinter as tk
        
        # Split by bold markers and insert with bold formatting
        parts = re.split(r'(\*\*.*?\*\*)', text)
        
        for part in parts:
            if part.startswith('**') and part.endswith('**') and len(part) > 4:
                # Extract the text without ** markers
                bold_text = part[2:-2]
                
                # Insert with bold formatting by accessing the underlying tkinter widget
                try:
                    # Get the underlying tkinter Text widget
                    tk_text = textbox._textbox if hasattr(textbox, '_textbox') else textbox
                    
                    # Configure bold tag
                    tk_text.tag_configure("bold_text", font=("SF Pro Display", 12, "bold"))
                    
                    # Insert bold text
                    start_pos = tk_text.index("end-1c")
                    tk_text.insert("end", bold_text)
                    end_pos = tk_text.index("end-1c")
                    tk_text.tag_add("bold_text", start_pos, end_pos)
                    
                except Exception as e:
                    print(f"DEBUG: Bold formatting failed, using fallback: {e}")
                    # Fallback to uppercase for emphasis
                    textbox.insert("end", bold_text.upper(), "normal")
            else:
                # Regular text
                textbox.insert("end", part, "normal")

    def _show_token_limit_popup(self):
        """Show popup when token limit is reached"""
        limit_dialog = ctk.CTkToplevel(self.root)
        limit_dialog.transient(self.root)
        limit_dialog.attributes('-topmost', True)
        limit_dialog.grab_set()
        limit_dialog.title("Token Limit Reached")
        limit_dialog.geometry("400x250")
        limit_dialog.configure(fg_color="#F8FAFC")
        limit_dialog.resizable(False, False)
        
        # Center the dialog
        limit_dialog.update_idletasks()
        dialog_width = 400
        dialog_height = 250
        screen_width = limit_dialog.winfo_screenwidth()
        screen_height = limit_dialog.winfo_screenheight()
        center_x = int(screen_width/2 - dialog_width/2)
        center_y = int(screen_height/2 - dialog_height/2)
        limit_dialog.geometry(f"{dialog_width}x{dialog_height}+{center_x}+{center_y}")
        
        # Dialog content
        content_frame = ctk.CTkFrame(limit_dialog, fg_color="white", corner_radius=15)
        content_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        # Warning icon
        ctk.CTkLabel(
            content_frame,
            text="⚠️",
            font=("SF Pro Display", 50),
            text_color="#F59E0B"
        ).pack(pady=(20, 10))
        
        # Message
        ctk.CTkLabel(
            content_frame,
            text="Token Limit Reached",
            font=("SF Pro Display", 18, "bold"),
            text_color="#1F2937"
        ).pack(pady=(0, 10))
        
        ctk.CTkLabel(
            content_frame,
            text="You have reached the 5 million token limit\nfor the AI Research Assistant.",
            font=("SF Pro Display", 14),
            text_color="#6B7280",
            justify="center"
        ).pack(pady=(0, 20))
        
        # OK button
        ctk.CTkButton(
            content_frame,
            text="OK",
            command=limit_dialog.destroy,
            fg_color="#F59E0B",
            hover_color="#D97706",
            width=100,
            height=35,
            font=("SF Pro Display", 14, "bold")
        ).pack(pady=(0, 15))
        
        # Show dialog
        limit_dialog.deiconify()
        limit_dialog.wait_window()

    def _create_formatting_toolbar(self, parent, textbox):
        """Create a formatting toolbar with text editing tools"""
        toolbar = ctk.CTkFrame(parent, fg_color="#E5E7EB", corner_radius=5, height=35)
        toolbar.target_textbox = textbox  # Will be set after textbox creation
        
        # Undo button
        undo_btn = ctk.CTkButton(
            toolbar,
            text="↶ Undo",
            command=lambda: self._undo_text(toolbar.target_textbox),
            width=60,
            height=25,
            font=("SF Pro Display", 11),
            fg_color="#6B7280",
            hover_color="#4B5563"
        )
        undo_btn.pack(side="left", padx=(5, 2), pady=5)
        
        # Separator
        separator1 = ctk.CTkFrame(toolbar, width=1, height=20, fg_color="#9CA3AF")
        separator1.pack(side="left", padx=2, pady=7)
        
        # Bold button
        bold_btn = ctk.CTkButton(
            toolbar,
            text="B",
            command=lambda: self._format_text(toolbar.target_textbox, "bold"),
            width=30,
            height=25,
            font=("SF Pro Display", 11, "bold"),
            fg_color="#374151",
            hover_color="#1F2937"
        )
        bold_btn.pack(side="left", padx=2, pady=5)
        
        # Italic button
        italic_btn = ctk.CTkButton(
            toolbar,
            text="I",
            command=lambda: self._format_text(toolbar.target_textbox, "italic"),
            width=30,
            height=25,
            font=("SF Pro Display", 11, "italic"),
            fg_color="#374151",
            hover_color="#1F2937"
        )
        italic_btn.pack(side="left", padx=2, pady=5)
        
        # Underline button
        underline_btn = ctk.CTkButton(
            toolbar,
            text="U",
            command=lambda: self._format_text(toolbar.target_textbox, "underline"),
            width=30,
            height=25,
            font=("SF Pro Display", 11, "underline"),
            fg_color="#374151",
            hover_color="#1F2937"
        )
        underline_btn.pack(side="left", padx=2, pady=5)
        
        # Separator
        separator2 = ctk.CTkFrame(toolbar, width=1, height=20, fg_color="#9CA3AF")
        separator2.pack(side="left", padx=2, pady=7)
        
        # Bullet list button
        bullet_btn = ctk.CTkButton(
            toolbar,
            text="Bulleted List",
            command=lambda: self._format_list(toolbar.target_textbox, "bullet"),
            width=50,
            height=25,
            font=("SF Pro Display", 10),
            text_color="#313337",
            fg_color="#E8F6F6",
            hover_color="#E2F7F6"
        )
        bullet_btn.pack(side="left", padx=2, pady=5)
        
        # Number list button
        number_btn = ctk.CTkButton(
            toolbar,
            text="Numbered List",
            command=lambda: self._format_list(toolbar.target_textbox, "number"),
            width=50,
            height=25,
            font=("SF Pro Display", 10),
            text_color="#313337",
            fg_color="#E8F6F6",
            hover_color="#EEF0F7"
        )
        number_btn.pack(side="left", padx=2, pady=5)
        
        return toolbar

    def _undo_text(self, textbox):
        """Implement undo functionality"""
        try:
            # CustomTkinter textboxes use _textbox attribute for the underlying Tkinter Text widget
            textbox._textbox.edit_undo()
        except:
            pass  # No undo history

    def _format_text(self, textbox, format_type):
        """Apply text formatting (bold, italic, underline)"""
        try:
            # Get current selection
            selection = textbox.tag_ranges("sel")
            if not selection:
                return
                
            start, end = selection[0], selection[1]
            
            # Get current text and apply formatting
            if format_type == "bold":
                # For simplicity, we'll wrap selected text with markdown-style formatting
                current_text = textbox.get(start, end)
                if not current_text.startswith("**"):
                    formatted_text = f"**{current_text}**"
                else:
                    formatted_text = current_text.replace("**", "")
                textbox.delete(start, end)
                textbox.insert(start, formatted_text)
                
            elif format_type == "italic":
                current_text = textbox.get(start, end)
                if not current_text.startswith("*"):
                    formatted_text = f"*{current_text}*"
                else:
                    formatted_text = current_text.replace("*", "")
                textbox.delete(start, end)
                textbox.insert(start, formatted_text)
                
            elif format_type == "underline":
                current_text = textbox.get(start, end)
                if not current_text.startswith("_"):
                    formatted_text = f"_{current_text}_"
                else:
                    formatted_text = current_text.replace("_", "")
                textbox.delete(start, end)
                textbox.insert(start, formatted_text)
                
        except Exception as e:
            pass  # Selection handling failed

    def _format_list(self, textbox, list_type):
        """Apply list formatting (bullet or numbered) to selected lines or current line"""
        try:
            # Check if there's a text selection
            try:
                sel_start = textbox.index("sel.first")
                sel_end = textbox.index("sel.last")
                has_selection = True
            except:
                has_selection = False
            
            if has_selection:
                # Apply formatting to all selected lines
                start_line = int(sel_start.split('.')[0])
                end_line = int(sel_end.split('.')[0])
                
                # Process lines from bottom to top to maintain correct indices
                for line_num in range(end_line, start_line - 1, -1):
                    line_start = f"{line_num}.0"
                    line_end = f"{line_num}.end"
                    
                    # Get current line text
                    line_text = textbox.get(line_start, line_end).strip()
                    
                    # Skip empty lines
                    if not line_text:
                        continue
                    
                    if list_type == "bullet":
                        if not line_text.startswith("• "):
                            new_text = f"• {line_text}"
                        else:
                            new_text = line_text[2:]  # Remove bullet
                    else:  # numbered list
                        if not line_text.startswith("1. "):
                            new_text = f"1. {line_text}"
                        else:
                            new_text = line_text[3:]  # Remove number
                    
                    # Replace line
                    textbox.delete(line_start, line_end)
                    textbox.insert(line_start, new_text)
            else:
                # No selection - apply to current line only (original behavior)
                cursor_pos = textbox.index("insert")
                line_start = cursor_pos.split('.')[0] + '.0'
                line_end = cursor_pos.split('.')[0] + '.end'
                
                # Get current line text
                line_text = textbox.get(line_start, line_end).strip()
                
                if list_type == "bullet":
                    if not line_text.startswith("• "):
                        new_text = f"• {line_text}"
                    else:
                        new_text = line_text[2:]  # Remove bullet
                else:  # numbered list
                    if not line_text.startswith("1. "):
                        new_text = f"1. {line_text}"
                    else:
                        new_text = line_text[3:]  # Remove number
                
                # Replace line
                textbox.delete(line_start, line_end)
                textbox.insert(line_start, new_text)
            
        except Exception as e:
            pass  # Line formatting failed

    def _handle_chat_popup_streaming(self, entry, textbox, sel_label, send_btn):
        """Handle chat popup with real-time streaming"""
        instr = entry.get().strip()
        if not instr:
            return

        # Check if API key is required and available
        current_model = self.llm_model.get()
        if not self.openai_api_key.get():
            messagebox.showwarning("API Key Required", "Please set your OpenAI API key first.")
            self.open_llm_settings()
            return

        if sel_label == "Objective":
            v_idx = int(self.version_var.get())
            current = self.objectives_versions[0][v_idx]
            is_objective = True
        else:
            t_idx = self.task_labels.index(sel_label) - 1
            block = self.task_blocks[t_idx]
            
            title_textbox, body_textbox, deliverable_textbox = textbox
            current = body_textbox.get("0.0", "end-1c").strip()
            is_objective = False

        content_type = "objective body" if is_objective else "task body"
        
        # Format prompt for GPT-5
        prompt = f"""You are a helpful assistant for editing proposal content.

Here is the current {content_type} text:

{current}

Instruction: {instr}

Return only the updated {content_type} text. Do not include titles, headers, or deliverable sections."""

        # Get the appropriate textbox for real-time updates
        if is_objective:
            title_textbox, body_textbox = textbox
            target_textbox = body_textbox
        else:
            title_textbox, body_textbox, deliverable_textbox = textbox
            target_textbox = body_textbox

        # Disable send button and show progress
        send_btn.configure(state="disabled", text="⏳ Processing...")
        
        # Enable the textbox for updates
        target_textbox.configure(state="normal")
        target_textbox.delete("0.0", "end")
        
        # Show loading indicator
        target_textbox.insert("0.0", "🤖 AI is thinking...")
        target_textbox.update()

        def streaming_callback(chunk, full_text):
            """Callback function for streaming updates"""
            def update_ui():
                try:
                    # Get client, treatment, and indication values
                    try:
                        client = self._get_client_company_value()
                        treatment = self.treatment_entry.get() if hasattr(self, 'treatment_entry') else ""
                        indication = self.indication_entry.get() if hasattr(self, 'indication_entry') else ""
                    except:
                        client = ""
                        treatment = ""
                        indication = ""
                        
                    # Apply replacements to the full text
                    replaced_text = (
                        full_text
                        .replace("[Client]", client)
                        .replace("[Treatment]", treatment)
                        .replace("[Indication]", indication)
                    )
                    
                    # Format the text to remove excessive markdown
                    formatted_text = self._format_chat_message(replaced_text)
                    
                    # Update the textbox with the current progress
                    target_textbox.delete("0.0", "end")
                    display_text = formatted_text.strip()
                    if display_text:
                        display_text += " ▋"  # Add cursor to show it's still typing
                    target_textbox.insert("0.0", display_text)
                    target_textbox.see("end")  # Scroll to bottom
                    target_textbox.update()
                except:
                    pass  # Ignore errors during streaming updates
            
            # Schedule UI update on main thread
            self.root.after(0, update_ui)

        def run_streaming():
            """Run the streaming LLM call in a separate thread"""
            try:
                # Call the appropriate streaming method
                if hasattr(self.llm, 'invoke_streaming'):
                    final_text = self.llm.invoke_streaming(prompt, streaming_callback)
                else:
                    # Fallback to non-streaming
                    final_text = self.llm.invoke(prompt)
                    final_text = final_text if isinstance(final_text, str) else final_text.generations[0][0].text
                    streaming_callback("", final_text.strip())

                # Final update with complete text
                def final_update():
                    try:
                        # Get client, treatment, and indication values
                        try:
                            client = self._get_client_company_value()
                            treatment = self.treatment_entry.get() if hasattr(self, 'treatment_entry') else ""
                            indication = self.indication_entry.get() if hasattr(self, 'indication_entry') else ""
                        except:
                            client = ""
                            treatment = ""
                            indication = ""
                            
                        replaced_updated = (
                            final_text.strip()
                            .replace("[Client]", client)
                            .replace("[Treatment]", treatment)
                            .replace("[Indication]", indication)
                        )

                        # Format the final text for display
                        formatted_final_text = self._format_chat_message(replaced_updated)

                        # Update the data structures
                        if is_objective:
                            v_idx = int(self.version_var.get())
                            self.objectives_versions[0][v_idx] = replaced_updated.strip()
                        else:
                            t_idx = self.task_labels.index(sel_label) - 1
                            block = self.task_blocks[t_idx]
                            
                            current_title = title_textbox.get("0.0", "end-1c").strip()
                            current_deliverable = deliverable_textbox.get("0.0", "end-1c").strip()
                            
                            v_idx = int(self.version_var.get())
                            if v_idx < len(block.version_bodies):
                                block.version_bodies[v_idx] = replaced_updated.strip() + ("\n\n" + current_deliverable if current_deliverable else "")
                            
                            block.selected_text = f"{current_title}\n\n{replaced_updated.strip()}\n\n{current_deliverable}"

                        # Final textbox update and disable with formatted text
                        target_textbox.delete("0.0", "end")
                        target_textbox.insert("0.0", formatted_final_text.strip())
                        target_textbox.configure(state="disabled")
                        
                        # Clear the entry and re-enable button
                        entry.delete(0, "end")
                        send_btn.configure(state="normal", text="Submit")
                        
                    except Exception as e:
                        target_textbox.delete("0.0", "end")
                        target_textbox.insert("0.0", f"Error: {str(e)}")
                        target_textbox.configure(state="disabled")
                        send_btn.configure(state="normal", text="Submit")

                self.root.after(0, final_update)

            except Exception as e:
                def error_update():
                    target_textbox.delete("0.0", "end")
                    target_textbox.insert("0.0", f"Error: {str(e)}")
                    target_textbox.configure(state="disabled")
                    send_btn.configure(state="normal", text="Submit")
                
                self.root.after(0, error_update)

        # Start streaming in a separate thread
        thread = threading.Thread(target=run_streaming, daemon=True)
        thread.start()

    def _show_preview_warning(self):
        """Show warning dialog for first-time preview/edit usage"""
        # Create warning dialog
        warning_dialog = ctk.CTkToplevel(self.root)
        warning_dialog.transient(self.root)
        warning_dialog.attributes('-topmost', True)
        warning_dialog.grab_set()
        warning_dialog.title("Important Reminder")
        warning_dialog.geometry("550x320")
        warning_dialog.configure(fg_color="#F8FAFC")
        warning_dialog.resizable(False, False)
        
        # Center the dialog
        warning_dialog.update_idletasks()
        dialog_width = 550
        dialog_height = 320
        screen_width = warning_dialog.winfo_screenwidth()
        screen_height = warning_dialog.winfo_screenheight()
        center_x = int(screen_width/2 - dialog_width/2)
        center_y = int(screen_height/2 - dialog_height/2)
        warning_dialog.geometry(f"{dialog_width}x{dialog_height}+{center_x}+{center_y}")
        
        # Result to track user choice
        result = {"proceed": False}
        
        # Warning dialog content
        content_frame = ctk.CTkFrame(warning_dialog, fg_color="white", corner_radius=15)
        content_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        # Warning icon
        ctk.CTkLabel(
            content_frame,
            text="⚠️",
            font=("SF Pro Display", 50),
            text_color="#F59E0B"
        ).pack(pady=(20, 10))
        
        # Warning message
        ctk.CTkLabel(
            content_frame,
            text="Please make sure the input Client Company,\nIndication, and Treatment are correct.",
            font=("SF Pro Display", 16, "bold"),
            text_color="#1F2937",
            justify="center"
        ).pack(pady=(0, 20))
        
        # Additional instruction
        ctk.CTkLabel(
            content_frame,
            text="These values will be used to replace placeholders\nin the selected template.",
            font=("SF Pro Display", 14),
            text_color="#6B7280",
            justify="center"
        ).pack(pady=(0, 25))
        
        # Button container
        button_frame = ctk.CTkFrame(content_frame, fg_color="transparent")
        button_frame.pack(pady=(0, 20))
        
        # Go Back button
        def go_back():
            result["proceed"] = False
            warning_dialog.destroy()
            
        ctk.CTkButton(
            button_frame,
            text="← Go Back",
            command=go_back,
            fg_color="#6B7280",
            hover_color="#4B5563",
            width=120,
            height=40,
            font=("SF Pro Display", 14, "bold")
        ).pack(side="left", padx=(0, 15))
        
        # Proceed button
        def proceed():
            result["proceed"] = True
            warning_dialog.destroy()
            
        ctk.CTkButton(
            button_frame,
            text="✓ Continue",
            command=proceed,
            fg_color="#00B7AA",
            hover_color="#97EAE4",
            width=120,
            height=40,
            font=("SF Pro Display", 14, "bold")
        ).pack(side="left")
        
        # Show dialog and wait
        warning_dialog.deiconify()
        warning_dialog.wait_window()
        
        return result["proceed"]

    def _show_client_company_required_popup(self):
        """Show popup when no client company is selected"""
        # Create error dialog
        error_dialog = ctk.CTkToplevel(self.root)
        error_dialog.transient(self.root)
        error_dialog.attributes('-topmost', True)
        error_dialog.grab_set()
        error_dialog.title("Client Company Required")
        error_dialog.geometry("450x250")
        error_dialog.configure(fg_color="#F8FAFC")
        error_dialog.resizable(False, False)
        
        # Center the dialog
        error_dialog.update_idletasks()
        dialog_width = 450
        dialog_height = 250
        screen_width = error_dialog.winfo_screenwidth()
        screen_height = error_dialog.winfo_screenheight()
        center_x = int(screen_width/2 - dialog_width/2)
        center_y = int(screen_height/2 - dialog_height/2)
        error_dialog.geometry(f"{dialog_width}x{dialog_height}+{center_x}+{center_y}")
        
        # Error dialog content
        content_frame = ctk.CTkFrame(error_dialog, fg_color="white", corner_radius=15)
        content_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        # Error icon
        ctk.CTkLabel(
            content_frame,
            text="❌",
            font=("SF Pro Display", 50),
            text_color="#DC2626"
        ).pack(pady=(20, 10))
        
        # Error message
        ctk.CTkLabel(
            content_frame,
            text="Please select Client Company first.",
            font=("SF Pro Display", 16, "bold"),
            text_color="#1F2937",
            justify="center"
        ).pack(pady=(0, 30))
        
        # OK button
        ctk.CTkButton(
            content_frame,
            text="OK",
            command=error_dialog.destroy,
            fg_color="#DC2626",
            hover_color="#B91C1C",
            width=120,
            height=40,
            font=("SF Pro Display", 14, "bold")
        ).pack(pady=(0, 20))
        
        # Show dialog and wait
        error_dialog.deiconify()
        error_dialog.wait_window()

    def _handle_chat_popup(self, entry, textbox, sel_label):
        instr = entry.get().strip()
        if not instr:
            return



        if sel_label == "Objective":
            v_idx = int(self.version_var.get())
            # Only get the body content for objectives
            current = self.objectives_versions[0][v_idx]
            is_objective = True
        else:
            t_idx = self.task_labels.index(sel_label) - 1
            block = self.task_blocks[t_idx]
            
            # Get only the body content from the task
            title_textbox, body_textbox, deliverable_textbox = textbox
            current = body_textbox.get("0.0", "end-1c").strip()
            is_objective = False

        content_type = "objective body" if is_objective else "task body"
        
        # Format prompt for GPT-5
        prompt = f"""You are a helpful assistant for editing proposal content.

Here is the current {content_type} text:

{current}

Instruction: {instr}

Return only the updated {content_type} text. Do not include titles, headers, or deliverable sections."""

        try:
            res = self._invoke_llm_safely(prompt)
            updated = res if isinstance(res, str) else res.generations[0][0].text
            updated = updated.strip()
        except Exception as e:
            messagebox.showerror("LLM Error", f"Error: {str(e)}")
            return

        # Get client, treatment, and indication values safely
        try:
            client = self._get_client_company_value()
            treatment = self.treatment_entry.get() if hasattr(self, 'treatment_entry') else ""
            indication = self.indication_entry.get() if hasattr(self, 'indication_entry') else ""
        except:
            client = ""
            treatment = ""
            indication = ""
            
        replaced_updated = (
            updated
            .replace("[Client]", client)
            .replace("[Treatment]", treatment)
            .replace("[Indication]", indication)
        )

        if is_objective:
            v_idx = int(self.version_var.get())
            # Only update the objective body, keep title unchanged
            self.objectives_versions[0][v_idx] = replaced_updated.strip()
            
            # Update only the body textbox
            title_textbox, body_textbox = textbox
            
            body_textbox.configure(state="normal")
            body_textbox.delete("0.0", "end")
            body_textbox.insert("0.0", replaced_updated.strip())
            body_textbox.configure(state="disabled")
        else:
            # For tasks - only update the body content, keep title and deliverable unchanged
            t_idx = self.task_labels.index(sel_label) - 1
            block = self.task_blocks[t_idx]
            
            # Get current title and deliverable to preserve them
            title_textbox, body_textbox, deliverable_textbox = textbox
            current_title = title_textbox.get("0.0", "end-1c").strip()
            current_deliverable = deliverable_textbox.get("0.0", "end-1c").strip()
            
            # Update only the body content
            v_idx = int(self.version_var.get())
            if v_idx < len(block.version_bodies):
                # Reconstruct the version body with updated body content but same deliverable
                block.version_bodies[v_idx] = replaced_updated.strip() + ("\n\n" + current_deliverable if current_deliverable else "")
            
            # Update the selected_text property
            block.selected_text = f"{current_title}\n\n{replaced_updated.strip()}\n\n{current_deliverable}"
            
            # Update only the body textbox
            body_textbox.configure(state="normal")
            body_textbox.delete("0.0", "end")
            body_textbox.insert("0.0", replaced_updated.strip())
            # Adjust height after updating content
            body_textbox.after(100, lambda: adjust_body_height() if 'adjust_body_height' in locals() else None)
            body_textbox.configure(state="disabled")
            
        entry.delete(0, "end")

    def _save_edited_section(self, textbox, sel_label, popup):
        if sel_label == "Objective":
            # For objectives with separate title and body textboxes
            title_textbox, body_textbox = textbox
            title_text = title_textbox.get("0.0", "end-1c").strip()
            body_text = body_textbox.get("0.0", "end-1c").strip()
            
            v_idx = int(self.version_var.get())
            self.objectives_titles[0][v_idx] = title_text
            self.objectives_versions[0][v_idx] = body_text
        else:
            # For regular tasks with separate title, body, and deliverable textboxes
            title_textbox, body_textbox, deliverable_textbox = textbox
            title_text = title_textbox.get("0.0", "end-1c").strip()
            body_text = body_textbox.get("0.0", "end-1c").strip()
            deliverable_text = deliverable_textbox.get("0.0", "end-1c").strip()
            
            # Combine the texts for the selected_text property
            combined_text = f"{title_text}\n\n{body_text}"
            if deliverable_text:
                combined_text += f"\n\n{deliverable_text}"
                
            t_idx = self.task_labels.index(sel_label) - 1
            block = self.task_blocks[t_idx]
            
            # Update the selected_text
            block.selected_text = combined_text
            
            # Also update the version_titles and version_bodies arrays
            v_idx = int(self.version_var.get())
            
            # Update the arrays
            if v_idx < len(block.version_titles):
                block.version_titles[v_idx] = title_text
            else:
                block.version_titles.append(title_text)
                
            # For the body, include the deliverable at the end
            combined_body = body_text
            if deliverable_text:
                combined_body += f"\n\n{deliverable_text}"
                
            if v_idx < len(block.version_bodies):
                block.version_bodies[v_idx] = combined_body
            else:
                block.version_bodies.append(combined_body)
        
        popup.destroy()

    def _highlight_missing_fields(self):
        """Highlight missing required fields in red and return True if any are missing"""
        missing_fields = []
        
        # Clear any existing error highlighting first
        self._clear_field_errors()
        
        # Check client company
        client_value = self._get_client_company_value()
        if client_value == "Other (Custom)":
            client_value = self._get_custom_client_name()
            if not client_value:
                missing_fields.append("client_company")
        elif not client_value:
            missing_fields.append("client_company")
            
        # Check title
        if not self.title_entry.get().strip():
            missing_fields.append("title")
            
        # Check writer
        if not self.writer_var.get().strip() or self.writer_var.get().startswith("Select "):
            missing_fields.append("writer")
            
        # Check proposal type
        if not self.proposal_type_var.get().strip() or self.proposal_type_var.get().startswith("Select "):
            missing_fields.append("proposal_type")
            
        # Check indication
        if not self.indication_entry.get().strip():
            missing_fields.append("indication")
            
        # Check treatment (if exists)
        if hasattr(self, 'treatment_entry') and not self.treatment_entry.get().strip():
            missing_fields.append("treatment")
            
        # Check proposal number
        if not self.number_entry.get().strip():
            missing_fields.append("number")
            
        # Check client lead
        if not self.lead_entry.get().strip():
            missing_fields.append("lead")
            
        # Check client email
        if not self.client_email_entry.get().strip():
            missing_fields.append("client_email")
            
        # Check client role
        if not self.client_role_entry.get().strip():
            missing_fields.append("client_role")
            
        # Check template selection
        if not self.template_var.get().strip() or self.template_var.get().startswith("Select "):
            missing_fields.append("template")
        
        # Highlight missing fields
        for field in missing_fields:
            self._highlight_field_error(field)
            
        return len(missing_fields) > 0
    
    def _highlight_field_error(self, field_name):
        """Highlight a specific field in red to indicate error"""
        error_color = "#FF4444"  # Red color for errors
        
        if field_name == "client_company":
            # Highlight the currently active client company field
            if hasattr(self, 'new_company_var') and self.new_company_var.get():
                # New company mode - highlight text entry
                self.client_company_text_entry.configure(border_color=error_color)
            else:
                # Dropdown mode - highlight dropdown
                self.client_company_entry.configure(button_color=error_color)
        elif field_name == "title":
            self.title_entry.configure(border_color=error_color)
        elif field_name == "writer":
            # For dropdown, use button_color to create red highlighting
            if hasattr(self, 'writer_dropdown'):
                self.writer_dropdown.configure(button_color=error_color)
        elif field_name == "proposal_type":
            if hasattr(self, 'proposal_type_menu'):
                self.proposal_type_menu.configure(button_color=error_color)
        elif field_name == "indication":
            self.indication_entry.configure(border_color=error_color)
        elif field_name == "treatment":
            if hasattr(self, 'treatment_entry'):
                self.treatment_entry.configure(border_color=error_color)
        elif field_name == "number":
            self.number_entry.configure(border_color=error_color)
        elif field_name == "lead":
            self.lead_entry.configure(border_color=error_color)
        elif field_name == "client_email":
            self.client_email_entry.configure(border_color=error_color)
        elif field_name == "client_role":
            self.client_role_entry.configure(border_color=error_color)
        elif field_name == "template":
            if hasattr(self, 'template_dropdown'):
                self.template_dropdown.configure(button_color=error_color)
    
    def _clear_field_errors(self):
        """Clear error highlighting from all fields"""
        default_border_color = "#D1D5DB"  # Default border color
        default_fg_color = ["#3B8ED0", "#1F6AA5"]  # Default blue theme colors for dropdowns
        
        # Clear all entry fields
        self.client_company_entry.configure(button_color=default_border_color)
        if hasattr(self, 'client_company_text_entry'):
            self.client_company_text_entry.configure(border_color=default_border_color)
        self.title_entry.configure(border_color=default_border_color)
        self.indication_entry.configure(border_color=default_border_color)
        if hasattr(self, 'treatment_entry'):
            self.treatment_entry.configure(border_color=default_border_color)
        self.number_entry.configure(border_color=default_border_color)
        self.lead_entry.configure(border_color=default_border_color)
        self.client_email_entry.configure(border_color=default_border_color)
        self.client_role_entry.configure(border_color=default_border_color)
        
        # Clear dropdown fields using button_color - use grey default colors
        default_button_color = ["#979DA2", "#565B5E"]  # Default grey theme colors for dropdown buttons
        if hasattr(self, 'writer_dropdown'):
            self.writer_dropdown.configure(button_color=default_button_color)
        if hasattr(self, 'proposal_type_menu'):
            self.proposal_type_menu.configure(button_color=default_button_color)
        if hasattr(self, 'template_dropdown'):
            self.template_dropdown.configure(button_color=default_button_color)
    
    def _clear_field_error_on_change(self, field_attr):
        """Clear error highlighting for a specific field when user types"""
        default_border_color = "#D1D5DB"
        
        if hasattr(self, field_attr):
            field = getattr(self, field_attr)
            if hasattr(field, 'configure'):
                field.configure(border_color=default_border_color)
    
    def _clear_dropdown_error_on_change(self, var_attr):
        """Clear error highlighting for dropdown when selection changes"""
        # Use the default grey theme colors for dropdown buttons
        default_button_color = ["#979DA2", "#565B5E"]  # Default grey theme colors
        
        if var_attr == "writer_var" and hasattr(self, 'writer_dropdown'):
            self.writer_dropdown.configure(button_color=default_button_color)
        elif var_attr == "proposal_type_var" and hasattr(self, 'proposal_type_menu'):
            self.proposal_type_menu.configure(button_color=default_button_color)
        elif var_attr == "template_var" and hasattr(self, 'template_dropdown'):
            self.template_dropdown.configure(button_color=default_button_color)
    
    def _clear_client_company_error(self):
        """Clear error highlighting for client company field"""
        default_border_color = "#D1D5DB"
        self.client_company_entry.configure(button_color=default_border_color)
        if hasattr(self, 'client_company_text_entry'):
            self.client_company_text_entry.configure(border_color=default_border_color)

    def _validate_highlighted_text(self):
        """Check for unmodified blue highlighted text in selected tasks/objectives"""
        import re
        
        # Define the pattern for blue highlighted words
        highlight_pattern = r'\b(YEAR|SEARCH|DATABASE|DATE|COMPETITOR|VALUE)\b'
        
        issues = []
        
        # Check objectives
        if self.objectives_versions:
            obj_idx = self.last_objective_version
            if obj_idx < len(self.objectives_versions[0]):
                objective_text = self.objectives_versions[0][obj_idx]
                matches = re.findall(highlight_pattern, objective_text)
                if matches:
                    issues.append(f"Objective: Contains unmodified text - {', '.join(set(matches))}")
        
        # Check tasks
        for i, task_block in enumerate(self.task_blocks):
            # Use the task's own selected version index, not the global version dropdown
            current_version = getattr(task_block, 'selected_version_index', 0)
                
            if current_version < len(task_block.version_bodies):
                task_text = task_block.version_bodies[current_version]
                matches = re.findall(highlight_pattern, task_text)
                if matches:
                    issues.append(f"Task {i+1}: Contains unmodified text - {', '.join(set(matches))}")
        
        # If issues found, show warning dialog
        if issues:
            return self._show_highlighted_text_warning(issues)
        
        return True
    
    def _show_highlighted_text_warning(self, issues):
        """Show warning dialog for unmodified highlighted text"""
        # Create warning dialog
        warning_dialog = ctk.CTkToplevel(self.root)
        warning_dialog.transient(self.root)
        warning_dialog.attributes('-topmost', True)
        warning_dialog.grab_set()
        warning_dialog.title("Unmodified Template Text Found")
        warning_dialog.geometry("650x500")
        warning_dialog.configure(fg_color="#F8FAFC")
        warning_dialog.resizable(False, False)
        
        # Center the dialog
        warning_dialog.update_idletasks()
        dialog_width = 650
        dialog_height = 500
        screen_width = warning_dialog.winfo_screenwidth()
        screen_height = warning_dialog.winfo_screenheight()
        center_x = int(screen_width/2 - dialog_width/2)
        center_y = int(screen_height/2 - dialog_height/2)
        warning_dialog.geometry(f"{dialog_width}x{dialog_height}+{center_x}+{center_y}")
        
        # Result to track user choice
        result = {"proceed": False}
        
        # Warning dialog content
        content_frame = ctk.CTkFrame(warning_dialog, fg_color="white", corner_radius=15)
        content_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        # Warning icon
        ctk.CTkLabel(
            content_frame,
            text="⚠️",
            font=("SF Pro Display", 50),
            text_color="#F59E0B"
        ).pack(pady=(20, 10))
        
        # Warning title
        ctk.CTkLabel(
            content_frame,
            text="Unmodified Template Text Found",
            font=("SF Pro Display", 18, "bold"),
            text_color="#1F2937",
            justify="center"
        ).pack(pady=(0, 15))
        
        # Issues list frame
        issues_frame = ctk.CTkScrollableFrame(content_frame, height=200, fg_color="#F8FAFC")
        issues_frame.pack(fill="x", padx=20, pady=(0, 20))
        
        # Display issues
        for issue in issues:
            ctk.CTkLabel(
                issues_frame,
                text=f"• {issue}",
                font=("SF Pro Display", 14),
                text_color="#DC2626",
                justify="left",
                anchor="w"
            ).pack(fill="x", pady=2)
        
        # Button container
        button_frame = ctk.CTkFrame(content_frame, fg_color="transparent")
        button_frame.pack(pady=(0, 20))
        
        # Go Back button
        def go_back():
            result["proceed"] = False
            warning_dialog.destroy()
            
        ctk.CTkButton(
            button_frame,
            text="← Go Back & Edit",
            command=go_back,
            fg_color="#6B7280",
            hover_color="#4B5563",
            width=140,
            height=40,
            font=("SF Pro Display", 14, "bold")
        ).pack(side="left", padx=(0, 15))
        
        # Proceed button
        def proceed():
            result["proceed"] = True
            self.highlight_unmodified_text = True  # Set flag to highlight unmodified text
            warning_dialog.destroy()
            
        ctk.CTkButton(
            button_frame,
            text="✓ Generate Anyway",
            command=proceed,
            fg_color="#F97316",
            hover_color="#EA580C",
            width=140,
            height=40,
            font=("SF Pro Display", 14, "bold")
        ).pack(side="left")
        
        # Show dialog and wait
        warning_dialog.deiconify()
        warning_dialog.wait_window()
        
        return result["proceed"]

    def run_generator(self):
        """Generate the proposal document"""
        # Save current task data
        current_label = self.task_var.get()
        if current_label.startswith("Task"):
            idx = int(current_label.split()[1]) - 1
            if 0 <= idx < len(self.task_blocks):
                raw_budget = self.budget_entry.get().strip().lstrip("$").replace(",", "")
                self.task_blocks[idx].budget = raw_budget
                self.task_blocks[idx].timeline = self.timeline_entry.get().strip()

        # Validate required fields and highlight missing ones
        if self._highlight_missing_fields():
            messagebox.showerror("Error", "Please fill in all required fields and make selections.")
            return
        
        # Check for unmodified blue highlighted text
        self.highlight_unmodified_text = False
        if not self._validate_highlighted_text():
            return
        

        # Determine which template to use based on selection
        template_selection = self.template_var.get().strip()
        client_value = self._get_client_company_value()
        
        if template_selection == "Client Proposal Template":
            # Use client-specific template from Client_Templates folder
            if client_value == "Other (Custom)":
                # For custom clients, ask for template file
                template_file = self._get_custom_template_file()
                if not template_file:
                    return
            else:
                # Generate template filename from client name in Client_Templates folder
                template_file = self._get_client_template_filename(client_value)
        else:
            # Use default AESARA template (in main folder)
            template_file = TEMPLATE_PATH
            
        if template_file is None:
            return  # User cancelled template selection     
            
        # Check if template file exists
        if not os.path.exists(template_file):
            # Show error with suggestion to create the template
            self._show_template_not_found_error(template_file, client_value, template_selection)
            return

        # Get writer information
        writer_name = self.writer_var.get()
        if writer_name == "Jaymin Patel, PharmD":
            writer_email = "jaymin@aesara.com"
            writer_title = "Associate Director"
        else:
            writer_email = "fadi.manuel@aesara.com"
            writer_title = "Manager"

        def insert_blank_before_deliverable(text):
            lines = text.splitlines()
            idx = len(lines) - 1
            while idx >= 0 and not lines[idx].strip():
                idx -= 1
            if idx <= 0:
                return text
            if lines[idx - 1].strip() == "":
                return "\n".join(lines)
            new_lines = lines[:idx] + [""] + [lines[idx]]
            return "\n".join(new_lines)

        # Process objective - use the stored objective version
        if self.objectives_versions:
            obj_idx = self.last_objective_version
            
            # Ensure the index is valid
            if obj_idx >= len(self.objectives_titles[0]):
                obj_idx = 0

            # For client template, we want just the body text without the title
            # and preserve only user-added line breaks
            if template_selection == "Client Proposal Template":
                objective_text = self.objectives_versions[0][obj_idx].strip()
            else:
                # For other templates, keep the original format with title
                raw_obj_title = self.objectives_titles[0][obj_idx]
                raw_obj_body  = self.objectives_versions[0][obj_idx]
                raw_obj = f"{raw_obj_title}\n\n{raw_obj_body}"
                lines = raw_obj.splitlines()
                body_start = 1
                if len(lines) > 1 and lines[1].strip() == "":
                    body_start = 2
                body_lines = lines[body_start:]
                body_text = "\n".join(body_lines).strip()
                objective_text = insert_blank_before_deliverable(body_text)
        else:
            objective_text = ""

        # Process tasks
        modified_tasks = []
        for block in self.task_blocks:
            txt = insert_blank_before_deliverable(block.selected_text)
            modified_tasks.append(txt)
        all_tasks = "\n\n".join(modified_tasks)

        # Format date - different format for client vs AESARA templates
        raw_date = self.date_entry.get().strip()
        try:
            dt = datetime.strptime(raw_date, "%m-%d-%Y")
            formatted_date = dt.strftime("%B %d, %Y")
        except ValueError:
            formatted_date = raw_date
                
         # Add brackets only for AESARA templates, not for client templates
        if template_selection == "Client Proposal Template":
            date_field = formatted_date  # No brackets for client templates
        else:
            date_field = f"[{formatted_date}]"  # Brackets for AESARA templates

        # Get final client value
        final_client_value = self._get_client_company_value()
        if final_client_value == "Other (Custom)":
            final_client_value = self._get_custom_client_name()

        # Get treatment name - handle if field doesn't exist
        if hasattr(self, 'treatment_entry'):
            treatment_name = self.treatment_entry.get()
        else:
            # Fallback to indication if treatment_entry doesn't exist
            treatment_name = self.indication_entry.get()

        # Build fields dictionary
        fields = {
            "COMPANY":          "Aesara",
            "CLIENT":           final_client_value,
            "PROPOSAL_TITLE":   self.title_entry.get(),
            "PROPOSAL_WRITER":  writer_name,
            "WRITER_TITLE":     writer_title,
            "EMAIL":            writer_email,
            "CLIENT_EMAIL":     self.client_email_entry.get(),
            "CLIENT_PHONE":     self.client_phone_entry.get(),
            "CLIENT_ROLE":      self.client_role_entry.get(),
            "PROPOSAL_TYPE":    self.proposal_type_var.get(),
            "TREATMENT_NAME":   treatment_name,
            "INDICATION":       self.indication_entry.get(),
            "PROPOSAL_NUMBER":  self.number_entry.get(),
            "DATE":             date_field,
            "CLIENT_LEAD":      self.lead_entry.get(),
            "OBJECTIVE":        objective_text,
            "TASK":             all_tasks
        }

        # Format project dates only if using client template
        if self.template_var.get().strip() == "Client Proposal Template":
            # Format start date
            raw_start_date = self.project_start_entry.get().strip()
            try:
                start_dt = datetime.strptime(raw_start_date, "%m-%d-%Y")
                formatted_start_date = start_dt.strftime("%B %d, %Y")
            except ValueError:
                formatted_start_date = raw_start_date
            
            # Format end date
            raw_end_date = self.project_end_entry.get().strip()
            try:
                end_dt = datetime.strptime(raw_end_date, "%m-%d-%Y")
                formatted_end_date = end_dt.strftime("%B %d, %Y")
            except ValueError:
                formatted_end_date = raw_end_date
            
            fields["START_DATE"] = formatted_start_date
            fields["END_DATE"] = formatted_end_date
        else:
            # For non-client templates, don't include these fields
            fields["START_DATE"] = ""
            fields["END_DATE"] = ""
            
        # For AESARA template, calculate even budget splits across tasks
        if self.template_var.get().strip() != "Client Proposal Template":
            # Calculate total budget from all tasks
            total_budget = 0
            for block in self.task_blocks:
                if block.budget:
                    try:
                        total_budget += int(block.budget)
                    except ValueError:
                        pass
            
            # Store the total budget
            fields["BudgetTotal"] = f"${total_budget:,}" if total_budget > 0 else "$0"
            
            # Calculate budget split using milestone distribution or even split if we have tasks
            if self.task_blocks:
                num_tasks = len(self.task_blocks)
                if num_tasks > 0 and total_budget > 0:
                    # Check if milestone distribution exists and use it
                    if hasattr(self, 'milestone_distribution') and self.milestone_distribution:
                        # Use milestone distribution percentages
                        deliverables = self._extract_deliverables()
                        
                        # Create a mapping from task index to deliverable index
                        task_to_deliverable = {}
                        for i, deliverable in enumerate(deliverables):
                            task_to_deliverable[deliverable['task_index']] = i
                        
                        # Set BudgetSplit fields based on milestone distribution
                        for i in range(1, 21):  # Support up to 20 tasks
                            task_budget = 0
                            if (i - 1) in task_to_deliverable:
                                deliverable_index = task_to_deliverable[i - 1]
                                deliverable_key = f"deliverable_{deliverable_index}"
                                if deliverable_key in self.milestone_distribution:
                                    percentage = self.milestone_distribution[deliverable_key]
                                    task_budget = (percentage / 100.0) * total_budget
                            
                            formatted_split = f"${int(task_budget):,}" if task_budget > 0 else "$0"
                            fields[f"BudgetSplit{i}"] = formatted_split
                        
                        # Set generic BudgetSplit to the first task's budget
                        fields["BudgetSplit"] = fields.get("BudgetSplit1", "$0")
                        
                        print(f"AESARA Template: Using milestone distribution for budget ${total_budget:,} across {num_tasks} tasks")
                        # Debug: Show actual allocations
                        for i in range(1, min(num_tasks + 1, 21)):
                            if fields[f"BudgetSplit{i}"] != "$0":
                                print(f"  Task {i}: {fields[f'BudgetSplit{i}']}")
                    else:
                        # Use even distribution (original behavior)
                        even_split = total_budget / num_tasks
                        even_split_formatted = f"${int(even_split):,}"
                        
                        # Add budget split fields for all possible placeholders (1-20)
                        for i in range(1, 21):
                            fields[f"BudgetSplit{i}"] = even_split_formatted
                        
                        # Also set generic BudgetSplit
                        fields["BudgetSplit"] = even_split_formatted
                        
                        print(f"AESARA Template: Evenly split budget ${total_budget:,} into {num_tasks} tasks = {even_split_formatted} each")

        # Format project dates if they exist
        if hasattr(self, 'project_start_entry') and hasattr(self, 'project_end_entry'):
            # Helper function for ordinal dates
            def format_date_with_ordinal(date_str):
                try:
                    dt = datetime.strptime(date_str, "%m-%d-%Y")
                    day = dt.day
                    
                    # Get ordinal suffix
                    if 10 <= day % 100 <= 20:
                        suffix = "th"
                    else:
                        suffix = {1: "st", 2: "nd", 3: "rd"}.get(day % 10, "th")
                    
                    # Format with ordinal
                    return dt.strftime(f"%B {day}{suffix}, %Y")
                except ValueError:
                    return date_str
            
            # Format start date with ordinal
            raw_start_date = self.project_start_entry.get().strip()
            formatted_start_date = format_date_with_ordinal(raw_start_date)
            
            # Format end date with ordinal
            raw_end_date = self.project_end_entry.get().strip()
            formatted_end_date = format_date_with_ordinal(raw_end_date)
            
            fields["START_DATE"] = formatted_start_date
            fields["END_DATE"] = formatted_end_date

        # Process task-specific fields
        timeline_weeks_list = []  # Initialize for Kite template
        regular_task_counter = 1  # Counter for non-optional tasks in AESARA templates
        
        for i, block in enumerate(self.task_blocks, start=1):
            # For AESARA templates, skip optional tasks in regular placeholders
            if template_selection != "Client Proposal Template" and getattr(block, 'is_optional', False):
                continue  # Skip this task for regular placeholders
                
            lines = [ln for ln in block.selected_text.splitlines() if ln.strip()]
            if lines:
                title_line = lines[0]
                raw_deliverable = lines[-1]
                prefix = "Deliverable(s):"
                if raw_deliverable.startswith(prefix):
                    deliverable_text = raw_deliverable[len(prefix):].lstrip()
                else:
                    deliverable_text = raw_deliverable
                
                # Check if milestone distribution has a custom name for this deliverable
                milestone_name = deliverable_text
                if hasattr(self, 'milestone_deliverable_names') and self.milestone_deliverable_names:
                    # Find the corresponding deliverable index for this task
                    deliverables = self._extract_deliverables()
                    for j, deliverable in enumerate(deliverables):
                        if deliverable['task_index'] == i - 1:  # task_index is 0-based
                            deliverable_key = f"deliverable_{j}"
                            if deliverable_key in self.milestone_deliverable_names:
                                milestone_name = self.milestone_deliverable_names[deliverable_key]
                            break
                
                # Use regular_task_counter for AESARA templates, original i for client templates
                field_index = regular_task_counter if template_selection != "Client Proposal Template" else i
                fields[f"Milestone{field_index}"] = milestone_name
                fields[f"Deliverable{field_index}"] = deliverable_text  # Keep for backward compatibility
            else:
                field_index = regular_task_counter if template_selection != "Client Proposal Template" else i
                fields[f"Milestone{field_index}"] = ""
                fields[f"Deliverable{field_index}"] = ""
                title_line = ""
            
            field_index = regular_task_counter if template_selection != "Client Proposal Template" else i
            fields[f"Task{field_index}"] = title_line

            raw_budget = block.budget.strip().lstrip("$").replace(",", "")
            if raw_budget.isdigit():
                formatted = f"${int(raw_budget):,}"
            else:
                formatted = ""
            fields[f"Budget{field_index}"] = formatted

            timeline_val = block.timeline.strip()
            timeline_weeks_list.append(timeline_val)  # Store for Kite calculation
            fields[f"Timeline{field_index}"] = timeline_val  # Will be overwritten for Kite
            
            # Increment counter for non-optional tasks in AESARA templates
            if template_selection != "Client Proposal Template":
                regular_task_counter += 1
        
        # For Kite client template, calculate and update timeline date ranges
        if template_selection == "Client Proposal Template" and final_client_value.lower() == "kite":
            # Get start date
            if hasattr(self, 'project_start_entry'):
                start_date_str = self.project_start_entry.get().strip()
            else:
                start_date_str = self.date_entry.get().strip()
            
            timeline_dates = calculate_timeline_dates(start_date_str, timeline_weeks_list)
            
            # Update timeline fields - full range for first occurrence, end date only for second
            for j, date_range in enumerate(timeline_dates, start=1):
                if j <= len(self.task_blocks):
                    # Extract end date from range for secondary timeline fields
                    if " - " in date_range:
                        end_date_part = date_range.split(" - ")[-1]  # Get everything after last " - "
                    else:
                        end_date_part = date_range
                    
                    fields[f"Timeline{j}"] = date_range      # Full range: "May 8th - May 14th, 2025"
                    fields[f"Timeline{j}_end"] = end_date_part  # End only: "May 14th, 2025"

        # Process optional tasks for special placeholders
        optional_task_counter = 1
        for i, block in enumerate(self.task_blocks, start=1):
            if getattr(block, 'is_optional', False):
                lines = [ln for ln in block.selected_text.splitlines() if ln.strip()]
                if lines:
                    title_line = lines[0]
                    raw_deliverable = lines[-1]
                    prefix = "Deliverable(s):"
                    if raw_deliverable.startswith(prefix):
                        deliverable_text = raw_deliverable[len(prefix):].lstrip()
                    else:
                        deliverable_text = raw_deliverable
                else:
                    title_line = ""
                    deliverable_text = ""
                
                # Optional task placeholders
                fields[f"TaskOptional{optional_task_counter}"] = title_line
                fields[f"OptDeliverable{optional_task_counter}"] = deliverable_text
                fields[f"OptTimeline{optional_task_counter}"] = block.timeline.strip()
                
                # Optional task budget
                raw_budget = block.budget.strip().lstrip("$").replace(",", "")
                if raw_budget.isdigit():
                    formatted_budget = f"${int(raw_budget):,}"
                else:
                    formatted_budget = ""
                fields[f"OptBudget{optional_task_counter}"] = formatted_budget
                
                optional_task_counter += 1

        # Calculate totals (excluding optional tasks from main budget)
        total = 0
        optional_total = 0
        for block in self.task_blocks:
            if block.budget.isdigit():
                if getattr(block, 'is_optional', False):
                    optional_total += int(block.budget)
                else:
                    total += int(block.budget)
        
        formatted_total = f"${total:,}" if total else "$0"
        formatted_optional_total = f"${optional_total:,}" if optional_total else "$0"
        fields["BudgetTotal"] = formatted_total
        fields["OptionalBudgetTotal"] = formatted_optional_total
        fields["OptBudgetTotal"] = formatted_optional_total  # Add support for <<OptBudgetTotal>> placeholder

        # Clear unused Milestone fields for tasks that don't exist
        num_tasks = len(self.task_blocks)
        for i in range(num_tasks + 1, 21):  # Clear unused slots from num_tasks+1 to 20
            fields[f"Milestone{i}"] = ""
        
        # Debug: Show Milestone fields being set
        print("=== DEBUG: Milestone Fields ===")
        for i in range(1, 21):
            if f"Milestone{i}" in fields and fields[f"Milestone{i}"]:
                print(f"Milestone{i}: {fields[f'Milestone{i}']}")
        print("=== End Milestone Fields ===")

        # For Client Templates: Split total budget using milestone distribution or evenly across tasks
        if template_selection == "Client Proposal Template":
            num_tasks = len(self.task_blocks)
            if num_tasks > 0 and total > 0:
                # Check if milestone distribution exists and use it
                if hasattr(self, 'milestone_distribution') and self.milestone_distribution:
                    # Use milestone distribution percentages
                    deliverables = self._extract_deliverables()
                    
                    # Create a mapping from task index to deliverable index
                    task_to_deliverable = {}
                    for i, deliverable in enumerate(deliverables):
                        task_to_deliverable[deliverable['task_index']] = i
                    
                    # Set BudgetSplit fields based on milestone distribution
                    for i in range(num_tasks):
                        task_budget = 0
                        if i in task_to_deliverable:
                            deliverable_index = task_to_deliverable[i]
                            deliverable_key = f"deliverable_{deliverable_index}"
                            if deliverable_key in self.milestone_distribution:
                                percentage = self.milestone_distribution[deliverable_key]
                                task_budget = (percentage / 100.0) * total
                        
                        formatted_split = f"${task_budget:,.2f}"
                        fields[f"BudgetSplit{i + 1}"] = formatted_split
                    
                    # Set unused BudgetSplit fields to empty string
                    max_possible_tasks = 20
                    for i in range(num_tasks + 1, max_possible_tasks + 1):
                        fields[f"BudgetSplit{i}"] = ""
                    
                    # Set generic BudgetSplit to the first task's budget
                    fields["BudgetSplit"] = fields.get("BudgetSplit1", "$0.00")
                    
                    print(f"Set BudgetSplit using milestone distribution for {num_tasks} tasks")  # Debug
                    # Debug: Show actual allocations
                    for i in range(1, num_tasks + 1):
                        if fields[f"BudgetSplit{i}"] != "$0.00":
                            print(f"  Task {i}: {fields[f'BudgetSplit{i}']}")
                else:
                    # Use even distribution (original behavior)
                    split_amount = total / num_tasks
                    formatted_split = f"${split_amount:,.2f}"
                    
                    # Create individual BudgetSplit fields for each task
                    for i in range(1, num_tasks + 1):
                        fields[f"BudgetSplit{i}"] = formatted_split
                    
                    # Set unused BudgetSplit fields to empty string so they get removed
                    max_possible_tasks = 20
                    for i in range(num_tasks + 1, max_possible_tasks + 1):
                        fields[f"BudgetSplit{i}"] = ""
                        
                    # Also set the generic BudgetSplit for templates that might use it
                    fields["BudgetSplit"] = formatted_split
                    
                    print(f"Set BudgetSplit evenly for {num_tasks} tasks: {formatted_split}")  # Debug
            else:
                # No tasks or no budget
                fields["BudgetSplit1"] = "$0.00"
                for i in range(2, 21):
                    fields[f"BudgetSplit{i}"] = ""
                fields["BudgetSplit"] = "$0.00"

        # Set logo path
        fields["LOGO"] = AESARA_LOGO  # Use the constant from the top of the file

        # Get selected team members - FIX FOR THE ERROR
        selected_team_members = self.get_selected_team_members()
        fields["TeamMembers"] = selected_team_members

        # Get output path
        out_path = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word Files", "*.docx")],
            initialfile=f"{fields['PROPOSAL_TITLE']}.docx"
        )
        if not out_path:
            return

        try:
            # Generate the proposal
            selected_team_members = self.get_selected_team_members()

            # Add team members to fields dictionary
            fields["TeamMembers"] = selected_team_members

            # Convert to list for template processing (preserves order)
            selected_members_list = selected_team_members.split(", ") if selected_team_members else []
            
            inject_into_template(
                template_file,
                fields,
                selected_members=selected_members_list,
                output_file=out_path,
                highlight_unmodified=getattr(self, 'highlight_unmodified_text', False)
            )
            
            messagebox.showinfo("Success", f"Proposal saved to:\n{out_path}")

            # Open the file automatically - cross-platform solution
            try:
                if platform.system() == "Windows":
                    os.startfile(out_path)
                elif platform.system() == "Darwin":  # macOS
                    subprocess.run(["open", out_path], check=False)
                else:  # Linux and other Unix-like systems
                    subprocess.run(["xdg-open", out_path], check=False)
            except Exception as e:
                print(f"Could not automatically open file: {e}")
                # Don't show error to user, just print to console
                
        except Exception as e:
            messagebox.showerror("Error", f"Failed to generate proposal:\n{str(e)}")


        
    def _show_phone_dialog(self):
        """Show a dialog to input client phone number"""
        # Create a popup dialog
        dialog = ctk.CTkToplevel(self.root)
        dialog.withdraw()  # Hide initially to prevent flashing
        dialog.title("Client Phone Number")
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.attributes('-topmost', True)
        
        # Get parent window position and size for positioning
        self.root.update_idletasks()
        parent_x = self.root.winfo_x()
        parent_y = self.root.winfo_y()
        parent_width = self.root.winfo_width()
        parent_height = self.root.winfo_height()
        
        # Calculate center position relative to parent
        dialog_width = 400
        dialog_height = 200
        x = parent_x + (parent_width // 2) - (dialog_width // 2)
        y = parent_y + (parent_height // 2) - (dialog_height // 2)
        
        # Ensure dialog stays on screen
        x = max(0, x)
        y = max(0, y)
        
        # Set final geometry with position
        dialog.geometry(f"{dialog_width}x{dialog_height}+{x}+{y}")
        
        # Now show the dialog in the correct position
        dialog.deiconify()
        dialog.grab_set()
        
        # Add content to the dialog
        content_frame = ctk.CTkFrame(dialog, fg_color="transparent")
        content_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        # Header
        ctk.CTkLabel(
            content_frame,
            text="Enter Client Phone Number",
            font=("SF Pro Display", 16, "bold"),
            text_color=self.text_dark
        ).pack(pady=(0, 15))
        
        # Phone input field
        phone_entry = ctk.CTkEntry(
            content_frame,
            width=300,
            height=35,
            placeholder_text="Enter phone number...",
            font=("SF Pro Display", 14)
        )
        phone_entry.pack(pady=(0, 20))
        
        # Pre-fill with existing value if any
        current_phone = self.client_phone_entry.get()
        if current_phone:
            phone_entry.insert(0, current_phone)
        
        # Focus the entry
        try:
            phone_entry.focus_set()
        except:
            pass
        
        # Buttons frame
        buttons_frame = ctk.CTkFrame(content_frame, fg_color="transparent")
        buttons_frame.pack(fill="x", pady=(10, 0))
        
        # Save button
        save_btn = ModernButton(
            buttons_frame,
            text="Save",
            command=lambda: self._save_phone_number(phone_entry.get(), dialog),
            fg_color=self.success_color,
            hover_color="#059669",
            width=100
        )
        save_btn.pack(side="right", padx=(10, 0))
        
        # Cancel button
        cancel_btn = ModernButton(
            buttons_frame,
            text="Cancel",
            command=dialog.destroy,
            fg_color="#6B7280",
            hover_color="#4B5563",
            width=100
        )
        cancel_btn.pack(side="right")
        
        # Bind Enter key to save
        phone_entry.bind("<Return>", lambda event: self._save_phone_number(phone_entry.get(), dialog))
    
    def _save_phone_number(self, phone_number, dialog):
        """Save the phone number and update the button text"""
        # Save the phone number
        self.client_phone_entry.delete(0, "end")
        self.client_phone_entry.insert(0, phone_number)
        
        # Update button text to indicate phone number is set
        if phone_number:
            self.client_phone_btn.configure(
                text="📞 Phone # Set",
                fg_color="#DBFDF1"  # Green to indicate it's set
            )
        else:
            self.client_phone_btn.configure(
                text="📞 Add Phone #",
                fg_color="#F1F1F1"  # Reset to original color
            )
        
        # Close the dialog
        dialog.destroy()

    def _show_quick_paste_dialog(self):
        """Show dialog for quick paste proposal bot functionality"""
        dialog = ctk.CTkToplevel(self.root)
        dialog.withdraw()  # Hide dialog immediately to prevent flashing
        dialog.transient(self.root)
        dialog.attributes('-topmost', True)
        dialog.title("Quick Paste from Proposal Bot")
        dialog.configure(fg_color="#F8FAFC", corner_radius=20)
        dialog.resizable(True, True)
        
        # Get parent window position and size for positioning
        self.root.update_idletasks()
        parent_x = self.root.winfo_x()
        parent_y = self.root.winfo_y()
        parent_width = self.root.winfo_width()
        parent_height = self.root.winfo_height()
        
        # Calculate center position relative to parent
        dialog_width = 700
        dialog_height = 540
        x = parent_x + (parent_width // 2) - (dialog_width // 2)
        y = parent_y + (parent_height // 2) - (dialog_height // 2)
        
        # Ensure dialog stays on screen
        x = max(0, x)
        y = max(0, y)
        
        # Set final geometry with position
        dialog.geometry(f"{dialog_width}x{dialog_height}+{x}+{y}")
        
        # Now show the dialog in the correct position
        dialog.deiconify()
        
        # Force focus
        dialog.lift()
        try:
            dialog.focus_force()
        except:
            pass
        
        # Header
        header_frame = ModernCard(dialog, fg_color="white", corner_radius=15)
        header_frame.pack(fill="x", padx=20, pady=(20, 10))
        
        ctk.CTkLabel(
            header_frame,
            text="Quick Paste from Proposal Bot",
            font=("SF Pro Display", 22, "bold"),
            text_color=self.text_dark
        ).pack(pady=15)
        
        ctk.CTkLabel(
            header_frame,
            text="Paste your proposal request text below and it will automatically fill the form fields",
            font=("SF Pro Display", 14),
            text_color=self.text_light
        ).pack(pady=(0, 15))
        
        # Input section
        input_frame = ModernCard(dialog, fg_color="white", corner_radius=15)
        input_frame.pack(fill="both", expand=True, padx=20, pady=10)
        
        ctk.CTkLabel(
            input_frame,
            text="Paste your proposal request text:",
            font=("SF Pro Display", 14, "bold"),
            text_color=self.text_dark
        ).pack(anchor="w", padx=20, pady=(15, 8))
        
        # Text input area
        text_input = ctk.CTkTextbox(
            input_frame,
            width=640,
            height=250,
            font=("SF Pro Display", 12),
            wrap="word",
            corner_radius=8
        )
        text_input.pack(padx=20, pady=(0, 15))
        
        # Add sample text
        sample_text = """New proposal request submitted by 
   - Sales Lead: 
   - Sales Co-Lead: 
   - Proposal Writer: 
   - Proposal Type: 
   - Function Supported: 
   - Practice Advisor: 
   - Short Title: 
   - Treatment Name: 
   - Therapeutic Area: 
   - Indication(s): 
   - Company Name: 
   - Client Name: 
   - Client Role: 
   - Client Contact: 
   - Proposal Due Date: 
   - Is this a competitive bid?: 
   - Did this result from interactions during a conference?: 
   - Is this an amendment for a current project? If so, what is the project number: 
   - Anticipated Project Start Date: 
   - Project Information: Change order to add in pass through costs"""
        
        text_input.insert("0.0", sample_text)
        text_input.configure(text_color="#666666")
        
        # Focus handlers for placeholder text
        def on_focus_in(event):
            if text_input.get("0.0", "end-1c") == sample_text:
                text_input.delete("0.0", "end")
                text_input.configure(text_color=self.text_dark)
        
        def on_focus_out(event):
            if text_input.get("0.0", "end-1c").strip() == "":
                text_input.insert("0.0", sample_text)
                text_input.configure(text_color="#666666")
        
        text_input.bind("<FocusIn>", on_focus_in)
        text_input.bind("<FocusOut>", on_focus_out)
        
        # Button frame
        button_frame = ctk.CTkFrame(input_frame, fg_color="transparent")
        button_frame.pack(pady=(0, 20), fill="x", padx=20)
        
        def parse_and_apply():
            """Parse the text and apply to form fields"""
            text_content = text_input.get("0.0", "end-1c").strip()
            if text_content == sample_text or not text_content:
                return
            
            try:
                parsed_data = self._parse_proposal_text(text_content)
                self._apply_parsed_data_to_form(parsed_data)
                
                # Close dialog immediately after successful application
                dialog.destroy()
                
            except Exception as e:
                error_label = ctk.CTkLabel(
                    button_frame,
                    text=f"❌ Error parsing text: {str(e)}",
                    font=("SF Pro Display", 12, "bold"),
                    text_color=self.danger_color
                )
                error_label.pack(pady=(10, 0))
        
        # Create a centered button container
        button_container = ctk.CTkFrame(button_frame, fg_color="transparent")
        button_container.pack(anchor="center")
        
        # Buttons with proper spacing
        parse_btn = ModernButton(
            button_container,
            text="Apply",
            command=parse_and_apply,
            fg_color=self.primary_color,
            hover_color="#1D4ED8",
            width=150,
            height=40
        )
        parse_btn.pack(side="left", padx=(0, 15))
        
        cancel_btn = ModernButton(
            button_container,
            text="❌ Cancel",
            command=dialog.destroy,
            fg_color="#6B7280",
            hover_color="#4B5563",
            width=120,
            height=40
        )
        cancel_btn.pack(side="left")

    def _parse_proposal_text(self, text):
        """Parse proposal text and extract field values"""
        import re
        
        # Initialize result dictionary
        parsed_data = {}
        
        # Define field mappings with regex patterns
        field_patterns = {
            'proposal_writer': [r'Proposal Writer:\s*(.+?)(?:\n|$)', r'Proposal Writer:\s*(.+?)(?:\s*-|$)'],
            'proposal_type': [r'Proposal Type:\s*(.+?)(?:\n|$)', r'Proposal Type:\s*(.+?)(?:\s*\(|$)'],
            'short_title': [r'Short Title:\s*(.+?)(?:\n|$)', r'Short Title:\s*(.+?)(?:\s*-|$)'],
            'treatment_name': [r'Treatment Name:\s*(.+?)(?:\n|$)', r'Treatment Name:\s*(.+?)(?:\s*-|$)'],
            'therapeutic_area': [r'Therapeutic Area:\s*(.+?)(?:\n|$)', r'Therapeutic Area:\s*(.+?)(?:\s*-|$)'],
            'indication': [r'Indication\(s\):\s*(.+?)(?:\n|$)', r'Indication:\s*(.+?)(?:\n|$)'],
            'company_name': [r'Company Name:\s*(.+?)(?:\n|$)', r'Company Name:\s*(.+?)(?:\s*-|$)'],
            'client_name': [r'Client Name:\s*(.+?)(?:\n|$)', r'Client Name:\s*(.+?)(?:\s*-|$)'],
            'client_role': [r'Client Role:\s*(.+?)(?:\n|$)', r'Client Role:\s*(.+?)(?:\s*-|$)'],
            'client_contact': [r'Client Contact:\s*(.+?)(?:\n|$)', r'Client Contact:\s*(.+?)(?:\s*-|$)'],
            'proposal_due_date': [r'Proposal Due Date:\s*(.+?)(?:\n|$)', r'Due Date:\s*(.+?)(?:\n|$)'],
            'project_start_date': [r'Anticipated Project Start Date:\s*(.+?)(?:\n|$)', r'Project Start Date:\s*(.+?)(?:\n|$)'],
            'project_number': [r'project number:\s*(.+?)(?:\n|$)', r'project number:\s*(.+?)(?:\s*-|$)', r'amendment.*?project.*?number.*?:\s*(.+?)(?:\n|$)']
        }
        
        # Extract values using regex patterns
        for field, patterns in field_patterns.items():
            for pattern in patterns:
                match = re.search(pattern, text, re.IGNORECASE | re.MULTILINE)
                if match:
                    value = match.group(1).strip()
                    # Clean up the value
                    value = re.sub(r'\s*-\s*$', '', value)  # Remove trailing dashes
                    value = re.sub(r'\s+', ' ', value)  # Normalize whitespace
                    parsed_data[field] = value
                    break
        
        return parsed_data

    def _apply_parsed_data_to_form(self, parsed_data):
        """Apply parsed data to form fields"""
        
        # Apply Client Company (with fuzzy matching)
        if 'company_name' in parsed_data:
            company_name = parsed_data['company_name']
            # Use the existing client_companies list for fuzzy matching
            matched_company = self._find_closest_match(company_name, self.client_companies)
            if matched_company and matched_company != "Select Client Company":
                # Make sure we're not in "New Company" mode when setting a predefined company
                if hasattr(self, 'new_company_var') and self.new_company_var.get():
                    # If we're in new company mode, turn it off to allow dropdown selection
                    self.new_company_var.set(False)
                    self._toggle_client_company_mode()
                
                # Set the matched company in the dropdown
                self.client_company_var.set(matched_company)
                
                # Trigger the client company change event to update template if needed
                self._on_client_company_change(matched_company)
            else:
                # If no match found, use new company mode with the original text
                if hasattr(self, 'new_company_var'):
                    self.new_company_var.set(True)
                    self._toggle_client_company_mode()
                    self.client_company_text_entry.delete(0, "end")
                    self.client_company_text_entry.insert(0, company_name)
        
        # Apply Treatment Name
        if 'treatment_name' in parsed_data:
            if hasattr(self, 'treatment_entry'):
                self.treatment_entry.delete(0, "end")
                self.treatment_entry.insert(0, parsed_data['treatment_name'])
        
        # Apply Indication
        if 'indication' in parsed_data:
            self.indication_entry.delete(0, "end")
            self.indication_entry.insert(0, parsed_data['indication'])
        
        # Apply Client Lead (use client_name instead of client_contact)
        if 'client_name' in parsed_data:
            self.lead_entry.delete(0, "end")
            self.lead_entry.insert(0, parsed_data['client_name'])
        
        # Apply Client Role
        if 'client_role' in parsed_data:
            if hasattr(self, 'client_role_entry'):
                self.client_role_entry.delete(0, "end")
                self.client_role_entry.insert(0, parsed_data['client_role'])
        
        # Parse Client Contact (contains email and phone)
        if 'client_contact' in parsed_data:
            import re
            contact_info = parsed_data['client_contact']
            
            # Extract email using regex
            email_match = re.search(r'([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})', contact_info)
            if email_match and hasattr(self, 'client_email_entry'):
                email = email_match.group(1)
                self.client_email_entry.delete(0, "end")
                self.client_email_entry.insert(0, email)
            
            # Extract phone number using regex (various formats)
            phone_match = re.search(r'(\d{3}[-.\s]?\d{3}[-.\s]?\d{4})', contact_info)
            if phone_match and hasattr(self, 'client_phone_entry'):
                phone = phone_match.group(1)
                self.client_phone_entry.delete(0, "end")
                self.client_phone_entry.insert(0, phone)
                
                # Update the phone button appearance if it exists
                if hasattr(self, 'client_phone_btn'):
                    self.client_phone_btn.configure(
                        text="📞 Phone # Set",
                        fg_color="#EBFFF8"  # Same light green as manual entry
                    )
        
        # Apply Proposal Title (use short title if available)
        if 'short_title' in parsed_data:
            self.title_entry.delete(0, "end")
            self.title_entry.insert(0, parsed_data['short_title'])
        
        # Apply Proposal Writer (with fuzzy matching)
        if 'proposal_writer' in parsed_data:
            writer_name = parsed_data['proposal_writer']
            writer_options = [
                "Select Proposal Writer",
                "Jaymin Patel, PharmD",
                "Fadi Manuel, PharmD"
            ]
            matched_writer = self._find_closest_match(writer_name, writer_options)
            if matched_writer and matched_writer != "Select Proposal Writer":
                self.writer_var.set(matched_writer)
        
        # Apply Proposal Type (with fuzzy matching)
        if 'proposal_type' in parsed_data:
            prop_type = parsed_data['proposal_type']
            type_options = [
                "Select Proposal Type",
                "Budget Impact Model (BIM)",
                "Cost Calculator",
                "IEGP",
                "PIE",
                "Medical Writing",
                "Advisory Board & Payer Research",
                "Dossiers",
                "Systematic Literature Review (SLR)",
                "Targeted Literature Review (TLR)"
            ]
            matched_type = self._find_closest_match(prop_type, type_options)
            if matched_type and matched_type != "Select Proposal Type":
                self.proposal_type_var.set(matched_type)
        
        # Apply Project Number to Proposal Number field
        if 'project_number' in parsed_data:
            if hasattr(self, 'number_entry'):
                self.number_entry.delete(0, "end")
                self.number_entry.insert(0, parsed_data['project_number'])
        
        # Apply dates if available
        if 'project_start_date' in parsed_data and parsed_data['project_start_date'] != 'TBD':
            try:
                # Try to parse and format the date
                date_str = self._format_date_string(parsed_data['project_start_date'])
                if date_str:
                    self.project_start_entry.delete(0, "end")
                    self.project_start_entry.insert(0, date_str)
            except:
                pass  # Skip if date parsing fails

    def _find_closest_match(self, search_term, options):
        """Find the closest match in a list of options using enhanced fuzzy matching"""
        if not search_term or not options:
            return None
        
        search_term = search_term.lower().strip()
        
        # First try exact match
        for option in options:
            if option.lower() == search_term:
                return option
        
        # Try partial matches (both directions)
        for option in options:
            option_lower = option.lower()
            if search_term in option_lower or option_lower in search_term:
                return option
        
        # Enhanced fuzzy matching with character similarity
        best_match = None
        best_score = 0
        
        for option in options:
            option_lower = option.lower()
            
            # Skip the "Select..." option
            if option_lower.startswith("select"):
                continue
            
            # Calculate similarity score
            score = 0
            
            # Word-based matching
            search_words = search_term.split()
            option_words = option_lower.split()
            
            for search_word in search_words:
                for option_word in option_words:
                    # Exact word match
                    if search_word == option_word:
                        score += 10
                    # Partial word match
                    elif search_word in option_word or option_word in search_word:
                        score += 5
                    # Character similarity for common misspellings
                    else:
                        char_similarity = self._calculate_character_similarity(search_word, option_word)
                        if char_similarity > 0.7:  # 70% character similarity threshold
                            score += int(char_similarity * 3)
            
            # Bonus for matching company abbreviations or common variations
            if self._check_company_variations(search_term, option_lower):
                score += 15
            
            if score > best_score:
                best_score = score
                best_match = option
        
        return best_match if best_score > 5 else None  # Minimum threshold
    
    def _calculate_character_similarity(self, str1, str2):
        """Calculate character similarity between two strings"""
        if not str1 or not str2:
            return 0
        
        # Simple character-based similarity
        longer = str1 if len(str1) > len(str2) else str2
        shorter = str2 if len(str1) > len(str2) else str1
        
        if len(longer) == 0:
            return 1.0
        
        matches = 0
        for i, char in enumerate(shorter):
            if i < len(longer) and char == longer[i]:
                matches += 1
            elif char in longer:
                matches += 0.5
        
        return matches / len(longer)
    
    def _check_company_variations(self, search_term, option_name):
        """Check for common company name variations and abbreviations"""
        # Common company variations mapping
        variations = {
            'pfizer': ['pfizer inc.', 'pfffizer', 'pfiser', 'phizer'],
            'abbvie': ['abbvie', 'abvie', 'abbv'],
            'merck': ['merck & co.', 'merck and co', 'merk'],
            'bristol myers squibb': ['bms', 'bristol-myers', 'bristol myers', 'bristol'],
            'glaxosmithkline': ['gsk', 'glaxo', 'smithkline'],
            'astrazeneca': ['az', 'astra', 'zeneca'],
            'boehringer ingelheim': ['bi', 'boehringer'],
            'novo nordisk': ['novo', 'nordisk'],
            'takeda pharmaceutical': ['takeda', 'takeda pharma'],
            'sanofi': ['sanofi', 'sanoffi'],
            'novartis': ['novartis', 'novarits'],
            'genentech': ['gene', 'genetech'],
            'gilead sciences': ['gilead', 'gileads']
        }
        
        search_clean = search_term.replace('.', '').replace(',', '').replace('&', 'and').strip()
        option_clean = option_name.replace('.', '').replace(',', '').replace('&', 'and').strip()
        
        for company, variants in variations.items():
            if company in option_clean:
                for variant in variants:
                    if variant in search_clean or search_clean in variant:
                        return True
        
        return False

    def _format_date_string(self, date_str):
        """Format date string to MM-DD-YYYY format"""
        import datetime
        
        # Common date formats to try
        formats = [
            "%B %d, %Y",    # July 7, 2025
            "%b %d, %Y",    # Jul 7, 2025
            "%m/%d/%Y",     # 7/7/2025
            "%m-%d-%Y",     # 7-7-2025
            "%Y-%m-%d",     # 2025-7-7
            "%d/%m/%Y",     # 7/7/2025
        ]
        
        for fmt in formats:
            try:
                parsed_date = datetime.datetime.strptime(date_str, fmt)
                return parsed_date.strftime("%m-%d-%Y")
            except ValueError:
                continue
        
        return None

# Removed _show_apply_confirmation_dialog method since preview is no longer needed



    def _get_client_template_filename(self, client_name):
        """Generate template filename from client name in Client_Templates folder"""
        # Check if this client has multiple templates
        if client_name in self.multi_template_companies:
            # Show template selection dialog
            selected_template = self._show_template_selection_dialog(client_name)
            if not selected_template:
                return None  # User cancelled
            return self._get_resource_path(os.path.join("Client_Templates", selected_template))
        
        # Single template logic (existing)
        clean_name = client_name.replace("Inc.", "").replace("Corporation", "").replace("Co.", "").replace("&", "and").strip()
        # Replace spaces with underscores and remove special characters
        clean_name = re.sub(r'[^\w\s-]', '', clean_name)
        clean_name = re.sub(r'\s+', '_', clean_name)
        return self._get_resource_path(os.path.join("Client_Templates", f"{clean_name}.docx"))

    def _get_custom_template_file(self):
        """Let user select template file for custom clients"""
        # Check if Client_Templates folder exists, if not use current directory
        client_templates_path = self._get_resource_path("Client_Templates")
        initial_dir = client_templates_path if os.path.exists(client_templates_path) else "."
        
        template_file = filedialog.askopenfilename(
            title="Select Client Template File",
            filetypes=[("Word Documents", "*.docx"), ("All Files", "*.*")],
            initialdir=initial_dir
        )
        return template_file if template_file else None

    def _show_template_selection_dialog(self, client_name):
        """Show dialog to select from multiple templates for a client"""
        templates_config = self.multi_template_companies[client_name]
        
        # Create modern dialog window
        dialog = ctk.CTkToplevel(self.root)
        dialog.transient(self.root)
        dialog.attributes('-topmost', True)
        dialog.grab_set()
        dialog.title(f"Select {client_name} Template")
        dialog.geometry("600x300")
        dialog.configure(fg_color="#F8FAFC")
        dialog.resizable(False, False)
        
        # Center the dialog
        dialog.update_idletasks()
        screen_width = dialog.winfo_screenwidth()
        screen_height = dialog.winfo_screenheight()
        center_x = int(screen_width/2 - 300)
        center_y = int(screen_height/2 - 275)
        dialog.geometry(f"600x500+{center_x}+{center_y}")
        
        # Force focus
        dialog.lift()
        try:
            dialog.focus_force()
        except:
            pass
        
        result = {"selected_template": None}
        
        # Header
        header_frame = ctk.CTkFrame(dialog, fg_color="white", corner_radius=15, height=120)
        header_frame.pack(fill="x", padx=20, pady=(20, 10))
        header_frame.pack_propagate(False)  # Prevent shrinking
        
        ctk.CTkLabel(
            header_frame,
            text=f"📋 Select {client_name} Template",
            font=("SF Pro Display", 20, "bold"),
            text_color=self.text_dark
        ).pack(pady=(15, 5))
        
        ctk.CTkLabel(
            header_frame,
            text="Multiple templates are available for this client. Please select one:",
            font=("SF Pro Display", 14),
            text_color=self.text_light
        ).pack(pady=(0, 15))
        
        # Template selection area (middle section)
        content_frame = ctk.CTkFrame(dialog, fg_color="white", corner_radius=15, height=200)
        content_frame.pack(fill="x", padx=20, pady=10)
        content_frame.pack_propagate(False)  # Prevent shrinking
        
        # Template options
        template_var = ctk.StringVar(value="")
        
        for i, template_info in enumerate(templates_config["templates"]):
            template_file = template_info["file"]
            template_display = template_info["display"]
            
            # Create option frame
            option_frame = ctk.CTkFrame(content_frame, fg_color="#F8FAFC", corner_radius=10, height=80)
            option_frame.pack(fill="x", padx=20, pady=15)
            option_frame.pack_propagate(False)  # Prevent shrinking
            
            # Radio button
            radio = ctk.CTkRadioButton(
                option_frame,
                text="",
                variable=template_var,
                value=template_file,
                radiobutton_width=20,
                radiobutton_height=20
            )
            radio.pack(side="left", padx=15, pady=15)
            
            # Template info
            info_frame = ctk.CTkFrame(option_frame, fg_color="transparent")
            info_frame.pack(side="left", fill="x", expand=True, padx=(0, 15), pady=10)
            
            ctk.CTkLabel(
                info_frame,
                text=template_display,
                font=("SF Pro Display", 16, "bold"),
                text_color=self.text_dark,
                anchor="w"
            ).pack(anchor="w")
            
            ctk.CTkLabel(
                info_frame,
                text=f"File: {template_file}",
                font=("SF Pro Display", 12),
                text_color=self.text_light,
                anchor="w"
            ).pack(anchor="w", pady=(2, 0))
            
            # Set first option as default
            if i == 0:
                template_var.set(template_file)
        
        # Buttons (bottom section - separate frame)
        button_frame = ctk.CTkFrame(dialog, fg_color="white", corner_radius=15, height=70)  # Reduced from 100 to 70
        button_frame.pack(fill="x", padx=20, pady=(5, 15))  # Reduced top/bottom padding
        button_frame.pack_propagate(False)  # Prevent shrinking
        
        # Button container inside button frame (pack at bottom)
        button_container = ctk.CTkFrame(button_frame, fg_color="transparent")
        button_container.pack(side="bottom", pady=5)  # Reduced from 15 to 5
        
        def select_template():
            selected = template_var.get()
            if selected:
                result["selected_template"] = selected
                dialog.destroy()
            else:
                messagebox.showwarning("No Selection", "Please select a template.")
        
        def cancel_selection():
            result["selected_template"] = None
            dialog.destroy()
        
        # Select button
        select_btn = ctk.CTkButton(
            button_container,
            text="✅ Select Template",
            command=select_template,
            fg_color=self.success_color,
            hover_color="#059669",
            width=200,
            height=45,
            font=("SF Pro Display", 14, "bold")
        )
        select_btn.pack(side="left", padx=15, pady=15)
        
        # Cancel button
        cancel_btn = ctk.CTkButton(
            button_container,
            text="❌ Cancel",
            command=cancel_selection,
            fg_color=self.danger_color,
            hover_color="#DC2626",
            width=150,
            height=45,
            font=("SF Pro Display", 14, "bold")
        )
        cancel_btn.pack(side="left", padx=15, pady=15)
        
        # Wait for dialog to close
        dialog.wait_window()
        
        return result["selected_template"]

    def _show_template_not_found_error(self, template_file, client_value, template_selection):
        """Show detailed error when template is not found"""
        if template_selection == "Client Proposal Template":
            # Extract just the filename for display
            template_filename = os.path.basename(template_file)
            
            # Check if this is a multi-template client
            if client_value in self.multi_template_companies:
                available_templates = [t["file"] for t in self.multi_template_companies[client_value]["templates"]]
                template_list = "\n".join(f"  • {t}" for t in available_templates)
                
                error_message = (
                    f"Client template not found: {template_file}\n\n"
                    f"Expected templates for {client_value}:\n{template_list}\n\n"
                    f"To use client-specific templates:\n"
                    f"1. Create a 'Client_Templates' folder in your application directory\n"
                    f"2. Create the template files listed above\n"
                    f"3. Place them in the Client_Templates folder\n"
                    f"4. Base them on the AESARA template with client-specific branding\n\n"
                    f"Would you like to use the default AESARA template instead?"
                )
            else:
                error_message = (
                    f"Client template not found: {template_file}\n\n"
                    f"To use client-specific templates:\n"
                    f"1. Create a 'Client_Templates' folder in your application directory\n"
                    f"2. Create a template file named: {template_filename}\n"
                    f"3. Place it in the Client_Templates folder\n"
                    f"4. Base it on the AESARA template with client-specific branding\n\n"
                    f"Expected path: {template_file}\n\n"
                    f"Would you like to use the default AESARA template instead?"
                )
            
            result = messagebox.askyesno("Template Not Found", error_message)
            if result:
                # User chose to use default template
                self.template_var.set("AESARA Proposal Template")
                self.run_generator()  # Restart the generation process
        else:
            messagebox.showerror("Error", f"Template '{template_file}' not found.")

    def _ensure_client_templates_folder(self):
        """Ensure Client_Templates folder exists"""
        # Check if we're in a bundled app or development mode
        try:
            # Check if we're in a bundled app (PyInstaller sets sys._MEIPASS)
            base_path = sys._MEIPASS
            # In bundled app, Client_Templates should already be included
            client_templates_path = self._get_resource_path("Client_Templates")
            if os.path.exists(client_templates_path):
                return True
            else:
                # This shouldn't happen in a properly bundled app
                messagebox.showerror("Error", "Client_Templates folder not found in bundled app.")
                return False
        except AttributeError:
            # Running in development mode - sys._MEIPASS doesn't exist
            if not os.path.exists("Client_Templates"):
                try:
                    os.makedirs("Client_Templates")
                    messagebox.showinfo(
                        "Folder Created", 
                        "Created 'Client_Templates' folder.\n\n"
                        "Place your client-specific .docx templates in this folder.\n"
                        "Name them as: [ClientName].docx\n\n"
                        "Examples:\n"
                        "- Pfizer.docx\n"
                        "- Johnson_and_Johnson.docx\n"
                        "- Roche.docx"
                    )
                    return True
                except Exception as e:
                    messagebox.showerror("Error", f"Could not create Client_Templates folder: {str(e)}")
                    return False
        return True






        
        
    # === Update System Methods ===
    def check_for_updates(self):
        # Import required modules for update functionality
        import zipfile
        import tempfile
        import shutil
        from urllib.parse import urlparse
        
        # Configuration constants
        APP_VERSION = "1.0.0"
        GITHUB_REPO = "your-username/your-repo-name"  # Replace with your actual GitHub repo
        """Check for updates from GitHub releases"""
        try:
            # Show checking dialog
            checking_dialog = ctk.CTkToplevel(self.root)
            checking_dialog.title("Checking for Updates")
            checking_dialog.geometry("400x150")
            checking_dialog.transient(self.root)
            checking_dialog.grab_set()
            
            # Center the dialog
            checking_dialog.geometry(f"+{self.root.winfo_x() + 50}+{self.root.winfo_y() + 50}")
            
            ctk.CTkLabel(
                checking_dialog,
                text="🔍 Checking for updates...",
                font=("SF Pro Display", 14)
            ).pack(pady=30)
            
            progress_bar = ctk.CTkProgressBar(checking_dialog)
            progress_bar.pack(pady=10, padx=40, fill="x")
            progress_bar.set(0.5)
            
            checking_dialog.update()
            
            # Make API request to GitHub
            response = requests.get(
                f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest",
                timeout=10
            )
            
            checking_dialog.destroy()
            
            if response.status_code == 200:
                release_data = response.json()
                latest_version = release_data.get('tag_name', '').lstrip('v')
                current_version = APP_VERSION
                
                if self._compare_versions(latest_version, current_version):
                    # New version available
                    self._show_update_available_dialog(release_data)
                else:
                    # Already up to date
                    messagebox.showinfo(
                        "No Updates Available",
                        f"You're already running the latest version ({current_version})!"
                    )
            else:
                messagebox.showerror(
                    "Update Check Failed",
                    "Unable to check for updates. Please check your internet connection."
                )
                
        except Exception as e:
            if 'checking_dialog' in locals():
                checking_dialog.destroy()
            messagebox.showerror(
                "Update Check Error",
                f"An error occurred while checking for updates:\n{str(e)}"
            )
    
    def _compare_versions(self, latest, current):
        """Compare version strings (returns True if latest > current)"""
        try:
            latest_parts = [int(x) for x in latest.split('.')]
            current_parts = [int(x) for x in current.split('.')]
            
            # Pad with zeros to make equal length
            max_len = max(len(latest_parts), len(current_parts))
            latest_parts += [0] * (max_len - len(latest_parts))
            current_parts += [0] * (max_len - len(current_parts))
            
            return latest_parts > current_parts
        except:
            return False
    
    def _show_update_available_dialog(self, release_data):
        """Show dialog when update is available"""
        latest_version = release_data.get('tag_name', '').lstrip('v')
        release_notes = release_data.get('body', 'No release notes available.')
        download_url = None
        
        # Find the .app.zip asset for macOS
        for asset in release_data.get('assets', []):
            if asset['name'].endswith('.app.zip') or asset['name'].endswith('.zip'):
                download_url = asset['browser_download_url']
                break
        
        if not download_url:
            messagebox.showerror(
                "Update Error",
                "No compatible update file found for your platform."
            )
            return
        
        # Create update dialog
        update_dialog = ctk.CTkToplevel(self.root)
        update_dialog.title("Update Available")
        update_dialog.geometry("500x400")
        update_dialog.transient(self.root)
        update_dialog.grab_set()
        
        # Center the dialog
        update_dialog.geometry(f"+{self.root.winfo_x() + 50}+{self.root.winfo_y() + 50}")
        
        # Header
        ctk.CTkLabel(
            update_dialog,
            text=f"🎉 New Version Available: v{latest_version}",
            font=("SF Pro Display", 16, "bold")
        ).pack(pady=15)
        
        ctk.CTkLabel(
            update_dialog,
            text=f"Current Version: v{APP_VERSION}",
            font=("SF Pro Display", 12),
            text_color="gray"
        ).pack(pady=(0, 15))
        
        # Release notes
        ctk.CTkLabel(
            update_dialog,
            text="What's New:",
            font=("SF Pro Display", 14, "bold")
        ).pack(anchor="w", padx=20)
        
        notes_frame = ctk.CTkFrame(update_dialog)
        notes_frame.pack(fill="both", expand=True, padx=20, pady=10)
        
        notes_text = ctk.CTkTextbox(notes_frame, wrap="word", height=150)
        notes_text.pack(fill="both", expand=True, padx=10, pady=10)
        notes_text.insert("1.0", release_notes)
        notes_text.configure(state="disabled")
        
        # Buttons
        button_frame = ctk.CTkFrame(update_dialog, fg_color="transparent")
        button_frame.pack(fill="x", padx=20, pady=15)
        
        ctk.CTkButton(
            button_frame,
            text="Update Now",
            command=lambda: self._start_update_process(update_dialog, download_url),
            fg_color="#007AFF",
            hover_color="#0056CC",
            height=40
        ).pack(side="left", padx=(0, 10))
        
        ctk.CTkButton(
            button_frame,
            text="Later",
            command=update_dialog.destroy,
            fg_color="gray",
            hover_color="#666666",
            height=40
        ).pack(side="right")
    
    def _start_update_process(self, dialog, download_url):
        """Start the update download and installation process"""
        dialog.destroy()
        
        # Create progress dialog
        progress_dialog = ctk.CTkToplevel(self.root)
        progress_dialog.title("Updating Application")
        progress_dialog.geometry("450x200")
        progress_dialog.transient(self.root)
        progress_dialog.grab_set()
        
        # Center the dialog
        progress_dialog.geometry(f"+{self.root.winfo_x() + 50}+{self.root.winfo_y() + 50}")
        
        status_label = ctk.CTkLabel(
            progress_dialog,
            text="⬇️ Downloading update...",
            font=("SF Pro Display", 14)
        )
        status_label.pack(pady=20)
        
        progress_bar = ctk.CTkProgressBar(progress_dialog, width=350)
        progress_bar.pack(pady=10)
        progress_bar.set(0)
        
        # Start download in separate thread
        def download_and_install():
            try:
                # Download the update
                response = requests.get(download_url, stream=True)
                total_size = int(response.headers.get('content-length', 0))
                
                with tempfile.NamedTemporaryFile(suffix='.zip', delete=False) as tmp_file:
                    downloaded = 0
                    for chunk in response.iter_content(chunk_size=8192):
                        if chunk:
                            tmp_file.write(chunk)
                            downloaded += len(chunk)
                            if total_size > 0:
                                progress = downloaded / total_size
                                progress_dialog.after(0, lambda p=progress: progress_bar.set(p))
                    
                    tmp_file_path = tmp_file.name
                
                # Update status
                progress_dialog.after(0, lambda: status_label.configure(text="📦 Installing update..."))
                progress_dialog.after(0, lambda: progress_bar.set(1.0))
                
                # Extract and install
                self._install_update(tmp_file_path, progress_dialog)
                
            except Exception as e:
                progress_dialog.after(0, lambda: self._show_update_error(progress_dialog, str(e)))
        
        # Start download thread
        threading.Thread(target=download_and_install, daemon=True).start()
    
    def _install_update(self, zip_path, progress_dialog):
        """Install the downloaded update"""
        try:
            # Create temporary extraction directory
            with tempfile.TemporaryDirectory() as extract_dir:
                # Extract the zip file
                with zipfile.ZipFile(zip_path, 'r') as zip_ref:
                    zip_ref.extractall(extract_dir)
                
                # Find the .app file in the extracted contents
                app_path = None
                for root, dirs, files in os.walk(extract_dir):
                    for dir_name in dirs:
                        if dir_name.endswith('.app'):
                            app_path = os.path.join(root, dir_name)
                            break
                    if app_path:
                        break
                
                if not app_path:
                    raise Exception("No .app file found in the update package")
                
                # Get current app path (if running as .app)
                current_app_path = None
                if getattr(sys, 'frozen', False):
                    # Running as bundled app
                    current_app_path = os.path.dirname(os.path.dirname(os.path.dirname(sys.executable)))
                    if current_app_path.endswith('.app'):
                        # Replace current app with new one
                        backup_path = current_app_path + '.backup'
                        new_app_path = current_app_path + '.new'
                        
                        # Copy new app to temporary location
                        shutil.copytree(app_path, new_app_path)
                        
                        # Create update script
                        script_content = f'''#!/bin/bash
sleep 2
if [ -d "{backup_path}" ]; then
    rm -rf "{backup_path}"
fi
mv "{current_app_path}" "{backup_path}"
mv "{new_app_path}" "{current_app_path}"
open "{current_app_path}"
rm -f "$0"
'''
                        
                        script_path = os.path.join(tempfile.gettempdir(), 'update_script.sh')
                        with open(script_path, 'w') as f:
                            f.write(script_content)
                        os.chmod(script_path, 0o755)
                        
                        # Show completion message
                        progress_dialog.after(0, lambda: self._show_update_complete(progress_dialog, script_path))
                    else:
                        raise Exception("Unable to determine current app location")
                else:
                    # Running as Python script - just show completion
                    progress_dialog.after(0, lambda: self._show_update_complete_script(progress_dialog, app_path))
                    
        except Exception as e:
            progress_dialog.after(0, lambda: self._show_update_error(progress_dialog, str(e)))
        finally:
            # Clean up downloaded file
            try:
                os.unlink(zip_path)
            except:
                pass
    
    def _show_update_complete(self, progress_dialog, script_path):
        """Show update completion dialog for .app"""
        progress_dialog.destroy()
        
        result = messagebox.askyesno(
            "Update Complete",
            "The update has been downloaded and is ready to install.\n\n"
            "The application will restart automatically.\n"
            "Continue with the update?",
            icon="question"
        )
        
        if result:
            # Execute update script and quit
            subprocess.Popen(['bash', script_path])
            self.root.quit()
        else:
            # Clean up
            try:
                os.unlink(script_path)
            except:
                pass
    
    def _show_update_complete_script(self, progress_dialog, app_path):
        """Show update completion dialog for Python script"""
        progress_dialog.destroy()
        
        messagebox.showinfo(
            "Update Downloaded",
            f"The update has been downloaded to:\n{app_path}\n\n"
            "Please replace your current application with the new version."
        )
    
    def _show_update_error(self, progress_dialog, error_msg):
        """Show update error dialog"""
        progress_dialog.destroy()
        messagebox.showerror(
            "Update Failed",
            f"The update could not be completed:\n{error_msg}"
        )

    def save_project(self):
        """Save the current project state to a JSON file"""
        try:
            # Create project data dictionary
            project_data = {
                "metadata": {
                    "saved_date": datetime.now().isoformat(),
                    "app_version": "1.0",
                    "file_format_version": "1.0"
                },
                "form_data": {
                    # Client Information
                    "client_company": self._get_client_company_value(),
                    "indication": self.indication_entry.get() if hasattr(self, 'indication_entry') else "",
                    "treatment_name": self.treatment_entry.get() if hasattr(self, 'treatment_entry') else "",
                    "client_lead": self.lead_entry.get() if hasattr(self, 'lead_entry') else "",
                    "client_role": self.client_role_entry.get() if hasattr(self, 'client_role_entry') else "",
                    "client_email": self.client_email_entry.get() if hasattr(self, 'client_email_entry') else "",
                    "client_phone": getattr(self, 'client_phone_number', ""),
                    "team_members": self.team_dropdown.get_selected_values() if hasattr(self, 'team_dropdown') else [],
                    
                    # Proposal Details
                    "proposal_title": self.title_entry.get() if hasattr(self, 'title_entry') else "",
                    "proposal_writer": self.writer_var.get() if hasattr(self, 'writer_var') else "",
                    "proposal_type": self.proposal_type_var.get() if hasattr(self, 'proposal_type_var') else "",
                    "proposal_template": self.template_var.get() if hasattr(self, 'template_var') else "",
                    "proposal_number": self.number_entry.get() if hasattr(self, 'number_entry') else "",
                    "proposal_date": self.date_entry.get() if hasattr(self, 'date_entry') else "",
                    "project_start_date": self.project_start_entry.get() if hasattr(self, 'project_start_entry') else "",
                    "project_end_date": self.project_end_entry.get() if hasattr(self, 'project_end_entry') else "",
                    
                    # Budget and Timeline
                    "budget": self.budget_entry.get() if hasattr(self, 'budget_entry') else "",
                    "timeline": self.timeline_entry.get() if hasattr(self, 'timeline_entry') else "",
                    
                    # Task Management
                    "current_task_selection": self.task_var.get() if hasattr(self, 'task_var') else ""
                },
                "tasks": [],
                "objectives": {
                    "titles": self.objectives_titles if hasattr(self, 'objectives_titles') else [],
                    "versions": self.objectives_versions if hasattr(self, 'objectives_versions') else []
                },
                "milestone_distribution": getattr(self, 'milestone_distribution', {}),
                "milestone_included": getattr(self, 'milestone_included', {}),
                "milestone_deliverable_names": getattr(self, 'milestone_deliverable_names', {})
            }
            
            # Save task blocks
            if hasattr(self, 'task_blocks'):
                for i, task_block in enumerate(self.task_blocks):
                    task_data = {
                        "index": i,
                        "version_titles": task_block.version_titles,
                        "version_bodies": task_block.version_bodies,
                        "version_fmvs": task_block.version_fmvs,
                        "is_optional": getattr(task_block, 'is_optional', False),
                        "budget": getattr(task_block, 'budget', ''),
                        "timeline": getattr(task_block, 'timeline', ''),
                        "selected_version_index": getattr(task_block, 'selected_version_index', 0)
                    }
                    project_data["tasks"].append(task_data)
            
            # Ask user for save location
            file_path = filedialog.asksaveasfilename(
                defaultextension=".json",
                filetypes=[("Project files", "*.json"), ("All files", "*.*")],
                title="Save Project As"
            )
            
            if file_path:
                with open(file_path, 'w', encoding='utf-8') as f:
                    json.dump(project_data, f, indent=2, ensure_ascii=False)
                
                messagebox.showinfo(
                    "Project Saved", 
                    f"Project successfully saved to:\n{file_path}"
                )
                
        except Exception as e:
            messagebox.showerror(
                "Save Error", 
                f"Failed to save project:\n{str(e)}"
            )

    def load_project(self):
        """Load a project state from a JSON file"""
        try:
            # Ask user for file to load
            file_path = filedialog.askopenfilename(
                filetypes=[("Project files", "*.json"), ("All files", "*.*")],
                title="Load Project"
            )
            
            if not file_path:
                return
                
            with open(file_path, 'r', encoding='utf-8') as f:
                project_data = json.load(f)
            
            # Validate file format
            if "metadata" not in project_data or "form_data" not in project_data:
                messagebox.showerror(
                    "Invalid File", 
                    "The selected file is not a valid project file."
                )
                return
            
            # Clear existing tasks completely
            self.task_blocks = []
            
            # Load form data
            form_data = project_data.get("form_data", {})
            
            # Client Information
            if hasattr(self, 'client_company_var') and form_data.get("client_company"):
                self.client_company_var.set(form_data["client_company"])
            if hasattr(self, 'indication_entry') and form_data.get("indication"):
                self.indication_entry.delete(0, 'end')
                self.indication_entry.insert(0, form_data["indication"])
            if hasattr(self, 'treatment_entry') and form_data.get("treatment_name"):
                self.treatment_entry.delete(0, 'end')
                self.treatment_entry.insert(0, form_data["treatment_name"])
            if hasattr(self, 'lead_entry') and form_data.get("client_lead"):
                self.lead_entry.delete(0, 'end')
                self.lead_entry.insert(0, form_data["client_lead"])
            if hasattr(self, 'client_role_entry') and form_data.get("client_role"):
                self.client_role_entry.delete(0, 'end')
                self.client_role_entry.insert(0, form_data["client_role"])
            if hasattr(self, 'client_email_entry') and form_data.get("client_email"):
                self.client_email_entry.delete(0, 'end')
                self.client_email_entry.insert(0, form_data["client_email"])
            if form_data.get("client_phone"):
                self.client_phone_number = form_data["client_phone"]
            if hasattr(self, 'team_dropdown') and form_data.get("team_members"):
                try:
                    self.team_dropdown.set_selected_values(form_data["team_members"])
                except Exception as e:
                    print(f"Warning: Could not restore team member selections: {e}")
                    # Continue loading other data even if team selection fails
            
            # Proposal Details
            if hasattr(self, 'title_entry') and form_data.get("proposal_title"):
                self.title_entry.delete(0, 'end')
                self.title_entry.insert(0, form_data["proposal_title"])
            if hasattr(self, 'writer_var') and form_data.get("proposal_writer"):
                self.writer_var.set(form_data["proposal_writer"])
            if hasattr(self, 'proposal_type_var') and form_data.get("proposal_type"):
                self.proposal_type_var.set(form_data["proposal_type"])
            if hasattr(self, 'template_var') and form_data.get("proposal_template"):
                self.template_var.set(form_data["proposal_template"])
            if hasattr(self, 'number_entry') and form_data.get("proposal_number"):
                self.number_entry.delete(0, 'end')
                self.number_entry.insert(0, form_data["proposal_number"])
            if hasattr(self, 'date_entry') and form_data.get("proposal_date"):
                self.date_entry.delete(0, 'end')
                self.date_entry.insert(0, form_data["proposal_date"])
            if hasattr(self, 'project_start_entry') and form_data.get("project_start_date"):
                self.project_start_entry.delete(0, 'end')
                self.project_start_entry.insert(0, form_data["project_start_date"])
            if hasattr(self, 'project_end_entry') and form_data.get("project_end_date"):
                self.project_end_entry.delete(0, 'end')
                self.project_end_entry.insert(0, form_data["project_end_date"])
            
            # Budget and Timeline
            if hasattr(self, 'budget_entry') and form_data.get("budget"):
                self.budget_entry.delete(0, 'end')
                self.budget_entry.insert(0, form_data["budget"])
            if hasattr(self, 'timeline_entry') and form_data.get("timeline"):
                self.timeline_entry.delete(0, 'end')
                self.timeline_entry.insert(0, form_data["timeline"])
            
            # Load objectives
            objectives_data = project_data.get("objectives", {})
            if objectives_data.get("titles"):
                self.objectives_titles = objectives_data["titles"]
            if objectives_data.get("versions"):
                self.objectives_versions = objectives_data["versions"]
            
            # Load tasks (task_blocks should already be cleared above)
            tasks_data = project_data.get("tasks", [])
            
            for task_data in tasks_data:
                task_block = TaskBlock(
                    version_titles=task_data.get("version_titles", []),
                    version_bodies=task_data.get("version_bodies", []),
                    version_fmvs=task_data.get("version_fmvs", []),
                    is_optional=task_data.get("is_optional", False)
                )
                # Restore other task properties
                task_block.budget = task_data.get("budget", "")
                task_block.timeline = task_data.get("timeline", "")
                task_block.selected_version_index = task_data.get("selected_version_index", 0)
                
                # Regenerate selected_text from the current version
                if task_block.version_titles and task_block.version_bodies:
                    title = task_block.version_titles[task_block.selected_version_index] if task_block.selected_version_index < len(task_block.version_titles) else task_block.version_titles[0]
                    body = task_block.version_bodies[task_block.selected_version_index] if task_block.selected_version_index < len(task_block.version_bodies) else task_block.version_bodies[0]
                    task_block.selected_text = f"{title}\n\n{body}".strip()
                
                self.task_blocks.append(task_block)
            
            # Update UI
            if hasattr(self, 'rebuild_task_labels'):
                self.rebuild_task_labels()
            
            # Set task selection
            if hasattr(self, 'task_var') and form_data.get("current_task_selection"):
                self.task_var.set(form_data["current_task_selection"])
            
            # Update versions and other UI elements
            if hasattr(self, 'update_versions'):
                self.update_versions()
            if hasattr(self, 'update_total'):
                self.update_total()
            
            # Load milestone distribution
            if "milestone_distribution" in project_data:
                self.milestone_distribution = project_data["milestone_distribution"]
            
            # Load milestone inclusion
            if "milestone_included" in project_data:
                self.milestone_included = project_data["milestone_included"]
            
            # Load milestone deliverable names
            if "milestone_deliverable_names" in project_data:
                self.milestone_deliverable_names = project_data["milestone_deliverable_names"]
            
            # Trigger any necessary updates
            if hasattr(self, '_on_proposal_type_change'):
                self._on_proposal_type_change()
            
            messagebox.showinfo(
                "Project Loaded", 
                f"Project successfully loaded from:\n{file_path}"
            )
            
        except FileNotFoundError:
            messagebox.showerror(
                "File Not Found", 
                "The selected project file could not be found."
            )
        except json.JSONDecodeError:
            messagebox.showerror(
                "Invalid File", 
                "The selected file is not a valid JSON project file."
            )
        except Exception as e:
            messagebox.showerror(
                "Load Error", 
                                 f"Failed to load project:\n{str(e)}"
             )

    def open_milestone_distribution(self):
        """Open the milestone distribution window to allocate budget across deliverables"""
        # Extract all deliverables from task blocks
        deliverables = self._extract_deliverables()
        
        if not deliverables:
            messagebox.showinfo("No Deliverables", "No deliverables found in the current tasks. Please add tasks with deliverables first.")
            return
        
        # Get current total budget
        total_budget = 0
        for block in self.task_blocks:
            budget_str = str(block.budget).replace("$", "").replace(",", "").strip()
            if budget_str.isdigit():
                total_budget += int(budget_str)
        
        if total_budget == 0:
            messagebox.showinfo("No Budget", "Total budget is $0. Please set task budgets first.")
            return
        
        # Create milestone distribution window
        milestone_window = ctk.CTkToplevel(self.root)
        milestone_window.withdraw()  # Hide initially to prevent flashing
        milestone_window.title("Milestone Distribution")
        milestone_window.transient(self.root)
        milestone_window.attributes('-topmost', True)
        
        # Get parent window position and size for positioning
        self.root.update_idletasks()
        parent_x = self.root.winfo_x()
        parent_y = self.root.winfo_y()
        parent_width = self.root.winfo_width()
        parent_height = self.root.winfo_height()
        
        # Calculate center position relative to parent
        dialog_width = 800
        dialog_height = 600
        x = parent_x + (parent_width // 2) - (dialog_width // 2)
        y = parent_y + (parent_height // 2) - (dialog_height // 2)
        
        # Ensure dialog stays on screen
        x = max(0, x)
        y = max(0, y)
        
        # Set final geometry with position
        milestone_window.geometry(f"{dialog_width}x{dialog_height}+{x}+{y}")
        
        # Now show the window in the correct position
        milestone_window.deiconify()
        milestone_window.grab_set()
        
        # Main container
        main_frame = ctk.CTkScrollableFrame(milestone_window, fg_color="#F8FAFC")
        main_frame.pack(fill="both", expand=True, padx=20, pady=20)

        # Header
        header_frame = ctk.CTkFrame(main_frame, fg_color="transparent")
        header_frame.pack(fill="x", pady=(0, 20))

        ctk.CTkLabel(
            header_frame,
            text="Milestone Distribution",
            font=("SF Pro Display", 24, "bold"),
            text_color=self.text_dark
        ).pack(side="left")

        ctk.CTkLabel(
            header_frame,
            text=f"Total Budget: ${total_budget:,}",
            font=("SF Pro Display", 16, "bold"),
            text_color=self.primary_color,
            fg_color="#F3F4F6",
            corner_radius=8
        ).pack(side="right", padx=(10, 0))
        
        # Instructions
        ctk.CTkLabel(
            main_frame,
            text="Use checkboxes to include/exclude deliverables from budget distribution.",
            font=("SF Pro Display", 14),
            text_color=self.text_light
        ).pack(fill="x", pady=(0, 20))
        
        # Initialize milestone distribution data if not exists
        if not hasattr(self, 'milestone_distribution'):
            self.milestone_distribution = {}
            # Set equal distribution initially
            equal_percentage = 100.0 / len(deliverables)
            for i, deliverable in enumerate(deliverables):
                self.milestone_distribution[f"deliverable_{i}"] = equal_percentage
        
        # Initialize deliverable inclusion tracking
        if not hasattr(self, 'milestone_included'):
            self.milestone_included = {}
            # Include all deliverables by default
            for i, deliverable in enumerate(deliverables):
                self.milestone_included[f"deliverable_{i}"] = True
        
        # Initialize deliverable name storage for editing within this window
        if not hasattr(self, 'milestone_deliverable_names'):
            self.milestone_deliverable_names = {}
            # Initialize with original deliverable names
            for i, deliverable in enumerate(deliverables):
                self.milestone_deliverable_names[f"deliverable_{i}"] = deliverable['deliverable']
        
        # Create deliverable distribution items
        self.milestone_sliders = {}
        self.milestone_labels = {}
        self.milestone_amount_labels = {}
        self.milestone_checkboxes = {}
        
        for i, deliverable in enumerate(deliverables):
            self._create_milestone_item(main_frame, i, deliverable, total_budget)
        
        # Total percentage display
        total_frame = ctk.CTkFrame(main_frame, fg_color="#EFF6FF", corner_radius=10)
        total_frame.pack(fill="x", pady=(20, 10))
        
        total_inner = ctk.CTkFrame(total_frame, fg_color="transparent")
        total_inner.pack(fill="x", padx=20, pady=15)

        ctk.CTkLabel(
            total_inner,
            text="Total Allocation:",
            font=("SF Pro Display", 16, "bold"),
            text_color=self.text_dark
        ).pack(side="left")
        
        self.total_percentage_label = ctk.CTkLabel(
            total_inner,
            text="100.0%",
            font=("SF Pro Display", 16, "bold"),
            text_color=self.success_color
        )
        self.total_percentage_label.pack(side="right")
        
        # Buttons
        button_frame = ctk.CTkFrame(main_frame, fg_color="transparent")
        button_frame.pack(fill="x", pady=(20, 0))
        
        ModernButton(
            button_frame,
            text="Cancel",
            command=milestone_window.destroy,
            fg_color="#6B7280",
            hover_color="#9CA3AF",
            width=120,
            height=40,
            text_color="white"
        ).pack(side="right", padx=(10, 0))
        
        ModernButton(
            button_frame,
            text="Apply Distribution",
            command=lambda: self._apply_milestone_distribution(milestone_window),
            fg_color="#10B981",
            hover_color="#34D399",
            width=150,
            height=40,
            text_color="white"
        ).pack(side="right")
        
        ModernButton(
            button_frame,
            text="Reset to Equal",
            command=lambda: self._reset_equal_distribution(deliverables, total_budget),
            fg_color="#F59E0B",
            hover_color="#FBBF24",
            width=130,
            height=40,
            text_color="white"
        ).pack(side="left")
    
    def _extract_deliverables(self):
        """Extract all deliverables from task blocks"""
        deliverables = []
        
        for i, block in enumerate(self.task_blocks):
            # Get the selected version's content
            if block.version_bodies:
                body = block.version_bodies[block.selected_version_index] if block.selected_version_index < len(block.version_bodies) else block.version_bodies[0]
                
                # Parse deliverable from the body
                lines = body.split('\n')
                for line in lines:
                    line = line.strip()
                    if line.startswith("Deliverable"):
                        # Extract deliverable text
                        if ":" in line:
                            deliverable_text = line.split(":", 1)[1].strip()
                        else:
                            deliverable_text = line
                        
                        deliverables.append({
                            'task_index': i,
                            'task_title': block.version_titles[block.selected_version_index] if block.selected_version_index < len(block.version_titles) else block.version_titles[0],
                            'deliverable': deliverable_text,
                            'budget': block.budget
                        })
                        break
        
        return deliverables
    
    def _create_milestone_item(self, parent, index, deliverable, total_budget):
        """Create a single milestone distribution item"""
        item_frame = ctk.CTkFrame(parent, fg_color="white", corner_radius=10)
        item_frame.pack(fill="x", pady=5)
        
        content_frame = ctk.CTkFrame(item_frame, fg_color="transparent")
        content_frame.pack(fill="x", padx=20, pady=15)
        
        # Task number header
        task_header = ctk.CTkFrame(content_frame, fg_color="transparent")
        task_header.pack(fill="x", pady=(0, 5))
        
        ctk.CTkLabel(
            task_header,
            text=f"Task {deliverable['task_index'] + 1}",
            font=("SF Pro Display", 12, "bold"),
            text_color=self.text_light
        ).pack(anchor="w")
        
        # Deliverable name with checkbox (editable)
        title_frame = ctk.CTkFrame(content_frame, fg_color="transparent")
        title_frame.pack(fill="x", pady=(0, 10))
        
        # Checkbox and deliverable name row
        checkbox_row = ctk.CTkFrame(title_frame, fg_color="transparent")
        checkbox_row.pack(fill="x")
        
        # Include/Exclude checkbox
        percentage_key = f"deliverable_{index}"
        is_included = self.milestone_included.get(percentage_key, True)
        
        self.milestone_checkboxes[percentage_key] = ctk.CTkCheckBox(
            checkbox_row,
            text="",
            width=20,
            height=20,
            command=lambda key=percentage_key: self._on_deliverable_toggle(key)
        )
        self.milestone_checkboxes[percentage_key].pack(side="left", padx=(0, 10))
        if is_included:
            self.milestone_checkboxes[percentage_key].select()
        
        # Editable deliverable name entry
        if not hasattr(self, 'milestone_deliverable_entries'):
            self.milestone_deliverable_entries = {}
        
        # Get current deliverable name (either custom or original)
        current_name = self.milestone_deliverable_names.get(percentage_key, deliverable['deliverable'])
        
        self.milestone_deliverable_entries[percentage_key] = ModernEntry(
            checkbox_row,
            width=400,
            height=30
        )
        self.milestone_deliverable_entries[percentage_key].pack(side="left", fill="x", expand=True, padx=(0, 10))
        self.milestone_deliverable_entries[percentage_key].insert(0, current_name)
        
        # Bind to save deliverable name changes
        self.milestone_deliverable_entries[percentage_key].bind(
            "<KeyRelease>", 
            lambda event, key=percentage_key: self._on_deliverable_name_change(key)
        )
        self.milestone_deliverable_entries[percentage_key].bind(
            "<FocusOut>", 
            lambda event, key=percentage_key: self._on_deliverable_name_change(key)
        )
        
        # Slider and percentage controls
        slider_frame = ctk.CTkFrame(content_frame, fg_color="transparent")
        slider_frame.pack(fill="x", pady=(0, 10))
        
        # Get current values
        current_percentage = self.milestone_distribution.get(percentage_key, 100.0 / len(self._extract_deliverables()))
        
        # Amount label (rightmost)
        amount = (current_percentage / 100.0) * total_budget
        self.milestone_amount_labels[percentage_key] = ctk.CTkLabel(
            slider_frame,
            text=f"${amount:,.0f}",
            font=("SF Pro Display", 14, "bold"),
            text_color=self.success_color
        )
        self.milestone_amount_labels[percentage_key].pack(side="right", padx=(10, 0))
        
        # Manual price input (right side, before percentage)
        price_frame = ctk.CTkFrame(slider_frame, fg_color="transparent")
        price_frame.pack(side="right", padx=(10, 0))
        
        # Dollar symbol
        ctk.CTkLabel(
            price_frame,
            text="$",
            font=("SF Pro Display", 12, "bold"),
            text_color=self.text_dark
        ).pack(side="left")
        
        # Create price input entry
        if not hasattr(self, 'milestone_price_entries'):
            self.milestone_price_entries = {}
        
        self.milestone_price_entries[percentage_key] = ModernEntry(
            price_frame, 
            width=80, 
            height=30
        )
        self.milestone_price_entries[percentage_key].pack(side="left")
        self.milestone_price_entries[percentage_key].insert(0, f"{amount:,.0f}")
        
        # Bind price input events
        self.milestone_price_entries[percentage_key].bind(
            "<KeyRelease>", 
            lambda event, key=percentage_key: self._on_price_entry_change(key)
        )
        self.milestone_price_entries[percentage_key].bind(
            "<FocusOut>", 
            lambda event, key=percentage_key: self._on_price_entry_change(key)
        )
        
        # Manual percentage input (right side)
        input_frame = ctk.CTkFrame(slider_frame, fg_color="transparent")
        input_frame.pack(side="right", padx=(10, 0))
        
        # Create percentage input entry with validation
        if not hasattr(self, 'milestone_entries'):
            self.milestone_entries = {}
        
        self.milestone_entries[percentage_key] = ModernEntry(
            input_frame, 
            width=60, 
            height=30
        )
        self.milestone_entries[percentage_key].pack(side="left")
        self.milestone_entries[percentage_key].insert(0, f"{current_percentage:.1f}")
        
        # Bind validation and update events
        self.milestone_entries[percentage_key].bind(
            "<KeyRelease>", 
            lambda event, key=percentage_key: self._on_percentage_entry_change(key)
        )
        self.milestone_entries[percentage_key].bind(
            "<FocusOut>", 
            lambda event, key=percentage_key: self._on_percentage_entry_change(key)
        )
        
        # Percentage symbol
        ctk.CTkLabel(
            input_frame,
            text="%",
            font=("SF Pro Display", 12, "bold"),
            text_color=self.text_dark
        ).pack(side="left", padx=(2, 0))
        
        # Slider with 5% increments (20 steps for 0-100%)
        self.milestone_sliders[percentage_key] = ctk.CTkSlider(
            slider_frame,
            from_=0,
            to=100,
            number_of_steps=20,  # 20 steps = 5% increments
            command=lambda value, key=percentage_key: self._on_milestone_slider_change(key, value)
        )
        self.milestone_sliders[percentage_key].set(current_percentage)
        self.milestone_sliders[percentage_key].pack(side="left", fill="x", expand=True, padx=(0, 10))
        
        # Set initial state based on inclusion
        if not is_included:
            self.milestone_sliders[percentage_key].configure(state="disabled")
            self.milestone_entries[percentage_key].configure(state="disabled")
            self.milestone_deliverable_entries[percentage_key].configure(state="disabled")
            self.milestone_price_entries[percentage_key].configure(state="disabled")
            self.milestone_amount_labels[percentage_key].configure(text_color=self.text_light)
    
    def _on_milestone_slider_change(self, key, value):
        """Handle milestone slider value change"""
        # Get current total budget dynamically
        total_budget = 0
        for block in self.task_blocks:
            budget_str = str(block.budget).replace("$", "").replace(",", "").strip()
            if budget_str and budget_str != "0":
                try:
                    total_budget += float(budget_str)
                except ValueError:
                    pass
        
        # Round to nearest 5% for slider
        rounded_value = round(float(value) / 5.0) * 5.0
        self.milestone_distribution[key] = rounded_value
        
        # Update entry field
        if key in self.milestone_entries:
            self.milestone_entries[key].delete(0, "end")
            self.milestone_entries[key].insert(0, f"{rounded_value:.1f}")
        
        # Update amount label
        amount = (rounded_value / 100.0) * total_budget
        self.milestone_amount_labels[key].configure(text=f"${amount:,.0f}")
        
        # Update price entry field
        if key in self.milestone_price_entries:
            self.milestone_price_entries[key].delete(0, "end")
            self.milestone_price_entries[key].insert(0, f"{amount:,.0f}")
        
        # Update total percentage - only count included deliverables
        total_percentage = sum(percentage for k, percentage in self.milestone_distribution.items() 
                             if self.milestone_included.get(k, True))
        self.total_percentage_label.configure(text=f"{total_percentage:.1f}%")
        
        # Change color based on total
        if abs(total_percentage - 100.0) < 0.1:
            self.total_percentage_label.configure(text_color=self.success_color)
        else:
            self.total_percentage_label.configure(text_color=self.danger_color)
    
    def _on_percentage_entry_change(self, key):
        """Handle manual percentage entry change"""
        # Get current total budget dynamically
        total_budget = 0
        for block in self.task_blocks:
            budget_str = str(block.budget).replace("$", "").replace(",", "").strip()
            if budget_str and budget_str != "0":
                try:
                    total_budget += float(budget_str)
                except ValueError:
                    pass
        
        try:
            # Get the entry value
            entry_text = self.milestone_entries[key].get().strip()
            if not entry_text:
                return
            
            # Parse and validate the percentage
            percentage = float(entry_text)
            if percentage < 0:
                percentage = 0
            elif percentage > 100:
                percentage = 100
            
            # Update the stored value
            self.milestone_distribution[key] = percentage
            
            # Update slider position
            if key in self.milestone_sliders:
                self.milestone_sliders[key].set(percentage)
            
            # Update amount label
            amount = (percentage / 100.0) * total_budget
            self.milestone_amount_labels[key].configure(text=f"${amount:,.0f}")
            
            # Update price entry field
            if key in self.milestone_price_entries:
                self.milestone_price_entries[key].delete(0, "end")
                self.milestone_price_entries[key].insert(0, f"{amount:,.0f}")
            
            # Update total percentage - only count included deliverables
            total_percentage = sum(percentage for k, percentage in self.milestone_distribution.items() 
                                 if self.milestone_included.get(k, True))
            self.total_percentage_label.configure(text=f"{total_percentage:.1f}%")
            
            # Change color based on total
            if abs(total_percentage - 100.0) < 0.1:
                self.total_percentage_label.configure(text_color=self.success_color)
            else:
                self.total_percentage_label.configure(text_color=self.danger_color)
                
        except ValueError:
            # Invalid input - revert to stored value
            if key in self.milestone_distribution:
                stored_value = self.milestone_distribution[key]
                self.milestone_entries[key].delete(0, "end")
                self.milestone_entries[key].insert(0, f"{stored_value:.1f}")
    
    def _on_deliverable_name_change(self, key):
        """Handle deliverable name change in the milestone window"""
        if key in self.milestone_deliverable_entries:
            # Save the new deliverable name (only affects this window)
            new_name = self.milestone_deliverable_entries[key].get().strip()
            if new_name:
                self.milestone_deliverable_names[key] = new_name

    def _on_price_entry_change(self, key):
        """Handle manual price entry change"""
        # Get current total budget dynamically
        total_budget = 0
        for block in self.task_blocks:
            budget_str = str(block.budget).replace("$", "").replace(",", "").strip()
            if budget_str and budget_str != "0":
                try:
                    total_budget += float(budget_str)
                except ValueError:
                    pass
        
        if total_budget <= 0:
            return
        
        try:
            # Get the price value and clean it
            price_text = self.milestone_price_entries[key].get().strip().replace("$", "").replace(",", "")
            if not price_text:
                return
            
            # Parse and validate the price
            price = float(price_text)
            if price < 0:
                price = 0
            elif price > total_budget:
                price = total_budget
            
            # Calculate percentage from price
            percentage = (price / total_budget) * 100.0
            
            # Update the stored percentage
            self.milestone_distribution[key] = percentage
            
            # Update slider position
            if key in self.milestone_sliders:
                self.milestone_sliders[key].set(percentage)
            
            # Update percentage entry
            if key in self.milestone_entries:
                self.milestone_entries[key].delete(0, "end")
                self.milestone_entries[key].insert(0, f"{percentage:.1f}")
            
            # Update amount label
            self.milestone_amount_labels[key].configure(text=f"${price:,.0f}")
            
            # Update total percentage - only count included deliverables
            total_percentage = sum(percentage for k, percentage in self.milestone_distribution.items() 
                                 if self.milestone_included.get(k, True))
            self.total_percentage_label.configure(text=f"{total_percentage:.1f}%")
            
            # Change color based on total
            if abs(total_percentage - 100.0) < 0.1:
                self.total_percentage_label.configure(text_color=self.success_color)
            else:
                self.total_percentage_label.configure(text_color=self.danger_color)
                
        except ValueError:
            # Invalid input - revert to stored value
            if key in self.milestone_distribution:
                stored_percentage = self.milestone_distribution[key]
                stored_amount = (stored_percentage / 100.0) * total_budget
                self.milestone_price_entries[key].delete(0, "end")
                self.milestone_price_entries[key].insert(0, f"{stored_amount:,.0f}")
    
    def _on_deliverable_toggle(self, key):
        """Handle deliverable inclusion/exclusion toggle"""
        # Get current deliverables and total budget dynamically
        deliverables = self._extract_deliverables()
        total_budget = 0
        for block in self.task_blocks:
            budget_str = str(block.budget).replace("$", "").replace(",", "").strip()
            if budget_str and budget_str != "0":
                try:
                    total_budget += float(budget_str)
                except ValueError:
                    pass
        
        # Update inclusion status
        is_checked = self.milestone_checkboxes[key].get()
        self.milestone_included[key] = is_checked
        
        # Enable/disable controls
        if is_checked:
            # Enable controls
            self.milestone_sliders[key].configure(state="normal")
            self.milestone_entries[key].configure(state="normal")
            if key in self.milestone_deliverable_entries:
                self.milestone_deliverable_entries[key].configure(state="normal")
            if key in self.milestone_price_entries:
                self.milestone_price_entries[key].configure(state="normal")
            self.milestone_amount_labels[key].configure(text_color=self.success_color)
        else:
            # Disable controls and set percentage to 0
            self.milestone_sliders[key].configure(state="disabled")
            self.milestone_entries[key].configure(state="disabled")
            if key in self.milestone_deliverable_entries:
                self.milestone_deliverable_entries[key].configure(state="disabled")
            if key in self.milestone_price_entries:
                self.milestone_price_entries[key].configure(state="disabled")
            self.milestone_amount_labels[key].configure(text_color=self.text_light)
            
            # Set percentage to 0 for excluded deliverables
            self.milestone_distribution[key] = 0.0
            self.milestone_sliders[key].set(0)
            self.milestone_entries[key].delete(0, "end")
            self.milestone_entries[key].insert(0, "0.0")
            self.milestone_amount_labels[key].configure(text="$0")
        
        # Recalculate distribution for included deliverables
        self._recalculate_distribution(deliverables, total_budget)
    
    def _recalculate_distribution(self, deliverables, total_budget):
        """Recalculate equal distribution among included deliverables"""
        # Count included deliverables
        included_count = sum(1 for i in range(len(deliverables)) 
                           if self.milestone_included.get(f"deliverable_{i}", True))
        
        if included_count == 0:
            # No deliverables included - set total to 0%
            self.total_percentage_label.configure(text="0.0%", text_color=self.danger_color)
            return
        
        # Calculate equal percentage for included deliverables
        equal_percentage = 100.0 / included_count
        
        # Update only included deliverables
        for i in range(len(deliverables)):
            key = f"deliverable_{i}"
            if self.milestone_included.get(key, True):
                self.milestone_distribution[key] = equal_percentage
                
                # Update controls
                if key in self.milestone_sliders:
                    self.milestone_sliders[key].set(equal_percentage)
                if key in self.milestone_entries:
                    self.milestone_entries[key].delete(0, "end")
                    self.milestone_entries[key].insert(0, f"{equal_percentage:.1f}")
                if key in self.milestone_amount_labels:
                    amount = (equal_percentage / 100.0) * total_budget
                    self.milestone_amount_labels[key].configure(text=f"${amount:,.0f}")
                if key in self.milestone_price_entries:
                    amount = (equal_percentage / 100.0) * total_budget
                    self.milestone_price_entries[key].delete(0, "end")
                    self.milestone_price_entries[key].insert(0, f"{amount:,.0f}")
        
        # Update total percentage
        total_percentage = sum(self.milestone_distribution.values())
        self.total_percentage_label.configure(text=f"{total_percentage:.1f}%")
        
        # Change color based on total
        if abs(total_percentage - 100.0) < 0.1:
            self.total_percentage_label.configure(text_color=self.success_color)
        else:
            self.total_percentage_label.configure(text_color=self.danger_color)
    
    def _reset_equal_distribution(self, deliverables, total_budget):
        """Reset all sliders to equal distribution"""
        equal_percentage = 100.0 / len(deliverables)
        
        for i in range(len(deliverables)):
            key = f"deliverable_{i}"
            self.milestone_distribution[key] = equal_percentage
            
            # Update slider
            if key in self.milestone_sliders:
                self.milestone_sliders[key].set(equal_percentage)
            
            # Update entry field
            if key in self.milestone_entries:
                self.milestone_entries[key].delete(0, "end")
                self.milestone_entries[key].insert(0, f"{equal_percentage:.1f}")
            
            # Update amount label
            if key in self.milestone_amount_labels:
                amount = (equal_percentage / 100.0) * total_budget
                self.milestone_amount_labels[key].configure(text=f"${amount:,.0f}")
            
            # Update price entry
            if key in self.milestone_price_entries:
                amount = (equal_percentage / 100.0) * total_budget
                self.milestone_price_entries[key].delete(0, "end")
                self.milestone_price_entries[key].insert(0, f"{amount:,.0f}")
        
        # Update total
        self.total_percentage_label.configure(text="100.0%", text_color=self.success_color)
    
    def _apply_milestone_distribution(self, window):
        """Apply the milestone distribution and close window"""
        # Check if total equals 100%
        total_percentage = sum(self.milestone_distribution.values())
        if abs(total_percentage - 100.0) > 0.1:
            messagebox.showerror("Invalid Distribution", f"Total allocation must equal 100%. Current total: {total_percentage:.1f}%")
            return
        
        # Store the distribution (it's already stored in self.milestone_distribution)
        messagebox.showinfo("Success", "Milestone distribution applied successfully!\n\nThe budget allocation will now be used when generating proposals with BudgetSplit placeholders.")
        window.destroy()

    def on_closing(self):
        """Handle application closing with optional auto-save"""
        try:
            # Check if there's any data to save
            has_data = False
            
            # Check form fields for any data
            client_value = self._get_client_company_value()
            if (client_value and client_value != "Select Client Company"):
                has_data = True
            elif (hasattr(self, 'indication_entry') and self.indication_entry.get()):
                has_data = True
            elif (hasattr(self, 'treatment_entry') and self.treatment_entry.get()):
                has_data = True
            elif (hasattr(self, 'title_entry') and self.title_entry.get()):
                has_data = True
            elif (hasattr(self, 'task_blocks') and self.task_blocks):
                has_data = True
            
            if has_data:
                response = self._show_save_confirmation_dialog()
                
                if response is True:  # Yes - save and close
                    self.save_project()
                    self.root.destroy()
                elif response is False:  # No - close without saving
                    self.root.destroy()
                # response is None means Cancel - do nothing, stay open
            else:
                # No data to save, just close
                self.root.destroy()
                
        except Exception as e:
            print(f"Error during closing: {e}")
            self.root.destroy()

    def _show_save_confirmation_dialog(self):
        """Show a custom save confirmation dialog positioned over the main window"""
        dialog = ctk.CTkToplevel(self.root)
        dialog.withdraw()  # Hide initially to prevent flashing
        dialog.transient(self.root)
        dialog.attributes('-topmost', True)
        dialog.title("Save Project?")
        dialog.configure(fg_color="#F8FAFC", corner_radius=20)
        dialog.resizable(False, False)
        
        # Position relative to parent window
        self.root.update_idletasks()
        parent_x = self.root.winfo_x()
        parent_y = self.root.winfo_y()
        parent_width = self.root.winfo_width()
        parent_height = self.root.winfo_height()
        
        dialog_width = 520
        dialog_height = 240
        x = parent_x + (parent_width // 2) - (dialog_width // 2)
        y = parent_y + (parent_height // 2) - (dialog_height // 2)
        
        # Ensure dialog stays on screen
        x = max(0, x)
        y = max(0, y)
        
        dialog.geometry(f"{dialog_width}x{dialog_height}+{x}+{y}")
        
        # Content
        content_frame = ctk.CTkFrame(dialog, fg_color="white", corner_radius=15)
        content_frame.pack(fill="both", expand=True, padx=25, pady=20)
        
        # Title
        ctk.CTkLabel(
            content_frame,
            text="💾 Save Project?",
            font=("SF Pro Display", 22, "bold"),
            text_color="#1F2937"
        ).pack(pady=(20, 12))
        
        # Message
        ctk.CTkLabel(
            content_frame,
            text="You have unsaved work. Would you like to save your project before closing?",
            font=("SF Pro Display", 15),
            text_color="#6B7280",
            wraplength=460
        ).pack(pady=(0, 20))
        
        # Button frame
        button_frame = ctk.CTkFrame(content_frame, fg_color="transparent")
        button_frame.pack(fill="x", pady=(0, 20))
        
        # Result variable
        result = [None]  # Use list to allow modification in nested functions
        
        # Button functions
        def on_yes():
            result[0] = True
            dialog.destroy()
        
        def on_no():
            result[0] = False
            dialog.destroy()
        
        def on_cancel():
            result[0] = None
            dialog.destroy()
        
        # Create centered button container
        button_container = ctk.CTkFrame(button_frame, fg_color="transparent")
        button_container.pack(expand=True)
        
        # Buttons with better spacing and consistent sizing
        ctk.CTkButton(
            button_container,
            text="✅ Save & Close",
            command=on_yes,
            fg_color="#10B981",
            hover_color="#059669",
            width=130,
            height=40,
            font=("SF Pro Display", 14, "bold"),
            text_color="white"
        ).pack(side="left", padx=(0, 8))
        
        ctk.CTkButton(
            button_container,
            text="❌ Don't Save",
            command=on_no,
            fg_color="#EF4444",
            hover_color="#DC2626",  
            width=130,
            height=40,
            font=("SF Pro Display", 14, "bold"),
            text_color="white"
        ).pack(side="left", padx=(0, 8))
        
        ctk.CTkButton(
            button_container,
            text="↩️ Cancel",
            command=on_cancel,
            fg_color="#6B7280",
            hover_color="#4B5563",
            width=130,
            height=40,
            font=("SF Pro Display", 14, "bold"),
            text_color="white"
        ).pack(side="left")
        
        # Show dialog and wait
        dialog.deiconify()
        dialog.grab_set()
        dialog.wait_window()
        
        return result[0]

if __name__ == '__main__':
    # Set modern appearance
    ctk.set_appearance_mode("light")
    ctk.set_default_color_theme("blue")
    
    root = ctk.CTk()
    root.resizable(True, True)


    ProposalApp(root)
    root.mainloop()