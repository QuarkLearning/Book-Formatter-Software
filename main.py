import shutil
import os
import json
import uuid
import subprocess
import tempfile 

from fastapi import FastAPI, UploadFile, File, Form, Request, BackgroundTasks, HTTPException
from fastapi.responses import FileResponse
from fastapi.templating import Jinja2Templates
from fastapi.staticfiles import StaticFiles
from fastapi.concurrency import run_in_threadpool
from pydantic import BaseModel
from typing import Optional

from formatter import DocxFormatter  # safe import

# ---------------- PATH SAFETY ----------------
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

app = FastAPI()
templates = Jinja2Templates(directory=os.path.join(BASE_DIR, "templates"))
app.mount(
    "/static",
    StaticFiles(directory=os.path.join(BASE_DIR, "static")),
    name="static"
)

# --- 1. STRICT CONFIGURATION MODELS (PRESERVED) ---

class LayoutConfig(BaseModel):
    type: str = "crown"
    custom_width: Optional[float] = 7.25
    custom_height: Optional[float] = 9.5
    custom_margin: Optional[float] = 0.833

class SpacingConfig(BaseModel):
    before: float = 2.0
    after: float = 5.0

class FontSettings(BaseModel):
    name: str = "Times New Roman"
    size: float = 11.0
    bold: Optional[bool] = False
    italic: Optional[bool] = False
    case: Optional[str] = "TITLE"

class FontsConfig(BaseModel):
    body: FontSettings
    heading1: FontSettings
    heading2: FontSettings
    heading3: FontSettings
    folio: FontSettings
    caption: FontSettings
    equation: FontSettings

class ChapterOpeningConfig(BaseModel):
    style_choice: int = 2
    alignment: str = "CENTER"
    title_font: str = "Franklin Gothic Book"
    title_size: int = 16
    title_bold: bool = True
    title_case: str = "UPPER"
    number_font: str = "Arial"
    number_size: int = 20
    number_bold: bool = True

class FullConfig(BaseModel):
    layout: LayoutConfig
    spacing: SpacingConfig
    fonts: FontsConfig
    chapter_opening: ChapterOpeningConfig

# --- HELPER: DOC CONVERSION (IMPORT & EXPORT) ---

def convert_doc_to_docx_headless(doc_path: str) -> str:
    """
    Converts a .doc file to .docx using LibreOffice in headless mode.
    Returns the path to the newly created .docx file.
    """
    out_dir = os.path.dirname(doc_path)
    
    # Command for LibreOffice (Requires apt-get install libreoffice on server)
    cmd = [
        'libreoffice', '--headless', '--convert-to', 'docx', 
        doc_path, '--outdir', out_dir
    ]
    
    try:
        # Run conversion
        subprocess.run(cmd, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        
        # Calculate expected output filename (LibreOffice auto-names it)
        base_name = os.path.splitext(os.path.basename(doc_path))[0]
        new_path = os.path.join(out_dir, base_name + ".docx")
        
        if not os.path.exists(new_path):
            raise FileNotFoundError("LibreOffice conversion output not found.")
            
        return new_path
        
    except FileNotFoundError:
        # This triggers if 'libreoffice' command is missing in the OS
        raise HTTPException(status_code=500, detail="Server Error: LibreOffice not installed. Cannot convert .doc files.")
    except subprocess.CalledProcessError as e:
        print(f"Conversion Error: {e.stderr.decode()}")
        raise HTTPException(status_code=422, detail="Failed to convert .doc file. The file might be corrupted.")

def convert_docx_to_doc_headless(docx_path: str) -> str:
    """
    Converts a .docx file BACK to .doc using LibreOffice in headless mode.
    Returns the path to the newly created .doc file.
    """
    out_dir = os.path.dirname(docx_path)
    
    # Command to convert TO .doc (binary Word 97-2003 format)
    cmd = [
        'libreoffice', '--headless', '--convert-to', 'doc', 
        docx_path, '--outdir', out_dir
    ]
    
    try:
        subprocess.run(cmd, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        
        # Calculate new filename
        base_name = os.path.splitext(os.path.basename(docx_path))[0]
        new_path = os.path.join(out_dir, base_name + ".doc")
        
        if not os.path.exists(new_path):
            raise FileNotFoundError("LibreOffice export output not found.")
            
        return new_path
        
    except Exception as e:
        print(f"Export Error: {e}")
        raise HTTPException(status_code=500, detail="Failed to convert output back to .doc format.")

# --- 2. ROUTES ---

@app.get("/")
def read_root(request: Request):
    # Pass the request directly, and use keyword arguments to be safe
    return templates.TemplateResponse(request=request, name="index.html")

@app.post("/process/")
async def process_doc(
    background_tasks: BackgroundTasks,
    file: UploadFile = File(...),
    book_title: str = Form(...),
    chapter_title: str = Form(...),
    chapter_num: str = Form(...),
    config_json: str = Form(...),
    output_format: str = Form("docx") # New optional field (default: docx)
):
    # --- 1. VALIDATION ---
    filename = file.filename.lower()
    if not (filename.endswith(".docx") or filename.endswith(".doc")):
        return {"error": "Only .doc and .docx files are supported"}

    # 2. Parse Config
    try:
        config_dict = json.loads(config_json)
    except json.JSONDecodeError:
         return {"error": "Invalid Configuration JSON"}

    # 3. SAFE TEMP DIRECTORY
    # We use a temp directory to keep all intermediate conversion files isolated
    temp_dir = tempfile.mkdtemp()
    
    # Determine input extension
    ext = ".doc" if filename.endswith(".doc") else ".docx"
    input_path = os.path.join(temp_dir, f"input_file{ext}")
    output_path = os.path.join(temp_dir, "formatted_output.docx")

    # Save Uploaded File
    with open(input_path, "wb") as buffer:
        shutil.copyfileobj(file.file, buffer)
    file.file.close()

    # 4. CONVERSION LOGIC (Input Branching)
    docx_to_process = input_path
    
    if filename.endswith(".doc"):
        # Convert .doc -> .docx BEFORE formatting
        # We run this in threadpool to avoid blocking the async event loop
        docx_to_process = await run_in_threadpool(convert_doc_to_docx_headless, input_path)

    # 5. Formatter Execution (Sync wrapper for CPU bound task)
    def run_formatter_sync():
        formatter = DocxFormatter(
            input_path=docx_to_process, # Always passing a valid .docx path now
            output_path=output_path,
            book_title=book_title,
            chapter_title=chapter_title,
            config=config_dict
        )
        formatter.add_chapter_opening(chapter_title, chapter_num)
        do_strip = config_dict.get("automation", {}).get("strip_heading_numbers", False)
        formatter.save(do_strip)

    await run_in_threadpool(run_formatter_sync)

    # --- 6. EXPORT LOGIC (Output Branching) ---
    final_output_path = output_path # Default to the formatted .docx
    media_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    download_ext = ".docx"

    # If user specifically requested .doc output
    if output_format.lower() == "doc":
        final_output_path = await run_in_threadpool(convert_docx_to_doc_headless, output_path)
        media_type = "application/msword"
        download_ext = ".doc"

    # 7. CLEANUP TASK
    # Remove the entire temporary directory (cleans up input, converted docx, doc, and output)
    background_tasks.add_task(shutil.rmtree, temp_dir)

    return FileResponse(
        final_output_path,
        filename=f"Formatted_{os.path.splitext(file.filename)[0]}{download_ext}",
        media_type=media_type
    )