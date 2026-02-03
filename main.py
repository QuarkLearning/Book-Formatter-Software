import shutil
import os
import json
import uuid

from fastapi import FastAPI, UploadFile, File, Form, Request, BackgroundTasks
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

# --- 1. STRICT CONFIGURATION MODELS ---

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

# --- 2. ROUTES ---

@app.get("/")
def read_root(request: Request):
    return templates.TemplateResponse("index.html", {"request": request})

@app.post("/process/")
async def process_doc(
    background_tasks: BackgroundTasks,
    file: UploadFile = File(...),
    book_title: str = Form(...),
    chapter_title: str = Form(...),
    chapter_num: str = Form(...),
    config_json: str = Form(...)
):
    # --- FILE TYPE SAFETY ---
    if not file.filename.lower().endswith(".docx"):
        return {"error": "Only .docx files are supported"}

    # 1. Parse Config
    config_dict = json.loads(config_json)

    # 2. SAFE TEMP FILES (DEPLOYMENT SAFE)
    uid = uuid.uuid4().hex
    input_path = f"/tmp/{uid}_input.docx"
    output_path = f"/tmp/{uid}_output.docx"

    with open(input_path, "wb") as buffer:
        shutil.copyfileobj(file.file, buffer)

    file.file.close()

    # 3. Formatter Execution (NON-BLOCKING)
    formatter = DocxFormatter(
        input_path=input_path,
        output_path=output_path,
        book_title=book_title,
        chapter_title=chapter_title,
        config=config_dict
    )

    formatter.add_chapter_opening(chapter_title, chapter_num)

    do_strip = config_dict.get("automation", {}).get("strip_heading_numbers", False)

    await run_in_threadpool(formatter.save, do_strip)

    # 4. CLEANUP (CRITICAL FOR CLOUD)
    background_tasks.add_task(os.remove, input_path)
    background_tasks.add_task(os.remove, output_path)

    return FileResponse(
        output_path,
        filename=f"formatted_{file.filename}",
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )
