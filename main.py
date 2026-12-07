from __future__ import annotations
import csv, io, json, os, re, shutil, sqlite3, uuid
from datetime import datetime, date
from pathlib import Path
from typing import Optional
from fastapi import FastAPI, UploadFile, File, Form, HTTPException, Query
from fastapi.responses import HTMLResponse, FileResponse, StreamingResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
from openpyxl import Workbook
from pypdf import PdfReader

BASE = Path(__file__).resolve().parent.parent
DATA = Path(os.getenv("OILBILL_DATA_DIR", BASE / "data"))
UPLOADS = DATA / "uploads"
DB = DATA / "oilbill.sqlite3"
UPLOADS.mkdir(parents=True, exist_ok=True)

app = FastAPI(title="OIL BILL MANAGEMENT PRO", version="1.0.0")
app.mount("/static", StaticFiles(directory=str(BASE / "static")), name="static")

def connect():
    c = sqlite3.connect(DB)
    c.row_factory = sqlite3.Row
    c.execute("PRAGMA foreign_keys=ON")
    return c

def init_db():
    with connect() as c:
        c.executescript("""
        CREATE TABLE IF NOT EXISTS bills(
          id INTEGER PRIMARY KEY AUTOINCREMENT,
          bill_date TEXT NOT NULL DEFAULT '',
          vendor TEXT NOT NULL DEFAULT '',
          tax_invoice_no TEXT NOT NULL DEFAULT '',
          tax_id TEXT NOT NULL DEFAULT '',
          branch TEXT NOT NULL DEFAULT '',
          vehicle TEXT NOT NULL DEFAULT '',
          liters REAL NOT NULL DEFAULT 0,
          subtotal REAL NOT NULL DEFAULT 0,
          vat REAL NOT NULL DEFAULT 0,
          total REAL NOT NULL DEFAULT 0,
          expense_category TEXT NOT NULL DEFAULT 'น้ำมันเชื้อเพลิง',
          notes TEXT NOT NULL DEFAULT '',
          original_name TEXT NOT NULL DEFAULT '',
          stored_name TEXT NOT NULL DEFAULT '',
          mime_type TEXT NOT NULL DEFAULT '',
          ocr_text TEXT NOT NULL DEFAULT '',
          opened INTEGER NOT NULL DEFAULT 0,
          reviewed INTEGER NOT NULL DEFAULT 0,
          sent_accounting INTEGER NOT NULL DEFAULT 0,
          tax_filed INTEGER NOT NULL DEFAULT 0,
          tax_period TEXT NOT NULL DEFAULT '',
          created_at TEXT NOT NULL,
          updated_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS history(
          id INTEGER PRIMARY KEY AUTOINCREMENT,
          bill_id INTEGER NOT NULL,
          action TEXT NOT NULL,
          detail TEXT NOT NULL DEFAULT '',
          created_at TEXT NOT NULL,
          FOREIGN KEY(bill_id) REFERENCES bills(id) ON DELETE CASCADE
        );
        CREATE INDEX IF NOT EXISTS idx_bills_date ON bills(bill_date);
        CREATE INDEX IF NOT EXISTS idx_bills_invoice ON bills(tax_invoice_no);
        """)
init_db()

def now(): return datetime.now().isoformat(timespec="seconds")

def record(c, bill_id, action, detail=""):
    c.execute("INSERT INTO history(bill_id,action,detail,created_at) VALUES(?,?,?,?)",
              (bill_id, action, detail, now()))

def parse_number(pattern, text):
    m = re.search(pattern, text, re.I | re.M)
    if not m: return 0.0
    try: return float(m.group(1).replace(",", ""))
    except ValueError: return 0.0

def extract_text(path: Path, mime: str) -> str:
    text = ""
    try:
        if path.suffix.lower() == ".pdf":
            reader = PdfReader(str(path))
            text = "\n".join(p.extract_text() or "" for p in reader.pages)
        elif path.suffix.lower() in {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp"}:
            try:
                from PIL import Image
                import pytesseract
                text = pytesseract.image_to_string(Image.open(path), lang="tha+eng")
            except Exception:
                text = ""
        elif path.suffix.lower() in {".txt", ".csv"}:
            text = path.read_text(encoding="utf-8", errors="ignore")
    except Exception:
        text = ""
    return text

def guess_fields(text):
    # Conservative extraction: only fill fields when recognizable labels are present.
    invoice = ""
    patterns = [
        r"(?:เลขที่ใบกำกับภาษี|เลขที่เอกสาร|Tax\s*Invoice\s*No\.?|Invoice\s*No\.?)\s*[:#]?\s*([A-Z0-9\-\/]+)",
        r"(?:เลขที่)\s*[:#]?\s*([A-Z0-9\-\/]{5,})"
    ]
    for p in patterns:
        m = re.search(p, text, re.I)
        if m: invoice = m.group(1); break
    date_value = ""
    m = re.search(r"(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})", text)
    if m:
        d, mo, y = map(int, m.groups())
        if y > 2400: y -= 543
        try: date_value = date(y, mo, d).isoformat()
        except ValueError: pass
    total = parse_number(r"(?:ยอดรวมทั้งสิ้น|จำนวนเงินรวม|รวมเงิน|Grand\s*Total|Total)\s*[: ]*([\d,]+\.\d{2})", text)
    vat = parse_number(r"(?:ภาษีมูลค่าเพิ่ม|VAT)\s*(?:7%?)?\s*[: ]*([\d,]+\.\d{2})", text)
    subtotal = parse_number(r"(?:มูลค่าก่อนภาษี|ยอดก่อนภาษี|Subtotal)\s*[: ]*([\d,]+\.\d{2})", text)
    if not subtotal and total and vat: subtotal = round(total-vat, 2)
    return {"tax_invoice_no": invoice, "bill_date": date_value, "total": total, "vat": vat, "subtotal": subtotal}

class BillUpdate(BaseModel):
    bill_date: Optional[str] = None
    vendor: Optional[str] = None
    tax_invoice_no: Optional[str] = None
    tax_id: Optional[str] = None
    branch: Optional[str] = None
    vehicle: Optional[str] = None
    liters: Optional[float] = None
    subtotal: Optional[float] = None
    vat: Optional[float] = None
    total: Optional[float] = None
    expense_category: Optional[str] = None
    notes: Optional[str] = None
    opened: Optional[bool] = None
    reviewed: Optional[bool] = None
    sent_accounting: Optional[bool] = None
    tax_filed: Optional[bool] = None
    tax_period: Optional[str] = None

@app.get("/", response_class=HTMLResponse)
def home():
    return (BASE / "static" / "index.html").read_text(encoding="utf-8")

@app.get("/api/health")
def health(): return {"status":"ok","database":str(DB.name)}

@app.get("/api/bills")
def list_bills(q: str = "", status: str = "all", month: str = ""):
    sql = "SELECT * FROM bills WHERE 1=1"
    args = []
    if q:
        sql += " AND (vendor LIKE ? OR tax_invoice_no LIKE ? OR vehicle LIKE ? OR original_name LIKE ?)"
        args += [f"%{q}%"]*4
    if month:
        sql += " AND substr(bill_date,1,7)=?"
        args.append(month)
    conditions = {
        "unopened":"opened=0", "unreviewed":"reviewed=0",
        "unsent":"sent_accounting=0", "unfiled":"tax_filed=0",
        "sent":"sent_accounting=1", "filed":"tax_filed=1"
    }
    if status in conditions: sql += " AND " + conditions[status]
    sql += " ORDER BY bill_date DESC, id DESC"
    with connect() as c:
        rows = [dict(r) for r in c.execute(sql,args).fetchall()]
    return rows

@app.get("/api/dashboard")
def dashboard(month: str = ""):
    where, args = (" WHERE substr(bill_date,1,7)=?", [month]) if month else ("", [])
    with connect() as c:
        r = c.execute(f"""SELECT COUNT(*) count, COALESCE(SUM(total),0) total,
          COALESCE(SUM(vat),0) vat, SUM(opened) opened, SUM(reviewed) reviewed,
          SUM(sent_accounting) sent, SUM(tax_filed) filed FROM bills{where}""",args).fetchone()
    d = dict(r)
    for k in ("opened","reviewed","sent","filed"): d[k] = d[k] or 0
    d["unopened"] = d["count"] - d["opened"]
    d["unsent"] = d["count"] - d["sent"]
    d["unfiled"] = d["count"] - d["filed"]
    return d

@app.post("/api/bills")
async def create_bill(file: UploadFile = File(...), vendor: str = Form(""),
                      bill_date: str = Form(""), tax_invoice_no: str = Form(""),
                      total: float = Form(0), notes: str = Form("")):
    suffix = Path(file.filename or "upload.bin").suffix.lower()
    allowed = {".pdf",".png",".jpg",".jpeg",".tif",".tiff",".bmp",".txt",".csv"}
    if suffix not in allowed:
        raise HTTPException(400, "รองรับ PDF, รูปภาพ, TXT และ CSV เท่านั้น")
    stored = f"{uuid.uuid4().hex}{suffix}"
    dest = UPLOADS / stored
    size = 0
    with dest.open("wb") as out:
        while chunk := await file.read(1024*1024):
            size += len(chunk)
            if size > 25*1024*1024:
                dest.unlink(missing_ok=True)
                raise HTTPException(413, "ไฟล์ต้องมีขนาดไม่เกิน 25 MB")
            out.write(chunk)
    ocr = extract_text(dest, file.content_type or "")
    guessed = guess_fields(ocr)
    bill_date = bill_date or guessed["bill_date"]
    tax_invoice_no = tax_invoice_no or guessed["tax_invoice_no"]
    total = total or guessed["total"]
    vat = guessed["vat"]
    subtotal = guessed["subtotal"]
    if not subtotal and total and vat: subtotal = round(total-vat,2)
    stamp = now()
    with connect() as c:
        cur = c.execute("""INSERT INTO bills(bill_date,vendor,tax_invoice_no,subtotal,vat,total,notes,
          original_name,stored_name,mime_type,ocr_text,created_at,updated_at)
          VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)""",
          (bill_date,vendor,tax_invoice_no,subtotal,vat,total,notes,file.filename or stored,
           stored,file.content_type or "",ocr,stamp,stamp))
        bid = cur.lastrowid
        record(c,bid,"นำเข้าบิล",file.filename or stored)
        if ocr: record(c,bid,"อ่านข้อความ OCR","อ่านข้อความจากไฟล์ต้นฉบับแล้ว โปรดตรวจสอบความถูกต้อง")
    return {"id":bid,"ocr_text":ocr,"suggested":guessed}

@app.patch("/api/bills/{bill_id}")
def update_bill(bill_id: int, data: BillUpdate):
    changes = data.model_dump(exclude_unset=True)
    if not changes: return {"ok":True}
    with connect() as c:
        row = c.execute("SELECT id FROM bills WHERE id=?",(bill_id,)).fetchone()
        if not row: raise HTTPException(404,"ไม่พบบิล")
        for key,val in changes.items():
            if isinstance(val,bool): val = int(val)
            c.execute(f"UPDATE bills SET {key}=?,updated_at=? WHERE id=?",(val,now(),bill_id))
            record(c,bill_id,"เปลี่ยน "+key,str(val))
    return {"ok":True}

@app.get("/api/bills/{bill_id}")
def get_bill(bill_id: int):
    with connect() as c:
        row = c.execute("SELECT * FROM bills WHERE id=?",(bill_id,)).fetchone()
        if not row: raise HTTPException(404,"ไม่พบบิล")
        record(c,bill_id,"เปิดดูบิล","ผู้ใช้เปิดดูรายละเอียด")
        hist = [dict(x) for x in c.execute("SELECT * FROM history WHERE bill_id=? ORDER BY id DESC",(bill_id,))]
    return {"bill":dict(row),"history":hist}

@app.delete("/api/bills/{bill_id}")
def delete_bill(bill_id: int):
    with connect() as c:
        row = c.execute("SELECT stored_name FROM bills WHERE id=?",(bill_id,)).fetchone()
        if not row: raise HTTPException(404,"ไม่พบบิล")
        c.execute("DELETE FROM bills WHERE id=?",(bill_id,))
    (UPLOADS / row["stored_name"]).unlink(missing_ok=True)
    return {"ok":True}

@app.get("/api/bills/{bill_id}/file")
def bill_file(bill_id: int):
    with connect() as c:
        row = c.execute("SELECT stored_name,original_name,mime_type FROM bills WHERE id=?",(bill_id,)).fetchone()
    if not row: raise HTTPException(404,"ไม่พบบิล")
    path = UPLOADS / row["stored_name"]
    if not path.exists(): raise HTTPException(404,"ไม่พบไฟล์ต้นฉบับ")
    return FileResponse(path,filename=row["original_name"],media_type=row["mime_type"] or "application/octet-stream")

@app.get("/api/export.xlsx")
def export_xlsx(month: str = ""):
    bills = list_bills(month=month)
    wb = Workbook(); ws = wb.active; ws.title = "รายการบิลน้ำมัน"
    headers = ["วันที่","ผู้ขาย/ปั๊มน้ำมัน","เลขที่ใบกำกับภาษี","เลขผู้เสียภาษี","สาขา","ทะเบียนรถ","ลิตร","ก่อน VAT","VAT","รวม","เปิดแล้ว","ตรวจแล้ว","ส่งบัญชีแล้ว","ยื่นภาษีแล้ว","รอบภาษี","หมายเหตุ"]
    ws.append(headers)
    for b in bills:
        ws.append([b["bill_date"],b["vendor"],b["tax_invoice_no"],b["tax_id"],b["branch"],b["vehicle"],b["liters"],b["subtotal"],b["vat"],b["total"],"แล้ว" if b["opened"] else "ยัง","แล้ว" if b["reviewed"] else "ยัง","แล้ว" if b["sent_accounting"] else "ยัง","แล้ว" if b["tax_filed"] else "ยัง",b["tax_period"],b["notes"]])
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = min(max(max(len(str(x.value or "")) for x in col)+2,12),32)
    bio = io.BytesIO(); wb.save(bio); bio.seek(0)
    name = f"oil-bills-{month or 'all'}.xlsx"
    return StreamingResponse(bio,media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition":f'attachment; filename="{name}"'})

@app.get("/api/backup")
def backup():
    return FileResponse(DB,filename="oilbill-backup.sqlite3",media_type="application/octet-stream")

@app.get("/api/history")
def history(limit: int = Query(200,ge=1,le=1000)):
    with connect() as c:
        return [dict(r) for r in c.execute("""SELECT h.*,b.tax_invoice_no,b.vendor FROM history h
          JOIN bills b ON b.id=h.bill_id ORDER BY h.id DESC LIMIT ?""",(limit,))]

@app.get("/manifest.webmanifest")
def manifest():
    return JSONResponse({"name":"OIL BILL MANAGEMENT PRO","short_name":"OIL BILL","start_url":"/",
      "display":"standalone","background_color":"#f5f7fb","theme_color":"#12243a",
      "icons":[{"src":"/static/icon.svg","sizes":"any","type":"image/svg+xml","purpose":"any maskable"}]})
