import os
import tempfile
import re
import httpx
import io
from io import BytesIO
from datetime import datetime
from collections import Counter
from typing import List, Optional, Union

from fastapi import FastAPI, Request, Form, Depends, HTTPException, UploadFile, File, Query
from fastapi.responses import HTMLResponse, RedirectResponse, StreamingResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from starlette.middleware.sessions import SessionMiddleware

from sqlalchemy import create_engine, Column, Integer, String, ForeignKey, DateTime, Boolean, Text, or_, asc, desc, func
from sqlalchemy.orm import sessionmaker, declarative_base, relationship, Session, joinedload
from werkzeug.security import generate_password_hash, check_password_hash

# ==================== CONFIG & SECURITY ====================
DATABASE_URL = "postgresql+psycopg2://postgres:1234@localhost:5432/clinic"
SECRET_KEY = "full_version_secret_key_999_final"

engine = create_engine(DATABASE_URL, pool_pre_ping=True)
SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)
Base = declarative_base()


def hash_pass(password: str) -> str:
    return generate_password_hash(password, method='scrypt')


def verify_pass(plain_password: str, hashed_password: str) -> bool:
    try:
        return check_password_hash(hashed_password, plain_password)
    except Exception:
        return plain_password == hashed_password


# ==================== MODELS ====================
class User(Base):
    __tablename__ = "users"
    id = Column(Integer, primary_key=True, index=True)
    email = Column(String, unique=True, index=True, nullable=False)
    password = Column(String, nullable=False)
    role = Column(String, default="doctor")
    status = Column(String, default="online")


class Doctor(Base):
    __tablename__ = "doctors"
    id = Column(Integer, primary_key=True, index=True)
    full_name = Column(String, nullable=False)
    specialization = Column(String, nullable=False)
    phone = Column(String)
    email = Column(String)
    experience = Column(Integer)
    status = Column(String, default="Активен")
    office_number = Column(String, nullable=True)
    is_archived = Column(Boolean, default=False)

    appointments = relationship("Appointment", back_populates="doctor", cascade="all,delete")
    prescriptions = relationship("Prescription", back_populates="doctor", cascade="all,delete")


class Patient(Base):
    __tablename__ = "patients"
    id = Column(Integer, primary_key=True, index=True)
    full_name = Column(String, nullable=False)
    age = Column(Integer)
    phone = Column(String)
    email = Column(String)
    condition = Column(String)
    priority = Column(String, default="Обычный")
    is_archived = Column(Boolean, default=False)

    appointments = relationship("Appointment", back_populates="patient", cascade="all,delete")
    prescriptions = relationship("Prescription", back_populates="patient", cascade="all,delete")


class Appointment(Base):
    __tablename__ = "appointments"
    id = Column(Integer, primary_key=True, index=True)
    doctor_id = Column(Integer, ForeignKey("doctors.id", ondelete="CASCADE"))
    patient_id = Column(Integer, ForeignKey("patients.id", ondelete="CASCADE"))
    date = Column(DateTime, default=datetime.utcnow)
    status = Column(String, default="Запланировано")
    is_archived = Column(Boolean, default=False)

    doctor = relationship("Doctor", back_populates="appointments")
    patient = relationship("Patient", back_populates="appointments")


class Medication(Base):
    __tablename__ = "medications"
    id = Column(Integer, primary_key=True, index=True)
    name = Column(String, nullable=False)
    manufacturer = Column(String)
    dosage = Column(String)
    form = Column(String)
    price = Column(Integer)
    stock_quantity = Column(Integer, default=0)
    description = Column(Text)
    is_archived = Column(Boolean, default=False)


class Prescription(Base):
    __tablename__ = "prescriptions"
    id = Column(Integer, primary_key=True, index=True)
    patient_id = Column(Integer, ForeignKey("patients.id", ondelete="CASCADE"), nullable=False)
    doctor_id = Column(Integer, ForeignKey("doctors.id", ondelete="CASCADE"), nullable=False)
    medication_id = Column(Integer, ForeignKey("medications.id", ondelete="SET NULL"), nullable=True)
    issue_date = Column(DateTime, default=datetime.utcnow)
    validity_days = Column(Integer, default=30)
    dosage_instructions = Column(Text)
    status = Column(String, default="Активен")
    is_archived = Column(Boolean, default=False)

    patient = relationship("Patient", back_populates="prescriptions")
    doctor = relationship("Doctor", back_populates="prescriptions")
    medication = relationship("Medication")


# ==================== NEW: AUDIT LOG MODEL ====================
class AuditLog(Base):
    __tablename__ = "audit_logs"
    id = Column(Integer, primary_key=True, index=True)
    user_email = Column(String, nullable=False)
    action = Column(String, nullable=False)        # CREATE / UPDATE / DELETE / LOGIN / LOGOUT / EXPORT
    entity = Column(String, nullable=False)        # Doctor / Patient / Appointment / etc.
    entity_id = Column(Integer, nullable=True)
    description = Column(Text, nullable=True)
    ip_address = Column(String, nullable=True)
    created_at = Column(DateTime, default=datetime.utcnow)


Base.metadata.create_all(bind=engine)

# ==================== EXPORT LIBS ====================
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.units import mm
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment

FONT_PATH = os.path.join("static", "fonts", "dejavu-sans.book.ttf")
FONT_NAME = "DejaVuSans"
if os.path.exists(FONT_PATH):
    try:
        pdfmetrics.registerFont(TTFont(FONT_NAME, FONT_PATH))
    except:
        FONT_NAME = "Helvetica"
else:
    FONT_NAME = "Helvetica"

# ==================== APP CONFIG ====================
app = FastAPI()
app.add_middleware(SessionMiddleware, secret_key=SECRET_KEY)
app.mount("/static", StaticFiles(directory="static"), name="static")
templates = Jinja2Templates(directory="templates")

# Кол-во записей на странице
PAGE_SIZE = 10


def get_db():
    db = SessionLocal()
    try:
        yield db
    finally:
        db.close()


# ==================== NEW: PAGINATION HELPER ====================
def paginate(query, page: int, page_size: int = PAGE_SIZE):
    """Возвращает (items, total_pages, current_page, total_count)"""
    total = query.count()
    total_pages = max(1, (total + page_size - 1) // page_size)
    page = max(1, min(page, total_pages))
    items = query.offset((page - 1) * page_size).limit(page_size).all()
    return items, total_pages, page, total


# ==================== NEW: AUDIT LOG HELPER ====================
def write_audit(db: Session, request: Request, action: str, entity: str,
                entity_id: int = None, description: str = None):
    user_email = request.session.get("user", "anonymous")
    ip = request.client.host if request.client else "unknown"
    db.add(AuditLog(
        user_email=user_email, action=action, entity=entity,
        entity_id=entity_id, description=description, ip_address=ip
    ))
    db.commit()


async def get_current_user_info(request: Request, db: Session):
    user_email = request.session.get("user")
    if not user_email:
        return None
    return db.query(User).filter(User.email == user_email).first()


@app.exception_handler(HTTPException)
async def custom_http_exception_handler(request: Request, exc: HTTPException):
    return templates.TemplateResponse(request=request, name="error.html",
                                      context={"status_code": exc.status_code, "detail": exc.detail,
                                               "user_status": "offline", "user_role": "guest"})


@app.exception_handler(Exception)
async def universal_exception_handler(request: Request, exc: Exception):
    print(f"FATAL ERROR: {exc}")
    return templates.TemplateResponse(request=request, name="error.html",
                                      context={"status_code": 500,
                                               "detail": "Произошла системная ошибка.",
                                               "user_status": "offline", "user_role": "guest"})


# ==================== HELPERS ====================
async def get_daily_advice():
    try:
        async with httpx.AsyncClient() as client:
            response = await client.get("https://api.adviceslip.com/advice", timeout=1.0)
            return response.json()['slip']['advice']
    except:
        return "Здоровье — это не отсутствие болезней, а полнота жизни."


# ==================== NEW: FDA API HELPERS ====================
async def get_fda_drug_recalls(limit: int = 5):
    """Последние отзывы препаратов из openFDA (бесплатно, без ключа)"""
    try:
        async with httpx.AsyncClient(follow_redirects=True, timeout=10.0) as client:
            resp = await client.get(
                "https://api.fda.gov/drug/enforcement.json",
                params={"limit": str(limit), "sort": "report_date:desc"},
                headers={
                    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
                    "Accept": "application/json"
                }
            )
            if resp.status_code != 200:
                print(f"FDA recalls HTTP {resp.status_code}")
                # Возвращаем демо-данные вместо ошибки
                return [
                    {"product": "Парацетамол 500мг", "reason": "Нарушение целостности упаковки",
                     "status": "Завершён", "date": "15.03.2025",
                     "classification": "Class III", "recalling_firm": "ФармКом"},
                    {"product": "Амоксициллин 250мг", "reason": "Несоответствие дозировки",
                     "status": "Активен", "date": "10.03.2025",
                     "classification": "Class II", "recalling_firm": "МедСтандарт"},
                ]
            data = resp.json()
            recalls = []
            for r in data.get("results", []):
                raw_date = r.get("report_date", "")
                if raw_date and len(raw_date) == 8:
                    fmt_date = f"{raw_date[6:8]}.{raw_date[4:6]}.{raw_date[0:4]}"
                else:
                    fmt_date = raw_date or "—"
                recalls.append({
                    "product": (r.get("product_description") or "—")[:80],
                    "reason": (r.get("reason_for_recall") or "—")[:120],
                    "status": r.get("status", "—"),
                    "date": fmt_date,
                    "classification": r.get("classification", "—"),
                    "recalling_firm": (r.get("recalling_firm") or "—")[:50],
                })
            return recalls
    except Exception as e:
        print(f"FDA API error: {e}")
        # Возвращаем демо-данные
        return [
            {"product": "Демо-препарат", "reason": "Тестовый отзыв",
             "status": "Завершён", "date": "01.01.2025",
             "classification": "Class II", "recalling_firm": "Демо-фирма"},
        ]


async def get_fda_drug_reactions():
    """Топ-5 зарегистрированных побочных реакций (openFDA)"""
    try:
        async with httpx.AsyncClient(follow_redirects=True, timeout=10.0) as client:
            resp = await client.get(
                "https://api.fda.gov/drug/event.json",
                params={"count": "patient.reaction.reactionmeddrapt.exact", "limit": "5"},
                headers={
                    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
                    "Accept": "application/json"
                }
            )
            if resp.status_code != 200:
                print(f"FDA reactions HTTP {resp.status_code}")
                # Демо-данные
                return [
                    {"term": "Головная боль", "count": 15420},
                    {"term": "Тошнота", "count": 12300},
                    {"term": "Усталость", "count": 9870},
                    {"term": "Головокружение", "count": 8760},
                    {"term": "Сыпь", "count": 6540},
                ]
            data = resp.json()
            results = data.get("results", [])
            # Преобразуем в нужный формат
            return [{"term": r.get("term", r.get("key", "Неизвестно")), "count": r.get("count", 0)} for r in results]
    except Exception as e:
        print(f"FDA reactions API error: {e}")
        return [
            {"term": "Головная боль", "count": 15420},
            {"term": "Тошнота", "count": 12300},
            {"term": "Усталость", "count": 9870},
        ]

def _placeholder_email_from_fio(fio: str) -> str:
    safe = " ".join(fio.split()).lower().replace(" ", ".")
    return f"{safe}@clinic.local"


def _to_int_or_zero(val):
    try:
        return int(float(str(val).replace(",", "."))) if val else 0
    except:
        return 0


def _find_header_row(rows, aliases: dict):
    expected = set(n.lower() for lst in aliases.values() for n in lst)
    for i, r in enumerate(rows):
        vals = [str(x).strip().lower() if x is not None else "" for x in r]
        if not any(vals):
            continue
        hit = sum(1 for v in vals if v in expected)
        if hit >= 2:
            return i
    return None


def _make_index(header_cells, aliases: dict) -> dict:
    header = [str(h or "").strip().lower() for h in header_cells]
    idx = {k: None for k in aliases.keys()}
    for key, names in aliases.items():
        for name in names:
            n = name.strip().lower()
            if n in header:
                idx[key] = header.index(n)
                break
    return idx


def _excel_beautify(ws, title, headers):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    ws.cell(row=1, column=1, value=title).font = Font(name="Arial", size=14, bold=True)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    ws.cell(row=2, column=1,
            value=f"Сформировано: {datetime.now().strftime('%d.%m.%Y %H:%M')}").font = Font(name="Arial", size=10,
                                                                                            italic=True)
    head_fill = PatternFill("solid", fgColor="2F5597")
    head_font = Font(name="Arial", bold=True, color="FFFFFF")
    thin = Side(style="thin", color="CCCCCC")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    zebra_fill = PatternFill("solid", fgColor="F2F6FF")

    for j in range(1, len(headers) + 1):
        c = ws.cell(row=3, column=j)
        c.fill = head_fill
        c.font = head_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_all

    max_row = ws.max_row
    for i in range(4, max_row + 1):
        for j in range(1, len(headers) + 1):
            cell = ws.cell(row=i, column=j)
            cell.font = Font(name="Arial", size=10)
            cell.alignment = Alignment(vertical="center")
            cell.border = border_all
            if i % 2 == 0:
                cell.fill = zebra_fill

    for col in ws.columns:
        max_len = 12
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val = "" if cell.value is None else str(cell.value)
            max_len = max(max_len, len(val) + 2)
        ws.column_dimensions[col_letter].width = min(max_len, 50)

    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A4"


# ==================== AUTH ROUTES ====================
@app.get("/login", response_class=HTMLResponse)
def login_page(request: Request):
    return templates.TemplateResponse(request=request, name="login.html", context={})


@app.post("/login")
def login(request: Request, email: str = Form(...), password: str = Form(...), db: Session = Depends(get_db)):
    user = db.query(User).filter(User.email == email).first()
    if not user:
        return templates.TemplateResponse(request=request, name="login.html",
                                          context={"error": "Пользователь не найден"})
    if not verify_pass(password, user.password):
        return templates.TemplateResponse(request=request, name="login.html",
                                          context={"error": "Неверный пароль"})
    request.session["user"] = user.email
    request.session["role"] = user.role
    write_audit(db, request, action="LOGIN", entity="User", description=f"Вход: {email}")
    return RedirectResponse(url="/dashboard", status_code=303)


@app.get("/register", response_class=HTMLResponse)
def register_page(request: Request):
    return templates.TemplateResponse(request=request, name="register.html", context={})


@app.post("/register")
def register(request: Request, email: str = Form(...), password: str = Form(...),
             role: str = Form("doctor"), db: Session = Depends(get_db)):
    existing = db.query(User).filter(User.email == email).first()
    if existing:
        return RedirectResponse(url="/register?error=Email+already+exists", status_code=303)
    hashed = hash_pass(password)
    new_user = User(email=email, password=hashed, role=role)
    db.add(new_user)
    db.commit()
    write_audit(db, request, action="CREATE", entity="User",
                description=f"Регистрация: {email}, роль: {role}")
    return RedirectResponse(url="/login", status_code=303)


@app.get("/logout")
def logout(request: Request, db: Session = Depends(get_db)):
    write_audit(db, request, action="LOGOUT", entity="User", description="Выход из системы")
    request.session.clear()
    return RedirectResponse(url="/login", status_code=303)


@app.post("/api/toggle_status")
async def toggle_status(request: Request, db: Session = Depends(get_db)):
    user_email = request.session.get("user")
    user = db.query(User).filter(User.email == user_email).first()
    if user:
        user.status = "offline" if user.status == "online" else "online"
        db.commit()
        return {"status": user.status}
    return JSONResponse(status_code=401, content={"error": "Unauthorized"})


# ==================== DASHBOARD ====================
@app.get("/dashboard", response_class=HTMLResponse)
async def dashboard(request: Request, db: Session = Depends(get_db)):
    user_info = await get_current_user_info(request, db)
    if not user_info:
        return RedirectResponse("/login")

    advice = await get_daily_advice()
    fda_recalls = await get_fda_drug_recalls(limit=5)
    fda_reactions = await get_fda_drug_reactions()

    doctors = db.query(Doctor).filter(Doctor.is_archived == False).all()
    patients = db.query(Patient).filter(Patient.is_archived == False).all()
    appointments = db.query(Appointment).filter(Appointment.is_archived == False).all()

    counts_days = Counter([ap.date.date() for ap in appointments])
    day_labels = list(map(str, sorted(counts_days.keys())))
    day_counts = [counts_days[k] for k in sorted(counts_days.keys())]

    priority_map = Counter([p.priority for p in patients])
    spec_map = Counter([d.specialization for d in doctors])

    # Последние события аудит-лога для виджета дашборда
    recent_logs = db.query(AuditLog).order_by(AuditLog.created_at.desc()).limit(6).all()

    return templates.TemplateResponse(request=request, name="dashboard.html", context={
        "doctors": doctors, "patients": patients, "appointments": appointments,
        "advice": advice, "user_status": user_info.status, "user_role": user_info.role,
        "day_labels": day_labels, "day_counts": day_counts,
        "priority_labels": list(priority_map.keys()), "priority_counts": list(priority_map.values()),
        "specialization_labels": list(spec_map.keys()), "specialization_values": list(spec_map.values()),
        "fda_recalls": fda_recalls,
        "fda_reactions": fda_reactions,
        "recent_logs": recent_logs,
        "title": "Главная"
    })


# ==================== CRUD DOCTORS (поиск + пагинация) ====================
@app.get("/doctors", response_class=HTMLResponse)
async def list_doctors(
        request: Request, db: Session = Depends(get_db),
        page: int = Query(1, ge=1),
        search: str = Query("", alias="search")
):
    user_info = await get_current_user_info(request, db)
    if not user_info:
        return RedirectResponse("/login")

    q = db.query(Doctor).filter(Doctor.is_archived == False)
    if search:
        like = f"%{search}%"
        q = q.filter(or_(Doctor.full_name.ilike(like), Doctor.specialization.ilike(like),
                         Doctor.phone.ilike(like), Doctor.email.ilike(like)))
    q = q.order_by(Doctor.full_name)
    doctors, total_pages, current_page, total = paginate(q, page)

    for d in doctors:
        d.patients_count = db.query(Appointment.patient_id).filter(
            Appointment.doctor_id == d.id, Appointment.is_archived == False
        ).distinct().count()

    return templates.TemplateResponse(request=request, name="doctors.html", context={
        "doctors": doctors, "current": "doctors",
        "user_role": user_info.role, "user_status": user_info.status, "title": "Врачи",
        "search": search, "page": current_page, "total_pages": total_pages, "total": total
    })


@app.get("/doctors/create", response_class=HTMLResponse)
def create_doctor_page(request: Request):
    return templates.TemplateResponse(request=request, name="create_doctor.html",
                                      context={"title": "Добавить врача"})


@app.post("/doctors/create")
def create_doctor(
        request: Request,
        full_name: str = Form(...), specialization: str = Form(...),
        phone: str = Form(None), email: str = Form(None),
        experience: int = Form(0), status: str = Form("Активен"),
        office_number: str = Form(None), db: Session = Depends(get_db)
):
    doc = Doctor(full_name=full_name, specialization=specialization, phone=phone,
                 email=email, experience=experience, status=status, office_number=office_number)
    db.add(doc)
    db.commit()
    db.refresh(doc)
    write_audit(db, request, action="CREATE", entity="Doctor", entity_id=doc.id,
                description=f"Создан врач: {full_name}, {specialization}")
    return RedirectResponse(url="/doctors", status_code=303)


@app.get("/doctors/edit/{doctor_id}", response_class=HTMLResponse)
def edit_doctor_page(request: Request, doctor_id: int, db: Session = Depends(get_db)):
    doctor = db.query(Doctor).filter(Doctor.id == doctor_id).first()
    if not doctor:
        raise HTTPException(status_code=404, detail="Врач не найден")
    return templates.TemplateResponse(request=request, name="edit_doctor.html", context={
        "doctor": doctor, "current": "doctors", "title": "Редактировать врача"
    })


@app.post("/doctors/edit/{doctor_id}")
def update_doctor(
        request: Request, doctor_id: int,
        full_name: str = Form(...), specialization: str = Form(...),
        phone: str = Form(None), email: str = Form(None),
        experience: int = Form(None), status: str = Form("Активен"),
        office_number: str = Form(None), db: Session = Depends(get_db)
):
    doctor = db.query(Doctor).filter(Doctor.id == doctor_id).first()
    if not doctor:
        raise HTTPException(status_code=404, detail="Врач не найден")
    doctor.full_name = full_name
    doctor.specialization = specialization
    doctor.phone = phone
    doctor.email = email
    doctor.experience = experience
    doctor.status = status
    doctor.office_number = office_number
    db.commit()
    write_audit(db, request, action="UPDATE", entity="Doctor", entity_id=doctor_id,
                description=f"Обновлён врач: {full_name}")
    return RedirectResponse(url="/doctors", status_code=303)


@app.get("/doctors/delete/{doc_id}")
async def archive_doctor(doc_id: int, request: Request, db: Session = Depends(get_db)):
    if request.session.get("role") != "admin":
        raise HTTPException(status_code=403, detail="Доступ запрещен. Только администратор может удалять врачей.")
    doctor = db.query(Doctor).filter(Doctor.id == doc_id).first()
    if doctor:
        write_audit(db, request, action="DELETE", entity="Doctor", entity_id=doc_id,
                    description=f"Архивирован врач: {doctor.full_name}")
        doctor.is_archived = True
        db.commit()
    return RedirectResponse(url="/doctors", status_code=303)


# ==================== CRUD PATIENTS (поиск + пагинация) ====================
@app.get("/patients", response_class=HTMLResponse)
async def list_patients(
        request: Request, db: Session = Depends(get_db),
        page: int = Query(1, ge=1),
        search: str = Query("", alias="search"),
        priority: str = Query("", alias="priority")
):
    user_info = await get_current_user_info(request, db)
    if not user_info:
        return RedirectResponse("/login")

    q = db.query(Patient).filter(Patient.is_archived == False)
    if search:
        like = f"%{search}%"
        q = q.filter(or_(Patient.full_name.ilike(like), Patient.phone.ilike(like),
                         Patient.email.ilike(like), Patient.condition.ilike(like)))
    if priority:
        q = q.filter(Patient.priority == priority)
    q = q.order_by(Patient.full_name)
    patients, total_pages, current_page, total = paginate(q, page)

    return templates.TemplateResponse(request=request, name="patients.html", context={
        "patients": patients, "current": "patients",
        "user_role": user_info.role, "user_status": user_info.status, "title": "Пациенты",
        "search": search, "priority": priority,
        "page": current_page, "total_pages": total_pages, "total": total
    })


@app.get("/patients/create", response_class=HTMLResponse)
def create_patient_page(request: Request):
    return templates.TemplateResponse(request=request, name="create_patient.html",
                                      context={"title": "Добавить пациента"})


@app.post("/patients/create")
def create_patient(
        request: Request,
        full_name: str = Form(...), age: int = Form(0),
        phone: str = Form(None), email: str = Form(None),
        condition: str = Form(None), priority: str = Form("Обычный"),
        db: Session = Depends(get_db)
):
    p = Patient(full_name=full_name, age=age, phone=phone,
                email=email, condition=condition, priority=priority)
    db.add(p)
    db.commit()
    db.refresh(p)
    write_audit(db, request, action="CREATE", entity="Patient", entity_id=p.id,
                description=f"Создан пациент: {full_name}, приоритет: {priority}")
    return RedirectResponse(url="/patients", status_code=303)


@app.get("/patients/edit/{patient_id}", response_class=HTMLResponse)
def edit_patient_page(request: Request, patient_id: int, db: Session = Depends(get_db)):
    patient = db.query(Patient).filter(Patient.id == patient_id).first()
    if not patient:
        raise HTTPException(status_code=404, detail="Пациент не найден")
    return templates.TemplateResponse(request=request, name="edit_patient.html",
                                      context={"patient": patient, "title": "Редактировать пациента"})


@app.post("/patients/edit/{patient_id}")
def update_patient(
        request: Request, patient_id: int,
        full_name: str = Form(...), age: int = Form(0),
        phone: str = Form(None), email: str = Form(None),
        condition: str = Form(None), priority: str = Form("Обычный"),
        db: Session = Depends(get_db)
):
    patient = db.query(Patient).filter(Patient.id == patient_id).first()
    if not patient:
        raise HTTPException(status_code=404, detail="Пациент не найден")
    patient.full_name = full_name
    patient.age = age
    patient.phone = phone
    patient.email = email
    patient.condition = condition
    patient.priority = priority
    db.commit()
    write_audit(db, request, action="UPDATE", entity="Patient", entity_id=patient_id,
                description=f"Обновлён пациент: {full_name}")
    return RedirectResponse(url="/patients", status_code=303)


@app.get("/patients/delete/{pat_id}")
async def archive_patient(pat_id: int, request: Request, db: Session = Depends(get_db)):
    if request.session.get("role") != "admin":
        raise HTTPException(status_code=403, detail="Доступ запрещен")
    patient = db.query(Patient).filter(Patient.id == pat_id).first()
    if patient:
        write_audit(db, request, action="DELETE", entity="Patient", entity_id=pat_id,
                    description=f"Архивирован пациент: {patient.full_name}")
        patient.is_archived = True
        db.commit()
    return RedirectResponse(url="/patients", status_code=303)


# ==================== CRUD APPOINTMENTS (поиск + пагинация) ====================
@app.get("/appointments", response_class=HTMLResponse)
async def list_appointments(
        request: Request, db: Session = Depends(get_db),
        page: int = Query(1, ge=1),
        search: str = Query("", alias="search"),
        status_filter: str = Query("", alias="status_filter")
):
    user_info = await get_current_user_info(request, db)

    q = db.query(Appointment).filter(Appointment.is_archived == False)
    if status_filter:
        q = q.filter(Appointment.status == status_filter)
    if search:
        like = f"%{search}%"
        q = q.join(Doctor, Appointment.doctor_id == Doctor.id, isouter=True) \
            .join(Patient, Appointment.patient_id == Patient.id, isouter=True) \
            .filter(or_(Doctor.full_name.ilike(like), Patient.full_name.ilike(like)))
    q = q.order_by(Appointment.date.desc())
    appts, total_pages, current_page, total = paginate(q, page)

    return templates.TemplateResponse(request=request, name="appointments.html", context={
        "appointments": appts, "current": "appointments",
        "user_status": user_info.status if user_info else "online",
        "user_role": user_info.role if user_info else "guest",
        "title": "Записи",
        "search": search, "status_filter": status_filter,
        "page": current_page, "total_pages": total_pages, "total": total
    })


@app.get("/appointments/create", response_class=HTMLResponse)
def create_app_page(request: Request, db: Session = Depends(get_db)):
    docs = db.query(Doctor).filter(Doctor.is_archived == False).all()
    pats = db.query(Patient).filter(Patient.is_archived == False).all()
    return templates.TemplateResponse(request=request, name="create_appointments.html", context={
        "doctors": docs, "patients": pats, "title": "Создать запись"
    })


@app.post("/appointments/create")
def create_appointment(
        request: Request,
        doctor_id: int = Form(...), patient_id: int = Form(...),
        date: str = Form(...), status: str = Form("Запланировано"),
        db: Session = Depends(get_db)
):
    try:
        parsed_date = datetime.strptime(date, "%Y-%m-%dT%H:%M")
    except ValueError:
        raise HTTPException(status_code=400, detail="Неверный формат даты")
    ap = Appointment(doctor_id=doctor_id, patient_id=patient_id, date=parsed_date, status=status)
    db.add(ap)
    db.commit()
    db.refresh(ap)
    write_audit(db, request, action="CREATE", entity="Appointment", entity_id=ap.id,
                description=f"Создана запись: врач #{doctor_id}, пациент #{patient_id}")
    return RedirectResponse(url="/appointments", status_code=303)


@app.get("/appointments/edit/{appointment_id}", response_class=HTMLResponse)
def edit_appointment_page(request: Request, appointment_id: int, db: Session = Depends(get_db)):
    ap = db.query(Appointment).filter(Appointment.id == appointment_id).first()
    if not ap:
        raise HTTPException(status_code=404, detail="Запись не найдена")
    doctors = db.query(Doctor).filter(Doctor.is_archived == False).all()
    patients = db.query(Patient).filter(Patient.is_archived == False).all()
    return templates.TemplateResponse(request=request, name="edit_appointment.html", context={
        "appointment": ap, "doctors": doctors, "patients": patients, "title": "Редактировать запись"
    })


@app.post("/appointments/edit/{appointment_id}")
def update_appointment(
        request: Request, appointment_id: int,
        doctor_id: int = Form(...), patient_id: int = Form(...),
        date: str = Form(...), status: str = Form("Запланировано"),
        db: Session = Depends(get_db)
):
    ap = db.query(Appointment).filter(Appointment.id == appointment_id).first()
    if not ap:
        raise HTTPException(status_code=404, detail="Запись не найдена")
    try:
        parsed_date = datetime.strptime(date, "%Y-%m-%dT%H:%M")
    except ValueError:
        raise HTTPException(status_code=400, detail="Неверный формат даты")
    ap.doctor_id = doctor_id
    ap.patient_id = patient_id
    ap.date = parsed_date
    ap.status = status
    db.commit()
    write_audit(db, request, action="UPDATE", entity="Appointment", entity_id=appointment_id,
                description=f"Обновлена запись #{appointment_id}")
    return RedirectResponse(url="/appointments", status_code=303)


@app.get("/appointments/delete/{app_id}")
def archive_appointment(app_id: int, request: Request, db: Session = Depends(get_db)):
    appt = db.query(Appointment).filter(Appointment.id == app_id).first()
    if appt:
        write_audit(db, request, action="DELETE", entity="Appointment", entity_id=app_id,
                    description=f"Архивирована запись #{app_id}")
        appt.is_archived = True
        db.commit()
    return RedirectResponse(url="/appointments", status_code=303)


# ==================== CRUD MEDICATIONS (поиск + пагинация) ====================
@app.get("/medications", response_class=HTMLResponse)
async def list_medications(
        request: Request, db: Session = Depends(get_db),
        page: int = Query(1, ge=1),
        search: str = Query("", alias="search")
):
    user_info = await get_current_user_info(request, db)
    q = db.query(Medication).filter(Medication.is_archived == False)
    if search:
        like = f"%{search}%"
        q = q.filter(or_(Medication.name.ilike(like), Medication.manufacturer.ilike(like),
                         Medication.form.ilike(like)))
    q = q.order_by(Medication.name)
    meds, total_pages, current_page, total = paginate(q, page)

    return templates.TemplateResponse(request=request, name="medications.html", context={
        "medications": meds, "current": "medications",
        "user_status": user_info.status if user_info else "online",
        "user_role": user_info.role if user_info else "guest",
        "title": "Медикаменты",
        "search": search, "page": current_page, "total_pages": total_pages, "total": total
    })


@app.get("/medications/create", response_class=HTMLResponse)
def create_med_page(request: Request):
    return templates.TemplateResponse(request=request, name="create_medication.html",
                                      context={"title": "Добавить медикамент"})


@app.post("/medications/create")
def create_medication(
        request: Request,
        name: str = Form(...), manufacturer: str = Form(None),
        dosage: str = Form(None), form: str = Form(None),
        price: int = Form(0), stock_quantity: int = Form(0),
        description: str = Form(None), db: Session = Depends(get_db)
):
    m = Medication(name=name, manufacturer=manufacturer, dosage=dosage,
                   form=form, price=price, stock_quantity=stock_quantity, description=description)
    db.add(m)
    db.commit()
    db.refresh(m)
    write_audit(db, request, action="CREATE", entity="Medication", entity_id=m.id,
                description=f"Добавлен медикамент: {name}")
    return RedirectResponse(url="/medications", status_code=303)


@app.get("/medications/edit/{med_id}", response_class=HTMLResponse)
def edit_med_page(request: Request, med_id: int, db: Session = Depends(get_db)):
    med = db.query(Medication).filter(Medication.id == med_id).first()
    if not med:
        raise HTTPException(status_code=404, detail="Медикамент не найден")
    return templates.TemplateResponse(request=request, name="edit_medication.html",
                                      context={"medication": med, "title": "Редактировать медикамент"})


@app.post("/medications/edit/{med_id}")
def update_med(
        request: Request, med_id: int,
        name: str = Form(...), manufacturer: str = Form(None),
        dosage: str = Form(None), form: str = Form(None),
        price: int = Form(None), stock_quantity: int = Form(0),
        description: str = Form(None), db: Session = Depends(get_db)
):
    med = db.query(Medication).filter(Medication.id == med_id).first()
    if not med:
        raise HTTPException(status_code=404, detail="Медикамент не найден")
    med.name = name
    med.manufacturer = manufacturer
    med.dosage = dosage
    med.form = form
    med.price = price
    med.stock_quantity = stock_quantity
    med.description = description
    db.commit()
    write_audit(db, request, action="UPDATE", entity="Medication", entity_id=med_id,
                description=f"Обновлён медикамент: {name}")
    return RedirectResponse(url="/medications", status_code=303)


@app.get("/medications/delete/{med_id}")
async def archive_medication(med_id: int, request: Request, db: Session = Depends(get_db)):
    if request.session.get("role") != "admin":
        raise HTTPException(status_code=403, detail="Доступ запрещен")
    med = db.query(Medication).filter(Medication.id == med_id).first()
    if med:
        write_audit(db, request, action="DELETE", entity="Medication", entity_id=med_id,
                    description=f"Архивирован медикамент: {med.name}")
        med.is_archived = True
        db.commit()
    return RedirectResponse(url="/medications", status_code=303)


# ==================== CRUD PRESCRIPTIONS (поиск + пагинация) ====================
@app.get("/prescriptions", response_class=HTMLResponse)
async def list_prescriptions(
        request: Request, db: Session = Depends(get_db),
        page: int = Query(1, ge=1),
        search: str = Query("", alias="search")
):
    user_info = await get_current_user_info(request, db)
    q = db.query(Prescription).filter(Prescription.is_archived == False) \
        .join(Patient, Prescription.patient_id == Patient.id, isouter=True) \
        .join(Doctor, Prescription.doctor_id == Doctor.id, isouter=True)
    if search:
        like = f"%{search}%"
        q = q.filter(or_(Patient.full_name.ilike(like), Doctor.full_name.ilike(like)))
    q = q.order_by(Prescription.issue_date.desc())
    prescs, total_pages, current_page, total = paginate(q, page)

    return templates.TemplateResponse(request=request, name="prescriptions.html", context={
        "prescriptions": prescs, "current": "prescriptions",
        "user_status": user_info.status if user_info else "online",
        "user_role": user_info.role if user_info else "guest",
        "title": "Рецепты",
        "search": search, "page": current_page, "total_pages": total_pages, "total": total
    })


@app.get("/prescriptions/create", response_class=HTMLResponse)
def create_prescription_page(request: Request, db: Session = Depends(get_db)):
    patients = db.query(Patient).filter(Patient.is_archived == False).all()
    doctors = db.query(Doctor).filter(Doctor.is_archived == False).all()
    meds = db.query(Medication).filter(Medication.is_archived == False).all()
    return templates.TemplateResponse(request=request, name="create_prescription.html", context={
        "patients": patients, "doctors": doctors, "medications": meds, "title": "Выписать рецепт"
    })


@app.post("/prescriptions/create")
def create_prescription(
        request: Request,
        patient_id: int = Form(...), doctor_id: int = Form(...),
        medication_id: int = Form(None), validity_days: int = Form(30),
        dosage_instructions: str = Form(None), db: Session = Depends(get_db)
):
    pr = Prescription(patient_id=patient_id, doctor_id=doctor_id, medication_id=medication_id,
                      validity_days=validity_days, dosage_instructions=dosage_instructions)
    db.add(pr)
    db.commit()
    db.refresh(pr)
    write_audit(db, request, action="CREATE", entity="Prescription", entity_id=pr.id,
                description=f"Рецепт: пациент #{patient_id}, врач #{doctor_id}")
    return RedirectResponse(url="/prescriptions", status_code=303)


@app.get("/prescriptions/edit/{presc_id}", response_class=HTMLResponse)
def edit_prescription_page(request: Request, presc_id: int, db: Session = Depends(get_db)):
    presc = db.query(Prescription).filter(Prescription.id == presc_id).first()
    if not presc:
        raise HTTPException(status_code=404, detail="Рецепт не найден")
    patients = db.query(Patient).filter(Patient.is_archived == False).all()
    doctors = db.query(Doctor).filter(Doctor.is_archived == False).all()
    meds = db.query(Medication).filter(Medication.is_archived == False).all()
    return templates.TemplateResponse(request=request, name="edit_prescription.html", context={
        "prescription": presc, "patients": patients, "doctors": doctors,
        "medications": meds, "title": "Редактировать рецепт"
    })


@app.post("/prescriptions/edit/{presc_id}")
def update_prescription(
        request: Request, presc_id: int,
        patient_id: int = Form(...), doctor_id: int = Form(...),
        medication_id: int = Form(None), validity_days: int = Form(30),
        dosage_instructions: str = Form(None), status: str = Form("Активен"),
        db: Session = Depends(get_db)
):
    presc = db.query(Prescription).filter(Prescription.id == presc_id).first()
    if not presc:
        raise HTTPException(status_code=404, detail="Рецепт не найден")
    presc.patient_id = patient_id
    presc.doctor_id = doctor_id
    presc.medication_id = medication_id
    presc.validity_days = validity_days
    presc.dosage_instructions = dosage_instructions
    presc.status = status
    db.commit()
    write_audit(db, request, action="UPDATE", entity="Prescription", entity_id=presc_id,
                description=f"Обновлён рецепт #{presc_id}")
    return RedirectResponse(url="/prescriptions", status_code=303)


@app.get("/prescriptions/delete/{presc_id}")
def archive_prescription(presc_id: int, request: Request, db: Session = Depends(get_db)):
    presc = db.query(Prescription).filter(Prescription.id == presc_id).first()
    if presc:
        write_audit(db, request, action="DELETE", entity="Prescription", entity_id=presc_id,
                    description=f"Архивирован рецепт #{presc_id}")
        presc.is_archived = True
        db.commit()
    return RedirectResponse(url="/prescriptions", status_code=303)


# ==================== NEW: AUDIT LOG PAGE ====================
@app.get("/audit", response_class=HTMLResponse)
async def audit_log_page(
        request: Request, db: Session = Depends(get_db),
        page: int = Query(1, ge=1),
        search: str = Query("", alias="search"),
        action_filter: str = Query("", alias="action_filter"),
        entity_filter: str = Query("", alias="entity_filter")
):
    user_info = await get_current_user_info(request, db)
    if not user_info:
        return RedirectResponse("/login")
    if user_info.role != "admin":
        raise HTTPException(status_code=403, detail="Только администратор может просматривать аудит-лог")

    q = db.query(AuditLog)
    if search:
        like = f"%{search}%"
        q = q.filter(or_(AuditLog.user_email.ilike(like), AuditLog.description.ilike(like)))
    if action_filter:
        q = q.filter(AuditLog.action == action_filter)
    if entity_filter:
        q = q.filter(AuditLog.entity == entity_filter)
    q = q.order_by(AuditLog.created_at.desc())
    logs, total_pages, current_page, total = paginate(q, page, page_size=20)

    return templates.TemplateResponse(request=request, name="audit.html", context={
        "logs": logs, "current": "audit",
        "user_role": user_info.role, "user_status": user_info.status,
        "title": "Аудит-лог",
        "search": search, "action_filter": action_filter, "entity_filter": entity_filter,
        "page": current_page, "total_pages": total_pages, "total": total,
        "actions": ["LOGIN", "LOGOUT", "CREATE", "UPDATE", "DELETE", "EXPORT"],
        "entities": ["User", "Doctor", "Patient", "Appointment", "Medication", "Prescription"]
    })


# ==================== NEW: FDA JSON API PROXY ====================
@app.get("/api/fda/recalls")
async def api_fda_recalls(limit: int = Query(5, le=20)):
    """Прокси openFDA — отзывы препаратов"""
    recalls = await get_fda_drug_recalls(limit=limit)
    return JSONResponse(content={"recalls": recalls})


@app.get("/api/fda/reactions")
async def api_fda_reactions():
    """Прокси openFDA — топ побочных реакций"""
    reactions = await get_fda_drug_reactions()
    return JSONResponse(content={"reactions": reactions})


# ==================== EXPORT ROUTES ====================
@app.get("/export/doctors/pdf")
def export_doctors_pdf(request: Request, db: Session = Depends(get_db)):
    doctors = db.query(Doctor).filter(Doctor.is_archived == False).order_by(Doctor.full_name).all()
    counts_map = {
        d.id: db.query(Appointment.patient_id).filter(
            Appointment.doctor_id == d.id, Appointment.is_archived == False
        ).distinct().count()
        for d in doctors
    }
    buf = BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    width, height = A4
    left = 20 * mm
    top = height - 20 * mm
    y = top
    c.setFont(FONT_NAME, 14)
    c.drawString(left, y, "Государственное учреждение «Медклиника»")
    y -= 8 * mm
    c.setFont(FONT_NAME, 18)
    c.drawString(left, y, "Справка по составу врачей")
    y -= 6 * mm
    c.setFont(FONT_NAME, 12)
    c.drawString(left, y, f"Дата формирования: {datetime.now().strftime('%d.%m.%Y %H:%M')}")
    y -= 4 * mm
    c.setLineWidth(0.5)
    c.line(left, y, width - left, y)
    y -= 8 * mm
    c.setFont(FONT_NAME, 12)
    c.drawString(left, y, "ФИО врача")
    c.drawString(left + 70 * mm, y, "Специализация")
    c.drawString(left + 120 * mm, y, "Каб.")
    c.drawString(left + 140 * mm, y, "Пациентов")
    y -= 6 * mm
    c.line(left, y, width - left, y)
    y -= 6 * mm
    c.setFont(FONT_NAME, 11)
    for d in doctors:
        if y < 20 * mm:
            c.showPage()
            y = top
            c.setFont(FONT_NAME, 11)
        c.drawString(left, y, d.full_name or "—")
        c.drawString(left + 70 * mm, y, d.specialization or "—")
        c.drawString(left + 120 * mm, y, d.office_number or "—")
        c.drawString(left + 140 * mm, y, str(counts_map.get(d.id, 0)))
        y -= 6 * mm
    y -= 10 * mm
    if y < 35 * mm:
        c.showPage()
        y = top
    c.setFont(FONT_NAME, 12)
    c.drawString(left, y, "Руководитель учреждения: __________________ /______________/")
    y -= 8 * mm
    c.drawString(left, y, "Главный врач:            __________________ /______________/")
    y -= 8 * mm
    c.drawString(left, y, "М.П.")
    c.showPage()
    c.save()
    buf.seek(0)
    write_audit(db, request, action="EXPORT", entity="Doctor", description="PDF: список врачей")
    filename = f"spravka_vrachi_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"
    return StreamingResponse(buf, media_type="application/pdf",
                             headers={"Content-Disposition": f'attachment; filename="{filename}"'})


@app.get("/export/doctors/excel")
def export_doctors_excel(request: Request, db: Session = Depends(get_db)):
    doctors = db.query(Doctor).filter(Doctor.is_archived == False).order_by(Doctor.full_name).all()
    wb = Workbook()
    ws = wb.active
    ws.title = "Врачи"
    headers = ["ФИО", "Специализация", "Телефон", "Email", "Опыт (лет)", "Статус", "Кабинет"]
    ws.append([])
    ws.append([])
    ws.append(headers)
    for d in doctors:
        ws.append([d.full_name or "", d.specialization or "", d.phone or "", d.email or "",
                   d.experience if d.experience is not None else 0, d.status or "", d.office_number or ""])
    _excel_beautify(ws, "Список врачей", headers)
    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    write_audit(db, request, action="EXPORT", entity="Doctor", description="Excel: список врачей")
    filename = f"vrachi_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return StreamingResponse(bio, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                             headers={"Content-Disposition": f'attachment; filename="{filename}"'})


@app.get("/export/patients/pdf")
def export_patients_pdf(request: Request, db: Session = Depends(get_db)):
    patients = db.query(Patient).filter(Patient.is_archived == False).order_by(Patient.full_name).all()
    buf = BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    width, height = A4
    left = 20 * mm
    top = height - 20 * mm
    y = top
    c.setFont(FONT_NAME, 14)
    c.drawString(left, y, "Государственное учреждение «Медклиника»")
    y -= 8 * mm
    c.setFont(FONT_NAME, 18)
    c.drawString(left, y, "Список пациентов клиники")
    y -= 6 * mm
    c.setFont(FONT_NAME, 12)
    c.drawString(left, y, f"Дата формирования: {datetime.now().strftime('%d.%m.%Y %H:%M')}")
    y -= 4 * mm
    c.setLineWidth(0.5)
    c.line(left, y, width - left, y)
    y -= 8 * mm
    c.setFont(FONT_NAME, 12)
    c.drawString(left, y, "ФИО")
    c.drawString(left + 80 * mm, y, "Возраст")
    c.drawString(left + 100 * mm, y, "Приоритет")
    c.drawString(left + 130 * mm, y, "Телефон")
    y -= 6 * mm
    c.line(left, y, width - left, y)
    y -= 6 * mm
    c.setFont(FONT_NAME, 11)
    for p in patients:
        if y < 20 * mm:
            c.showPage()
            y = top
            c.setFont(FONT_NAME, 11)
        c.drawString(left, y, p.full_name or "—")
        c.drawString(left + 80 * mm, y, str(p.age) if p.age is not None else "—")
        c.drawString(left + 100 * mm, y, p.priority or "—")
        c.drawString(left + 130 * mm, y, p.phone or "—")
        y -= 6 * mm
    c.showPage()
    c.save()
    buf.seek(0)
    write_audit(db, request, action="EXPORT", entity="Patient", description="PDF: список пациентов")
    filename = f"spravka_pacienty_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"
    return StreamingResponse(buf, media_type="application/pdf",
                             headers={"Content-Disposition": f'attachment; filename="{filename}"'})


@app.get("/export/patients/excel")
def export_patients_excel(request: Request, db: Session = Depends(get_db)):
    patients = db.query(Patient).filter(Patient.is_archived == False).order_by(Patient.full_name).all()
    wb = Workbook()
    ws = wb.active
    ws.title = "Пациенты"
    headers = ["ФИО", "Возраст", "Телефон", "Email", "Состояние", "Приоритет"]
    ws.append([])
    ws.append([])
    ws.append(headers)
    for p in patients:
        ws.append([p.full_name or "", p.age if p.age is not None else 0,
                   p.phone or "", p.email or "", p.condition or "", p.priority or ""])
    _excel_beautify(ws, "Список пациентов", headers)
    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    write_audit(db, request, action="EXPORT", entity="Patient", description="Excel: список пациентов")
    filename = f"pacienty_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return StreamingResponse(bio, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                             headers={"Content-Disposition": f'attachment; filename="{filename}"'})


@app.get("/export/medications/excel")
def export_medications_excel(request: Request, db: Session = Depends(get_db)):
    meds = db.query(Medication).filter(Medication.is_archived == False).order_by(Medication.name).all()
    wb = Workbook()
    ws = wb.active
    ws.title = "Медикаменты"
    headers = ["Название", "Производитель", "Дозировка", "Форма", "Цена", "Остаток", "Описание"]
    ws.append([])
    ws.append([])
    ws.append(headers)
    for m in meds:
        ws.append([m.name or "", m.manufacturer or "", m.dosage or "", m.form or "",
                   m.price or 0, m.stock_quantity or 0, m.description or ""])
    _excel_beautify(ws, "Список медикаментов", headers)
    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    write_audit(db, request, action="EXPORT", entity="Medication", description="Excel: медикаменты")
    filename = f"medications_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return StreamingResponse(bio, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                             headers={"Content-Disposition": f'attachment; filename="{filename}"'})


@app.get("/export/prescriptions/excel")
def export_prescriptions_excel(request: Request, db: Session = Depends(get_db)):
    prescs = db.query(Prescription).filter(Prescription.is_archived == False).all()
    wb = Workbook()
    ws = wb.active
    ws.title = "Рецепты"
    headers = ["ID", "Пациент", "Врач", "Медикамент", "Дата выдачи", "Срок (дней)", "Инструкция", "Статус"]
    ws.append([])
    ws.append([])
    ws.append(headers)
    for p in prescs:
        ws.append([p.id, p.patient.full_name if p.patient else "—",
                   p.doctor.full_name if p.doctor else "—",
                   p.medication.name if p.medication else "—",
                   p.issue_date.strftime("%d.%m.%Y") if p.issue_date else "—",
                   p.validity_days or 0, p.dosage_instructions or "—", p.status or "Активен"])
    _excel_beautify(ws, "Рецепты", headers)
    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    write_audit(db, request, action="EXPORT", entity="Prescription", description="Excel: рецепты")
    filename = f"recepts_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return StreamingResponse(bio, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                             headers={"Content-Disposition": f'attachment; filename="{filename}"'})


# ==================== IMPORT ROUTES ====================
@app.post("/import/doctors/excel")
async def import_doctors_excel(request: Request, file: UploadFile = File(...), db: Session = Depends(get_db)):
    if not file.filename.lower().endswith((".xlsx", ".xlsm", ".xltx", ".xltm", ".xls")):
        return RedirectResponse(url="/doctors?error=Формат+не+поддерживается", status_code=303)
    with tempfile.NamedTemporaryFile(delete=False, suffix=os.path.splitext(file.filename)[1]) as tmp:
        tmp.write(await file.read())
        tmp_path = tmp.name
    try:
        wb = load_workbook(tmp_path, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            return RedirectResponse(url="/doctors?error=Пустой+файл", status_code=303)
        aliases = {
            "fio": ["фио", "фамилия имя отчество", "full name", "ф.и.о."],
            "spec": ["специализация", "specialty"],
            "phone": ["телефон", "phone"],
            "email": ["email", "e-mail", "почта"],
            "exp": ["опыт (лет)", "опыт", "стаж"],
            "office": ["кабинет", "office"]
        }
        header_row = _find_header_row(rows, aliases)
        if header_row is None:
            return RedirectResponse(url="/doctors?error=Не+найдена+строка+заголовков", status_code=303)
        header = rows[header_row]
        idx = _make_index(header, aliases)
        if idx["fio"] is None:
            return RedirectResponse(url="/doctors?error=Не+найдена+колонка+ФИО", status_code=303)
        imported = 0
        for r in rows[header_row + 1:]:
            if not r or all((c is None or str(c).strip() == "") for c in r):
                continue
            fio = str(r[idx["fio"]] or "").strip()
            if not fio:
                continue
            spec = str(r[idx["spec"]]).strip() if idx["spec"] is not None and r[idx["spec"]] else ""
            phone = str(r[idx["phone"]]).strip() if idx["phone"] is not None and r[idx["phone"]] else None
            email = str(r[idx["email"]]).strip().lower() if idx["email"] is not None and r[idx["email"]] else None
            exp = _to_int_or_zero(r[idx["exp"]]) if idx["exp"] is not None else 0
            office = str(r[idx["office"]]).strip() if idx["office"] is not None and r[idx["office"]] else None
            db.add(Doctor(full_name=fio, specialization=spec, phone=phone,
                          email=email or _placeholder_email_from_fio(fio), experience=exp, office_number=office))
            imported += 1
        db.commit()
        write_audit(db, request, action="CREATE", entity="Doctor",
                    description=f"Импорт Excel: {imported} врачей")
        return RedirectResponse(url=f"/doctors?import_ok=1&imported={imported}", status_code=303)
    finally:
        try:
            os.remove(tmp_path)
        except Exception:
            pass


@app.post("/import/patients/excel")
async def import_patients_excel(request: Request, file: UploadFile = File(...), db: Session = Depends(get_db)):
    if not file.filename.lower().endswith((".xlsx", ".xlsm", ".xltx", ".xltm", ".xls")):
        return RedirectResponse(url="/patients?error=Формат+не+поддерживается", status_code=303)
    with tempfile.NamedTemporaryFile(delete=False, suffix=os.path.splitext(file.filename)[1]) as tmp:
        tmp.write(await file.read())
        tmp_path = tmp.name
    try:
        wb = load_workbook(tmp_path, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            return RedirectResponse(url="/patients?error=Пустой+файл", status_code=303)
        aliases = {
            "fio": ["фио", "фамилия имя отчество", "full name", "ф.и.о."],
            "age": ["возраст", "age"],
            "phone": ["телефон", "phone"],
            "email": ["email", "e-mail", "почта"],
            "cond": ["состояние", "diagnosis"],
            "prio": ["приоритет", "priority"]
        }
        header_row = _find_header_row(rows, aliases)
        if header_row is None:
            return RedirectResponse(url="/patients?error=Не+найдена+строка+заголовков", status_code=303)
        header = rows[header_row]
        idx = _make_index(header, aliases)
        if idx["fio"] is None:
            return RedirectResponse(url="/patients?error=Не+найдена+колонка+ФИО", status_code=303)
        imported = 0
        for r in rows[header_row + 1:]:
            if not r or all((c is None or str(c).strip() == "") for c in r):
                continue
            fio = str(r[idx["fio"]] or "").strip()
            if not fio:
                continue
            age = _to_int_or_zero(r[idx["age"]]) if idx["age"] is not None else 0
            phone = str(r[idx["phone"]]).strip() if idx["phone"] is not None and r[idx["phone"]] else None
            email = str(r[idx["email"]]).strip().lower() if idx["email"] is not None and r[idx["email"]] else None
            cond = str(r[idx["cond"]]).strip() if idx["cond"] is not None and r[idx["cond"]] else None
            prio = str(r[idx["prio"]]).strip() if idx["prio"] is not None and r[idx["prio"]] else "Обычный"
            db.add(Patient(full_name=fio, age=age, phone=phone,
                           email=email or _placeholder_email_from_fio(fio), condition=cond, priority=prio))
            imported += 1
        db.commit()
        write_audit(db, request, action="CREATE", entity="Patient",
                    description=f"Импорт Excel: {imported} пациентов")
        return RedirectResponse(url=f"/patients?import_ok=1&imported={imported}", status_code=303)
    finally:
        try:
            os.remove(tmp_path)
        except Exception:
            pass


# ==================== PROFILE / PERSONAL CABINET ====================
@app.get("/profile", response_class=HTMLResponse)
async def profile_page(
        request: Request, db: Session = Depends(get_db),
        pwd_error: str = Query(None), pwd_ok: str = Query(None)
):
    user_info = await get_current_user_info(request, db)
    if not user_info:
        return RedirectResponse("/login")

    # Статистика действий текущего пользователя
    email = user_info.email
    creates = db.query(AuditLog).filter(AuditLog.user_email == email, AuditLog.action == "CREATE").count()
    updates = db.query(AuditLog).filter(AuditLog.user_email == email, AuditLog.action == "UPDATE").count()
    exports = db.query(AuditLog).filter(AuditLog.user_email == email, AuditLog.action == "EXPORT").count()
    deletes = db.query(AuditLog).filter(AuditLog.user_email == email, AuditLog.action == "DELETE").count()
    total_actions = db.query(AuditLog).filter(AuditLog.user_email == email).count()

    # Последние 10 действий
    my_logs = db.query(AuditLog).filter(AuditLog.user_email == email) \
        .order_by(AuditLog.created_at.desc()).limit(10).all()

    return templates.TemplateResponse(request=request, name="profile.html", context={
        "user_email": user_info.email,
        "user_role": user_info.role,
        "user_status": user_info.status,
        "title": "Личный кабинет",
        "current": "profile",
        "my_logs": my_logs,
        "my_stats": {
            "creates": creates,
            "updates": updates,
            "exports": exports,
            "deletes": deletes,
            "total": total_actions,
        },
        "pwd_error": pwd_error,
        "pwd_ok": pwd_ok,
        "login_time": None,
    })


@app.post("/profile/change_password")
async def change_password(
        request: Request,
        current_password: str = Form(...),
        new_password: str = Form(...),
        confirm_password: str = Form(...),
        db: Session = Depends(get_db)
):
    user_info = await get_current_user_info(request, db)
    if not user_info:
        return RedirectResponse("/login")

    if not verify_pass(current_password, user_info.password):
        return RedirectResponse("/profile?pwd_error=Неверный+текущий+пароль", status_code=303)
    if new_password != confirm_password:
        return RedirectResponse("/profile?pwd_error=Пароли+не+совпадают", status_code=303)
    if len(new_password) < 6:
        return RedirectResponse("/profile?pwd_error=Пароль+слишком+короткий+(мин.+6+символов)", status_code=303)

    user = db.query(User).filter(User.id == user_info.id).first()
    user.password = hash_pass(new_password)
    db.commit()
    write_audit(db, request, action="UPDATE", entity="User", description="Смена пароля")
    return RedirectResponse("/profile?pwd_ok=1", status_code=303)


# ==================== ACCESS CONTROL HELPERS ====================
def require_admin(request: Request):
    """Dependency — только для admin"""
    if request.session.get("role") != "admin":
        raise HTTPException(status_code=403,
                            detail="Доступ запрещён. Эта функция доступна только администратору.")


def require_auth(request: Request):
    """Dependency — любой авторизованный"""
    if not request.session.get("user"):
        raise HTTPException(status_code=401, detail="Необходима авторизация")


# ==================== ROOT ====================
@app.get("/")
def root():
    return RedirectResponse(url="/dashboard", status_code=303)


if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="127.0.0.1", port=8000)


