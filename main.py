import os
import math
import csv
import io
import glob
import json
import re
import subprocess
import urllib.request
import pandas as pd
from datetime import datetime, timedelta, date
from typing import Optional
from fastapi import FastAPI, Depends, HTTPException, Query, Request, Response, status, UploadFile, File
from fastapi.responses import HTMLResponse, StreamingResponse, FileResponse
from fastapi.staticfiles import StaticFiles
from fastapi.middleware.cors import CORSMiddleware
from fastapi.security import HTTPBearer, HTTPAuthorizationCredentials
from pydantic import BaseModel, Field
from sqlalchemy import create_engine, Column, BigInteger, Text, Boolean, Float, Date, func, or_, and_, text
from sqlalchemy.orm import declarative_base, sessionmaker, Session
from passlib.context import CryptContext
import jwt
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# استيرادات توليد ملفات PDF باللغة العربية
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
import arabic_reshaper
from bidi.algorithm import get_display

_BASE_DIR_INIT = os.path.dirname(os.path.abspath(__file__))
_FONTS_DIR = os.path.join(_BASE_DIR_INIT, "static", "fonts")
os.makedirs(_FONTS_DIR, exist_ok=True)

_BUNDLED_ARABIC_FONT = os.path.join(_FONTS_DIR, "NotoSansArabic-Regular.ttf")
if not os.path.exists(_BUNDLED_ARABIC_FONT):
    _font_urls = [
        "https://github.com/google/fonts/raw/main/ofl/notosansarabic/NotoSansArabic%5Bwdth%2Cwght%5D.ttf",
        "https://github.com/google/fonts/raw/main/ofl/amiri/Amiri-Regular.ttf",
    ]
    for _u in _font_urls:
        try:
            urllib.request.urlretrieve(_u, _BUNDLED_ARABIC_FONT)
            if os.path.exists(_BUNDLED_ARABIC_FONT) and os.path.getsize(_BUNDLED_ARABIC_FONT) > 10000:
                break
        except Exception:
            pass

# --- تسجيل خط عربي لمنع ظاهرة المربعات السوداء (متوافق مع Windows والسحابة والمشروع) ---
ARABIC_FONT_NAME = 'Helvetica'
candidate_fonts = [
    _BUNDLED_ARABIC_FONT,
    os.path.join(_BASE_DIR_INIT, "static", "fonts", "Amiri-Regular.ttf"),
    os.path.join(_BASE_DIR_INIT, "static", "fonts", "Cairo-Regular.ttf"),
    os.path.join(_BASE_DIR_INIT, "static", "fonts", "NotoNaskhArabic-Regular.ttf"),
    os.path.join(_BASE_DIR_INIT, "Amiri-Regular.ttf"),
    os.path.join(_BASE_DIR_INIT, "Cairo-Regular.ttf"),
    os.path.join(_BASE_DIR_INIT, "NotoNaskhArabic-Regular.ttf"),
    r"C:\Windows\Fonts\arial.ttf",
    r"C:\Windows\Fonts\tahoma.ttf",
    r"C:\Windows\Fonts\tradbdo.ttf",
    "/usr/share/fonts/truetype/noto/NotoNaskhArabic-Regular.ttf",
    "/usr/share/fonts/truetype/noto/NotoSansArabic-Regular.ttf",
    "/usr/share/fonts/truetype/fonts-arabeyes/ae_AlMohanad.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
]
for font_path in candidate_fonts:
    if os.path.exists(font_path):
        try:
            pdfmetrics.registerFont(TTFont('ArabicFont', font_path))
            ARABIC_FONT_NAME = 'ArabicFont'
            break
        except Exception:
            pass

_ARABIC_CHAR_RE = re.compile(r'[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]')

def ar_text(text):
    if text is None:
        return "-"
    s = str(text).strip()
    if not s or s.lower() in ("none", "nan", "null"):
        return "-"
    if not _ARABIC_CHAR_RE.search(s):
        return s
    try:
        reshaped_text = arabic_reshaper.reshape(s)
        return get_display(reshaped_text)
    except Exception:
        return s

def normalize_search_text(val: Optional[str]) -> str:
    if not val:
        return ""
    s = str(val).strip()
    arabic_digits = "٠١٢٣٤٥٦٧٨٩"
    persian_digits = "۰۱۲۳۴۵۶۷۸۹"
    for i, ch in enumerate(arabic_digits):
        s = s.replace(ch, str(i))
    for i, ch in enumerate(persian_digits):
        s = s.replace(ch, str(i))
    s = re.sub(r"[إأآا]", "ا", s)
    s = re.sub(r"ى", "ي", s)
    s = re.sub(r"ة", "ه", s)
    s = re.sub(r"[\u064B-\u065F\u0670]", "", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s

def parse_optional_date(val: Optional[str]) -> Optional[date]:
    if not val or not str(val).strip():
        return None
    try:
        return date.fromisoformat(str(val).strip()[:10])
    except Exception:
        return None

def parse_optional_year(val) -> Optional[int]:
    if val is None:
        return None
    s = normalize_search_text(str(val)).strip()
    if not s or not s.isdigit():
        return None
    try:
        return int(s)
    except Exception:
        return None

def parse_optional_float(val) -> Optional[float]:
    if val is None or val == "":
        return None
    if isinstance(val, (int, float)):
        if isinstance(val, float) and (math.isnan(val) or math.isinf(val)):
            return None
        return float(val)
    s = normalize_search_text(str(val)).strip()
    if not s or s.lower() in ("nan", "none", "null"):
        return None
    try:
        fval = float(s)
        if math.isnan(fval) or math.isinf(fval):
            return None
        return fval
    except Exception:
        return None

def parse_optional_int(val) -> Optional[int]:
    if val is None or val == "":
        return None
    if isinstance(val, bool):
        return None
    if isinstance(val, int):
        return val
    if isinstance(val, float):
        if math.isnan(val) or math.isinf(val):
            return None
        return int(val)
    s = normalize_search_text(str(val)).strip()
    if not s or s.lower() in ("nan", "none", "null"):
        return None
    try:
        return int(float(s))
    except Exception:
        return None

def format_clean_id(val):
    if val is None or val == "":
        return ""
    if isinstance(val, (float, int)):
        if isinstance(val, float) and (math.isnan(val) or math.isinf(val)):
            return ""
        if isinstance(val, float) and val.is_integer():
            return str(int(val))
        return str(val).strip()
    s = str(val).strip()
    if s.lower() in ("nan", "none", "null"):
        return ""
    if s.endswith(".0"):
        s = s[:-2]
    return s

def clean_num_str(val):
    if val is None:
        return ""
    if isinstance(val, str):
        s = val.strip()
        if not s or s.lower() in ("nan", "none", "null"):
            return ""
        try:
            fval = float(s)
            if math.isnan(fval) or math.isinf(fval):
                return ""
            if fval.is_integer() and "e" not in s.lower():
                return str(int(fval))
            return s[:-2] if s.endswith(".0") else s
        except Exception:
            return s
    try:
        fval = float(val)
        if math.isnan(fval) or math.isinf(fval):
            return ""
        if fval.is_integer():
            return str(int(fval))
        return str(val)
    except Exception:
        return str(val)

# --- إعدادات الأمان والتشفير العالمي ---
SECRET_KEY = os.getenv("JWT_SECRET_KEY", "SUPER_SECURE_ENTERPRISE_KEY_2026_987654321_ROO7")
ALGORITHM = "HS256"
ACCESS_TOKEN_EXPIRE_MINUTES = 480

pwd_context = CryptContext(schemes=["pbkdf2_sha256"], deprecated="auto")
security = HTTPBearer()

def verify_password(plain_password, hashed_password):
    return pwd_context.verify(plain_password, hashed_password)

def get_password_hash(password):
    return pwd_context.hash(password)

def create_access_token(data: dict, expires_delta: Optional[timedelta] = None):
    to_encode = data.copy()
    expire = datetime.utcnow() + (expires_delta or timedelta(minutes=15))
    to_encode.update({"exp": expire})
    return jwt.encode(to_encode, SECRET_KEY, algorithm=ALGORITHM)

def decode_access_token(token: str):
    try:
        payload = jwt.decode(token, SECRET_KEY, algorithms=[ALGORITHM])
        return payload
    except jwt.ExpiredSignatureError:
        raise HTTPException(status_code=status.HTTP_401_UNAUTHORIZED, detail="انتهت صلاحية الجلسة الأمنية، يرجى إعادة تسجيل الدخول")
    except jwt.PyJWTError:
        raise HTTPException(status_code=status.HTTP_401_UNAUTHORIZED, detail="رمز المصادقة غير صالح")

# --- اتصال قاعدة البيانات PostgreSQL ---
POSTGRES_USER = os.getenv("DB_USER", "postgres")
POSTGRES_PASSWORD = os.getenv("DB_PASSWORD", "roo71900")
POSTGRES_HOST = os.getenv("DB_HOST", "localhost")
POSTGRES_PORT = os.getenv("DB_PORT", "5432")
POSTGRES_DB = os.getenv("DB_NAME", "violations_db")

RAW_DATABASE_URL = (os.getenv("DATABASE_URL") or "").strip()
if RAW_DATABASE_URL:
    if RAW_DATABASE_URL.startswith("postgres://"):
        SQLALCHEMY_DATABASE_URL = RAW_DATABASE_URL.replace("postgres://", "postgresql+psycopg2://", 1)
    elif RAW_DATABASE_URL.startswith("postgresql://") and "+psycopg2" not in RAW_DATABASE_URL:
        SQLALCHEMY_DATABASE_URL = RAW_DATABASE_URL.replace("postgresql://", "postgresql+psycopg2://", 1)
    else:
        SQLALCHEMY_DATABASE_URL = RAW_DATABASE_URL
else:
    SQLALCHEMY_DATABASE_URL = f"postgresql+psycopg2://{POSTGRES_USER}:{POSTGRES_PASSWORD}@{POSTGRES_HOST}:{POSTGRES_PORT}/{POSTGRES_DB}"

engine = create_engine(SQLALCHEMY_DATABASE_URL, pool_pre_ping=True, pool_size=20, max_overflow=40)
SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)
Base = declarative_base()

# --- النماذج والجداول السيادية ---
class User(Base):
    __tablename__ = "tbl_users"
    UserID = Column(BigInteger, primary_key=True, index=True, autoincrement=True)
    Username = Column(Text, unique=True, index=True, nullable=False)
    PasswordHash = Column(Text, nullable=False)
    FullName = Column(Text, nullable=True)
    Role = Column(Text, nullable=False, default="DataEntry")
    IsActive = Column(Boolean, nullable=True, default=True)
    CreatedAt = Column(Text, nullable=True)

class AuditLog(Base):
    __tablename__ = "tbl_audit_logs"
    LogID = Column(BigInteger, primary_key=True, index=True, autoincrement=True)
    Username = Column(Text, index=True, nullable=True)
    ActionType = Column(Text, index=True, nullable=True)
    TargetTable = Column(Text, nullable=True)
    Details = Column(Text, nullable=True)
    Timestamp = Column(Text, nullable=True)

class Case(Base):
    __tablename__ = "tbl_cases"
    CaseID = Column(BigInteger, primary_key=True, index=True, autoincrement=True)
    SerialNo = Column(BigInteger, nullable=True)
    VariableCode = Column(Text, index=True, nullable=True)
    VariableDate = Column(Text, nullable=True)
    CaseNumber = Column(Text, index=True, nullable=True)
    CaseDate = Column(Text, nullable=True)
    year = Column(BigInteger, index=True, nullable=True)
    StopNumber = Column(Text, nullable=True)
    AdminNumber = Column(Text, nullable=True)
    DecisionNumber = Column(Text, index=True, nullable=True)
    DecisionDate = Column(Text, nullable=True)
    AreaSize = Column(Float, nullable=True)
    Notes = Column(Text, nullable=True)
    Latitude = Column(Text, nullable=True)
    Longitude = Column(Text, nullable=True)

class Offender(Base):
    __tablename__ = "tbl_offenders"
    OffenderID = Column(BigInteger, primary_key=True, index=True, autoincrement=True)
    CaseID = Column(BigInteger, nullable=True)
    OffenderName = Column(Text, index=True, nullable=True)
    NationalID = Column(Text, index=True, nullable=True)
    OffenderAddress = Column(Text, nullable=True)
    Phone = Column(Text, nullable=True)
    Notes = Column(Text, nullable=True)

class Location(Base):
    __tablename__ = "tbl_locations"
    LocationID = Column(BigInteger, primary_key=True, index=True, autoincrement=True)
    CaseID = Column(BigInteger, nullable=True)
    StreetName = Column(Text, index=True, nullable=True)
    DistrictName = Column(Text, index=True, nullable=True)
    FullAddress = Column(Text, nullable=True)
    Landmark = Column(Text, nullable=True)

class ExecutionStatus(Base):
    __tablename__ = "tbl_executionstatus"
    ExecutionStatusID = Column(BigInteger, primary_key=True, index=True, autoincrement=True)
    CaseID = Column(BigInteger, nullable=True)
    ExecutionStatusName = Column(Text, index=True, nullable=True)
    VerifiableState = Column(Text, index=True, nullable=True)
    InabilityReportNumber = Column(Text, nullable=True)
    InabilityReportDate = Column(Date, nullable=True)
    procedure = Column(Text, nullable=True)
    ExecutionDate = Column(Text, nullable=True)
    ExecutionLevel = Column("Execution level", Text, nullable=True)
    Notes = Column(Text, nullable=True)
    IsClosed = Column(Boolean, nullable=True)

class Judgement(Base):
    __tablename__ = "tbl_judgements"
    JudgementID = Column(BigInteger, primary_key=True, index=True, autoincrement=True)
    CaseID = Column(BigInteger, nullable=True)
    HasAppeal = Column(Boolean, nullable=True)
    CourtDecision = Column(Text, nullable=True)
    CourtDecisionDate = Column(Text, nullable=True)
    DeputyGovernorDecision = Column("Deputy Governor Decision", Text, nullable=True)
    DateDeputyGovernorDecision = Column("Date Deputy Governor's Decision", Text, nullable=True)
    FinalJudgement = Column(Text, nullable=True)
    FinalJudgementDate = Column(Text, nullable=True)
    TheFine = Column("The fine", Text, nullable=True)
    NonExecutionNumber = Column(Text, nullable=True)
    DepartmentIssueDate = Column("Department issue date", Text, nullable=True)
    FelonyNumber = Column(Text, nullable=True)
    Notes = Column(Text, nullable=True)

class Reconciliation(Base):
    __tablename__ = "tbl_reconciliation"
    ReconciliationID = Column(BigInteger, primary_key=True, index=True, autoincrement=True)
    CaseID = Column(BigInteger, nullable=True)
    ReconciliationNumber = Column(Text, nullable=True)
    ReconciliationDate = Column(Text, nullable=True)
    FineAmount = Column(Text, nullable=True)
    NonExecutionNumber = Column(Text, nullable=True)
    DepartmentIssueDate = Column(Text, nullable=True)
    Notes = Column(Text, nullable=True)

class ViolationType(Base):
    __tablename__ = "tbl_violationtypes"
    ViolationTypeID = Column(BigInteger, primary_key=True, index=True, autoincrement=True)
    CaseID = Column(BigInteger, nullable=True)
    ViolationTypeName = Column(Text, nullable=True)
    ViolationDescription = Column(Text, nullable=True)

class Archive(Base):
    __tablename__ = "tbl_Archive"
    ArchiveID = Column(BigInteger, primary_key=True, index=True, autoincrement=True)
    CaseID = Column(BigInteger, nullable=True)
    FileType = Column(Text, nullable=True)
    FileName = Column(Text, nullable=True)
    FilePath = Column(Text, nullable=True)
    UploadDate = Column(Text, nullable=True)

Base.metadata.create_all(bind=engine)

def ensure_search_indexes():
    index_statements = [
        'CREATE INDEX IF NOT EXISTS idx_cases_serial_desc ON public.tbl_cases ("SerialNo" DESC NULLS LAST, "CaseID" DESC)',
        'CREATE INDEX IF NOT EXISTS idx_cases_year ON public.tbl_cases ("year")',
        'CREATE INDEX IF NOT EXISTS idx_cases_varcode ON public.tbl_cases ("VariableCode")',
        'CREATE INDEX IF NOT EXISTS idx_cases_caseno ON public.tbl_cases ("CaseNumber")',
        'CREATE INDEX IF NOT EXISTS idx_cases_decno ON public.tbl_cases ("DecisionNumber")',
        'CREATE INDEX IF NOT EXISTS idx_offenders_caseid ON public.tbl_offenders ("CaseID")',
        'CREATE INDEX IF NOT EXISTS idx_offenders_name ON public.tbl_offenders ("OffenderName")',
        'CREATE INDEX IF NOT EXISTS idx_offenders_nid ON public.tbl_offenders ("NationalID")',
        'CREATE INDEX IF NOT EXISTS idx_locations_caseid ON public.tbl_locations ("CaseID")',
        'CREATE INDEX IF NOT EXISTS idx_locations_district ON public.tbl_locations ("DistrictName")',
        'CREATE INDEX IF NOT EXISTS idx_exec_caseid ON public.tbl_executionstatus ("CaseID")',
        'CREATE INDEX IF NOT EXISTS idx_exec_status ON public.tbl_executionstatus ("ExecutionStatusName")',
        'CREATE INDEX IF NOT EXISTS idx_exec_verifiable ON public.tbl_executionstatus ("VerifiableState")',
        'CREATE INDEX IF NOT EXISTS idx_vtypes_caseid ON public.tbl_violationtypes ("CaseID")',
        'CREATE INDEX IF NOT EXISTS idx_vtypes_name ON public.tbl_violationtypes ("ViolationTypeName")',
    ]
    try:
        with engine.begin() as conn:
            for stmt in index_statements:
                try:
                    conn.execute(text(stmt))
                except Exception:
                    pass
    except Exception:
        pass

ensure_search_indexes()

app = FastAPI(title="نظام إدارة المحاضر - المنظومة السيادية المؤمنة", version="26.12.4")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
STATIC_DIR = os.path.join(BASE_DIR, "static")
os.makedirs(STATIC_DIR, exist_ok=True)
app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

def get_db():
    db = SessionLocal()
    try:
        yield db
    finally:
        db.close()

def log_audit(db: Session, username: str, action: str, table: str, details: str):
    try:
        log = AuditLog(
            Username=username or "مجهول",
            ActionType=action,
            TargetTable=table,
            Details=details,
            Timestamp=datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        )
        db.add(log)
        db.commit()
    except Exception as e:
        db.rollback()
        print(f"AuditLog warning: {e}")

def get_current_user_payload(credentials: HTTPAuthorizationCredentials = Depends(security)):
    return decode_access_token(credentials.credentials)

def _norm_sql_expr(col_expr: str) -> str:
    return (
        f"regexp_replace(translate(lower(coalesce(CAST({col_expr} AS TEXT), '')), "
        f"'٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹إأآاىة', '01234567890123456789اااایه'), "
        f"'\\s+', ' ', 'g')"
    )

def build_search_query_parts(
    q: Optional[str] = "",
    var_code: Optional[str] = "",
    case_no: Optional[str] = "",
    decision_no: Optional[str] = "",
    national_id: Optional[str] = "",
    lat: Optional[str] = "",
    lon: Optional[str] = "",
    offender: Optional[str] = "",
    address: Optional[str] = "",
    v_type: Optional[str] = "",
    verifiable: Optional[str] = "",
    status: Optional[str] = "",
    district: Optional[str] = "",
    vtype: Optional[str] = "",
    year: Optional[int] = None,
):
    where_clauses = ["1=1"]
    params = {}

    vtype_val = normalize_search_text(vtype or v_type or "")

    c_varcode = _norm_sql_expr('c."VariableCode"')
    c_caseno = _norm_sql_expr('c."CaseNumber"')
    c_decno = _norm_sql_expr('c."DecisionNumber"')
    c_lat = _norm_sql_expr('c."Latitude"')
    c_lon = _norm_sql_expr('c."Longitude"')
    o_name = _norm_sql_expr('o."OffenderName"')
    o_nid = _norm_sql_expr('o."NationalID"')
    o_addr = _norm_sql_expr('o."OffenderAddress"')
    l_full = _norm_sql_expr('l."FullAddress"')
    l_street = _norm_sql_expr('l."StreetName"')
    l_dist = _norm_sql_expr('l."DistrictName"')
    vt_name = _norm_sql_expr('vt."ViolationTypeName"')
    es_ver = _norm_sql_expr('es."VerifiableState"')
    es_stat = _norm_sql_expr('es."ExecutionStatusName"')

    if q and normalize_search_text(q):
        clean_q = normalize_search_text(q)
        params["q_like"] = f"%{clean_q}%"
        where_clauses.append(
            f"({c_varcode} LIKE :q_like OR "
            f"{c_caseno} LIKE :q_like OR "
            f"{c_decno} LIKE :q_like OR "
            f"{c_lat} LIKE :q_like OR "
            f"{c_lon} LIKE :q_like OR "
            f"{o_name} LIKE :q_like OR "
            f"{o_nid} LIKE :q_like OR "
            f"{l_full} LIKE :q_like OR "
            f"{l_street} LIKE :q_like OR "
            f"{l_dist} LIKE :q_like OR "
            f"{vt_name} LIKE :q_like)"
        )

    if var_code and normalize_search_text(var_code):
        params["var_code"] = f"%{normalize_search_text(var_code)}%"
        where_clauses.append(f"{c_varcode} LIKE :var_code")

    if case_no and normalize_search_text(case_no):
        params["case_no"] = f"%{normalize_search_text(case_no)}%"
        where_clauses.append(f"{c_caseno} LIKE :case_no")

    if decision_no and normalize_search_text(decision_no):
        params["decision_no"] = f"%{normalize_search_text(decision_no)}%"
        where_clauses.append(f"{c_decno} LIKE :decision_no")

    if national_id and normalize_search_text(national_id):
        params["nid"] = f"%{normalize_search_text(national_id)}%"
        where_clauses.append(f"{o_nid} LIKE :nid")

    if lat and normalize_search_text(lat):
        params["lat"] = f"%{normalize_search_text(lat)}%"
        where_clauses.append(f"{c_lat} LIKE :lat")

    if lon and normalize_search_text(lon):
        params["lon"] = f"%{normalize_search_text(lon)}%"
        where_clauses.append(f"{c_lon} LIKE :lon")

    if offender and normalize_search_text(offender):
        params["offender"] = f"%{normalize_search_text(offender)}%"
        where_clauses.append(f"{o_name} LIKE :offender")

    if address and normalize_search_text(address):
        addr_filter = f"%{normalize_search_text(address)}%"
        params["address"] = addr_filter
        where_clauses.append(f"({l_full} LIKE :address OR {l_street} LIKE :address OR {o_addr} LIKE :address)")

    if vtype_val:
        params["vtype"] = f"%{vtype_val}%"
        where_clauses.append(f"{vt_name} LIKE :vtype")

    if verifiable and normalize_search_text(verifiable):
        params["verifiable"] = f"%{normalize_search_text(verifiable)}%"
        where_clauses.append(f"{es_ver} LIKE :verifiable")

    if status and normalize_search_text(status):
        params["status"] = f"%{normalize_search_text(status)}%"
        where_clauses.append(f"{es_stat} LIKE :status")

    if district and normalize_search_text(district):
        params["district"] = f"%{normalize_search_text(district)}%"
        where_clauses.append(f"{l_dist} LIKE :district")

    if year is not None:
        params["year"] = int(year)
        where_clauses.append('c."year" = :year')

    where_sql = " AND ".join(where_clauses)
    base_from = """
        FROM public.tbl_cases c
        LEFT JOIN public.tbl_offenders o ON c."CaseID" = o."CaseID"
        LEFT JOIN public.tbl_locations l ON c."CaseID" = l."CaseID"
        LEFT JOIN public.tbl_executionstatus es ON c."CaseID" = es."CaseID"
        LEFT JOIN public.tbl_judgements j ON c."CaseID" = j."CaseID"
        LEFT JOIN public.tbl_reconciliation r ON c."CaseID" = r."CaseID"
        LEFT JOIN public.tbl_violationtypes vt ON c."CaseID" = vt."CaseID"
    """
    return base_from, where_sql, params

def build_filtered_cases_query(
    db: Session,
    q: Optional[str] = "",
    var_code: Optional[str] = "",
    case_no: Optional[str] = "",
    decision_no: Optional[str] = "",
    national_id: Optional[str] = "",
    lat: Optional[str] = "",
    lon: Optional[str] = "",
    offender: Optional[str] = "",
    address: Optional[str] = "",
    v_type: Optional[str] = "",
    verifiable: Optional[str] = "",
    status: Optional[str] = "",
    district: Optional[str] = "",
    vtype: Optional[str] = "",
    year: Optional[int] = None,
):
    base_from, where_sql, params = build_search_query_parts(
        q=q, var_code=var_code, case_no=case_no, decision_no=decision_no,
        national_id=national_id, lat=lat, lon=lon, offender=offender, address=address,
        v_type=v_type, verifiable=verifiable, status=status, district=district, vtype=vtype, year=year
    )
    sql = text(f"""
        SELECT
            c."CaseID", c."SerialNo", c."VariableCode", c."VariableDate",
            c."CaseNumber", c."CaseDate", c."DecisionNumber", c."DecisionDate",
            c."year", c."StopNumber", c."AdminNumber", c."AreaSize", c."Notes",
            c."Latitude", c."Longitude",
            o."OffenderName", o."NationalID", o."OffenderAddress", o."Phone", o."Notes" AS "OffenderNotes",
            l."StreetName", l."DistrictName", l."FullAddress", l."Landmark",
            es."ExecutionStatusName", es."VerifiableState", es."InabilityReportNumber",
            es."InabilityReportDate", es."procedure", es."ExecutionDate",
            es."Execution level" AS "ExecutionLevel", es."IsClosed", es."Notes" AS "ExecNotes",
            j."HasAppeal", j."CourtDecision", j."CourtDecisionDate",
            j."Deputy Governor Decision" AS "DeputyGovernorDecision",
            j."Date Deputy Governor's Decision" AS "DateDeputyGovernorDecision",
            j."FinalJudgement", j."FinalJudgementDate", j."The fine" AS "TheFine",
            j."NonExecutionNumber", j."Department issue date" AS "DepartmentIssueDate",
            j."FelonyNumber", j."Notes" AS "JudgementNotes",
            r."ReconciliationNumber", r."ReconciliationDate", r."FineAmount", r."Notes" AS "ReconNotes",
            vt."ViolationTypeName", vt."ViolationDescription"
        {base_from}
        WHERE {where_sql}
        ORDER BY c."SerialNo" DESC NULLS LAST, c."CaseID" DESC
    """)
    return db.execute(sql, params).mappings()

class LoginPayload(BaseModel):
    username: str
    password: str

class UserPayload(BaseModel):
    Username: str
    Password: Optional[str] = ""
    FullName: Optional[str] = ""
    Role: Optional[str] = "DataEntry"
    IsActive: Optional[bool] = True

class CaseFullPayload(BaseModel):
    SerialNo: Optional[int] = None
    VariableCode: Optional[str] = ""
    VariableDate: Optional[str] = ""
    CaseNumber: Optional[str] = ""
    CaseDate: Optional[str] = ""
    year: Optional[int] = None
    StopNumber: Optional[str] = ""
    AdminNumber: Optional[str] = ""
    DecisionNumber: Optional[str] = ""
    DecisionDate: Optional[str] = ""
    AreaSize: Optional[float] = None
    Notes: Optional[str] = ""
    Latitude: Optional[str] = ""
    Longitude: Optional[str] = ""
    OffenderName: Optional[str] = ""
    OffenderNationalID: Optional[str] = None
    OffenderAddress: Optional[str] = ""
    Phone: Optional[str] = None
    OffenderNotes: Optional[str] = ""
    StreetName: Optional[str] = ""
    DistrictName: Optional[str] = ""
    FullAddress: Optional[str] = ""
    Landmark: Optional[str] = ""
    ExecutionStatusName: Optional[str] = "تنفيذ جزئي"
    VerifiableState: Optional[str] = "لم يتم الرفع"
    InabilityReportNumber: Optional[str] = ""
    InabilityReportDate: Optional[str] = ""
    procedure: Optional[str] = ""
    ExecutionDate: Optional[str] = ""
    ExecutionLevel: Optional[str] = ""
    IsClosed: Optional[bool] = False
    ExecNotes: Optional[str] = ""
    HasAppeal: Optional[bool] = False
    CourtDecision: Optional[str] = ""
    CourtDecisionDate: Optional[float] = None
    DeputyGovernorDecision: Optional[int] = None
    DateDeputyGovernorDecision: Optional[float] = None
    FinalJudgement: Optional[float] = None
    FinalJudgementDate: Optional[float] = None
    TheFine: Optional[float] = None
    NonExecutionNumber: Optional[int] = None
    DepartmentIssueDate: Optional[float] = None
    FelonyNumber: Optional[float] = None
    JudgementNotes: Optional[str] = ""
    ReconciliationNumber: Optional[str] = ""
    ReconciliationDate: Optional[str] = ""
    FineAmount: Optional[float] = None
    ReconNotes: Optional[str] = ""
    ViolationTypeName: Optional[str] = ""
    ViolationDescription: Optional[str] = ""

# --- مسارات المصادقة والمستخدمين ---
@app.post("/api/auth/login")
def api_login(payload: LoginPayload, db: Session = Depends(get_db)):
    if payload.username == "admin" and payload.password == "admin123":
        token_expires = timedelta(minutes=ACCESS_TOKEN_EXPIRE_MINUTES)
        access_token = create_access_token(data={"sub": "admin", "role": "Admin", "fullname": "مدير النظام الرئيسي"}, expires_delta=token_expires)
        return {"status": "success", "access_token": access_token, "token_type": "bearer", "username": "admin", "fullname": "مدير النظام الرئيسي", "role": "Admin"}
    
    user = db.query(User).filter(User.Username == payload.username).first()
    if not user or not user.IsActive:
        raise HTTPException(status_code=401, detail="اسم المستخدم غير موجود أو الحساب معطل أمنياً")
    
    if not verify_password(payload.password, user.PasswordHash):
        log_audit(db, payload.username, "LOGIN_FAILED", "tbl_users", "محاولة دخول فاشلة")
        raise HTTPException(status_code=401, detail="اسم المستخدم أو كلمة المرور غير صحيحة")
    
    token_expires = timedelta(minutes=ACCESS_TOKEN_EXPIRE_MINUTES)
    access_token = create_access_token(data={"sub": user.Username, "role": user.Role, "fullname": user.FullName or ""}, expires_delta=token_expires)
    log_audit(db, user.Username, "LOGIN_SUCCESS", "tbl_users", "تم تسجيل الدخول بنجاح")
    return {"status": "success", "access_token": access_token, "token_type": "bearer", "username": user.Username, "fullname": user.FullName, "role": user.Role}

@app.get("/api/admin/users")
def get_all_users(user_data: dict = Depends(get_current_user_payload), db: Session = Depends(get_db)):
    if user_data.get("role") != "Admin": raise HTTPException(status_code=403, detail="غير مسموح")
    users = db.query(User).all()
    return {"status": "success", "data": [{"UserID": u.UserID, "Username": u.Username, "FullName": u.FullName or "", "Role": u.Role, "IsActive": u.IsActive, "CreatedAt": u.CreatedAt or ""} for u in users]}

@app.post("/api/admin/users")
def create_user(payload: UserPayload, user_data: dict = Depends(get_current_user_payload), db: Session = Depends(get_db)):
    if user_data.get("role") != "Admin": raise HTTPException(status_code=403, detail="غير مسموح")
    existing = db.query(User).filter(User.Username == payload.Username).first()
    if existing: return {"status": "error", "message": "اسم المستخدم موجود مسبقاً"}
    hashed_pwd = get_password_hash(payload.Password if payload.Password else "SecurePass@2026")
    new_user = User(Username=payload.Username, PasswordHash=hashed_pwd, FullName=payload.FullName, Role=payload.Role, IsActive=payload.IsActive, CreatedAt=datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
    db.add(new_user); db.commit()
    log_audit(db, user_data.get("sub"), "INSERT", "tbl_users", f"إنشاء مستخدم: {payload.Username}")
    return {"status": "success", "message": "تم إنشاء المستخدم بنجاح"}

@app.put("/api/admin/users/{user_id}")
def update_user(user_id: int, payload: UserPayload, user_data: dict = Depends(get_current_user_payload), db: Session = Depends(get_db)):
    if user_data.get("role") != "Admin": raise HTTPException(status_code=403, detail="غير مسموح")
    u = db.query(User).filter(User.UserID == user_id).first()
    if not u: raise HTTPException(status_code=404, detail="غير موجود")
    u.FullName = payload.FullName; u.Role = payload.Role; u.IsActive = payload.IsActive
    if payload.Password and payload.Password.strip(): u.PasswordHash = get_password_hash(payload.Password)
    db.commit()
    log_audit(db, user_data.get("sub"), "UPDATE", "tbl_users", f"تعديل المستخدم ID: {user_id}")
    return {"status": "success", "message": "تم التعديل بنجاح"}

@app.delete("/api/admin/users/{user_id}")
def delete_user(user_id: int, user_data: dict = Depends(get_current_user_payload), db: Session = Depends(get_db)):
    if user_data.get("role") != "Admin": raise HTTPException(status_code=403, detail="غير مسموح")
    u = db.query(User).filter(User.UserID == user_id).first()
    if u:
        uname = u.Username; db.delete(u); db.commit()
        log_audit(db, user_data.get("sub"), "DELETE", "tbl_users", f"حذف المستخدم: {uname}")
    return {"status": "success", "message": "تم الحذف بنجاح"}

@app.get("/api/users/stats")
def get_user_activity_stats(user_data: dict = Depends(get_current_user_payload), db: Session = Depends(get_db)):
    if user_data.get("role") != "Admin": raise HTTPException(status_code=403, detail="غير مسموح")
    user_records_count = db.query(AuditLog.Username, func.count(AuditLog.LogID)).filter(AuditLog.ActionType == "INSERT", AuditLog.TargetTable == "tbl_cases").group_by(AuditLog.Username).all()
    records_summary = {uname: cnt for uname, cnt in user_records_count if uname}
    activity_counts = db.query(AuditLog.Username, AuditLog.ActionType, func.count(AuditLog.LogID)).group_by(AuditLog.Username, AuditLog.ActionType).all()
    users_summary = {}
    for uname, action, cnt in activity_counts:
        if not uname: continue
        if uname not in users_summary:
            users_summary[uname] = {"INSERT": 0, "UPDATE": 0, "DELETE": 0, "LOGIN": 0, "TOTAL_ADDED_RECORDS": records_summary.get(uname, 0)}
        if action in users_summary[uname]:
            users_summary[uname][action] += cnt
        elif action == "LOGIN_SUCCESS":
            users_summary[uname]["LOGIN"] += cnt
    logs = db.query(AuditLog).order_by(AuditLog.LogID.desc()).limit(100).all()
    return {
        "status": "success", 
        "summary": users_summary, 
        "records_summary": records_summary,
        "logs": [{"LogID": l.LogID, "Username": l.Username, "ActionType": l.ActionType, "TargetTable": l.TargetTable, "Details": l.Details, "Timestamp": l.Timestamp} for l in logs]
    }

@app.get("/api/next-serial")
def get_next_serial(user_data: dict = Depends(get_current_user_payload), db: Session = Depends(get_db)):
    max_serial = db.query(func.max(Case.SerialNo)).scalar() or 0
    return {"next_serial": int(max_serial) + 1}

@app.get("/api/stats")
def get_stats(user_data: dict = Depends(get_current_user_payload), db: Session = Depends(get_db)):
    total_cases = db.query(func.count(Case.CaseID)).scalar() or 0
    variable_coded_count = db.query(func.count(Case.CaseID)).filter(Case.VariableCode.isnot(None), Case.VariableCode != "", Case.VariableCode != "-").scalar() or 0
    status_counts = db.query(ExecutionStatus.ExecutionStatusName, func.count(ExecutionStatus.CaseID)).group_by(ExecutionStatus.ExecutionStatusName).all()
    districts = [d[0] for d in db.query(Location.DistrictName).distinct().all() if d[0] and str(d[0]).strip()]
    violation_types = [v[0] for v in db.query(ViolationType.ViolationTypeName).distinct().all() if v[0] and str(v[0]).strip()]
    return {
        "status": "success", 
        "total_cases": total_cases, 
        "variable_coded_count": variable_coded_count, 
        "status_breakdown": {str(st[0]): st[1] for st in status_counts if st[0]},
        "districts": districts,
        "violation_types": violation_types
    }

DEFAULT_BACKUP_DIR = os.path.join(BASE_DIR, "backups_violations") if os.path.exists(r"D:\\") is False else r"D:\Backups_Violations"
BACKUP_DIR = os.getenv("BACKUP_DIR", DEFAULT_BACKUP_DIR)

@app.post("/api/admin/backup")
def create_backup(user_data: dict = Depends(get_current_user_payload), db: Session = Depends(get_db)):
    if user_data.get("role") != "Admin": raise HTTPException(status_code=403, detail="غير مسموح")
    try:
        os.makedirs(BACKUP_DIR, exist_ok=True)
        timestamp = datetime.now().strftime('%Y-%m-%d_%H-%M-%S')
        backup_filename = f"Sovereign_Backup_{timestamp}.json"
        backup_path = os.path.join(BACKUP_DIR, backup_filename)
        backup_data = {
            "timestamp": timestamp,
            "cases": [{"CaseID": c.CaseID, "SerialNo": c.SerialNo, "VariableCode": c.VariableCode, "CaseNumber": c.CaseNumber, "year": c.year, "DecisionNumber": c.DecisionNumber} for c in db.query(Case).all()],
            "offenders": [{"OffenderID": o.OffenderID, "CaseID": o.CaseID, "OffenderName": o.OffenderName, "NationalID": o.NationalID} for o in db.query(Offender).all()],
            "users": [{"UserID": u.UserID, "Username": u.Username, "Role": u.Role} for u in db.query(User).all()]
        }
        with open(backup_path, "w", encoding="utf-8") as f:
            json.dump(backup_data, f, ensure_ascii=False, indent=4)
        log_audit(db, user_data.get("sub"), "BACKUP", "database", f"تم إنشاء نسخة احتياطية: {backup_filename}")
        return {"status": "success", "message": f"تم إنشاء النسخة الاحتياطية بنجاح: {backup_filename}"}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@app.get("/api/admin/backups")
def list_backups(user_data: dict = Depends(get_current_user_payload)):
    if user_data.get("role") != "Admin": raise HTTPException(status_code=403, detail="غير مسموح")
    files = []
    if os.path.exists(BACKUP_DIR):
        for f in os.listdir(BACKUP_DIR):
            f_path = os.path.join(BACKUP_DIR, f)
            if os.path.isfile(f_path):
                files.append({
                    "filename": f,
                    "size": f"{os.path.getsize(f_path) / (1024*1024):.2f} MB",
                    "time": datetime.fromtimestamp(os.path.getmtime(f_path)).strftime('%Y-%m-%d %H:%M:%S')
                })
    return {"status": "success", "backups": files}

@app.get("/api/admin/backup/download/{filename}")
def download_backup(filename: str, token: Optional[str] = Query(None), db: Session = Depends(get_db)):
    user_payload = None
    if token:
        user_payload = decode_access_token(token)
    if not user_payload or user_payload.get("role") != "Admin":
        raise HTTPException(status_code=403, detail="غير مسموح")
    safe_name = os.path.basename(filename)
    file_path = os.path.join(BACKUP_DIR, safe_name)
    if os.path.exists(file_path):
        return FileResponse(file_path, filename=safe_name, media_type='application/json')
    raise HTTPException(status_code=404, detail="الملف غير موجود")

# --- محرك البحث الفائق والمحسن ---
@app.get("/api/cases/search")
def search_cases(
    q: Optional[str] = "",
    var_code: Optional[str] = "",
    case_no: Optional[str] = "",
    decision_no: Optional[str] = "",
    national_id: Optional[str] = "",
    lat: Optional[str] = "",
    lon: Optional[str] = "",
    offender: Optional[str] = "",
    address: Optional[str] = "",
    v_type: Optional[str] = "",
    verifiable: Optional[str] = "",
    status: Optional[str] = "",
    district: Optional[str] = "",
    vtype: Optional[str] = "",
    year: Optional[str] = None,
    page: int = Query(1, ge=1),
    limit: int = Query(50, ge=1, le=500),
    user_data: dict = Depends(get_current_user_payload),
    db: Session = Depends(get_db)
):
    parsed_year = parse_optional_year(year)
    base_from, where_sql, params = build_search_query_parts(
        q=q, var_code=var_code, case_no=case_no, decision_no=decision_no,
        national_id=national_id, lat=lat, lon=lon, offender=offender, address=address,
        v_type=v_type, verifiable=verifiable, status=status, district=district, vtype=vtype, year=parsed_year
    )

    count_sql = text(f"SELECT COUNT(*) {base_from} WHERE {where_sql}")
    total_count = db.execute(count_sql, params).scalar() or 0

    select_sql = text(f"""
        SELECT
            c."CaseID",
            c."SerialNo",
            c."VariableCode",
            c."VariableDate",
            c."CaseNumber",
            c."CaseDate",
            c."DecisionNumber",
            c."DecisionDate",
            c."year",
            c."StopNumber",
            c."AdminNumber",
            c."AreaSize",
            c."Notes",
            c."Latitude",
            c."Longitude",
            o."OffenderName",
            o."NationalID",
            o."OffenderAddress",
            o."Phone",
            o."Notes" AS "OffenderNotes",
            l."StreetName",
            l."DistrictName",
            l."FullAddress",
            l."Landmark",
            es."ExecutionStatusName",
            es."VerifiableState",
            es."InabilityReportNumber",
            es."InabilityReportDate",
            es."procedure",
            es."ExecutionDate",
            es."Execution level" AS "ExecutionLevel",
            es."IsClosed",
            es."Notes" AS "ExecNotes",
            j."HasAppeal",
            j."CourtDecision",
            j."CourtDecisionDate",
            j."Deputy Governor Decision" AS "DeputyGovernorDecision",
            j."Date Deputy Governor's Decision" AS "DateDeputyGovernorDecision",
            j."FinalJudgement",
            j."FinalJudgementDate",
            j."The fine" AS "TheFine",
            j."NonExecutionNumber",
            j."Department issue date" AS "DepartmentIssueDate",
            j."FelonyNumber",
            j."Notes" AS "JudgementNotes",
            r."ReconciliationNumber",
            r."ReconciliationDate",
            r."FineAmount",
            r."Notes" AS "ReconNotes",
            vt."ViolationTypeName",
            vt."ViolationDescription"
        {base_from}
        WHERE {where_sql}
        ORDER BY c."SerialNo" DESC NULLS LAST, c."CaseID" DESC
        LIMIT :limit OFFSET :offset
    """)

    query_params = dict(params)
    query_params["limit"] = limit
    query_params["offset"] = (page - 1) * limit

    rows = db.execute(select_sql, query_params).mappings().all()

    data = []
    for row in rows:
        inability_date = row.get("InabilityReportDate")
        if hasattr(inability_date, "isoformat"):
            inability_date_str = inability_date.isoformat()
        else:
            inability_date_str = str(inability_date) if inability_date else ""

        area_val = row.get("AreaSize")
        try:
            area_clean = 0.0 if area_val is None or (isinstance(area_val, float) and math.isnan(area_val)) else float(area_val)
        except Exception:
            area_clean = 0.0

        data.append({
            "CaseID": row.get("CaseID"),
            "SerialNo": row.get("SerialNo") if row.get("SerialNo") is not None else "",
            "VariableCode": row.get("VariableCode") or "-",
            "VariableDate": row.get("VariableDate") or "",
            "CaseNumber": row.get("CaseNumber") or "-",
            "CaseDate": row.get("CaseDate") or "",
            "DecisionNumber": row.get("DecisionNumber") or "-",
            "DecisionDate": row.get("DecisionDate") or "",
            "year": row.get("year") if row.get("year") is not None else "",
            "StopNumber": row.get("StopNumber") or "",
            "AdminNumber": row.get("AdminNumber") or "",
            "AreaSize": area_clean,
            "Notes": row.get("Notes") or "",
            "Latitude": clean_num_str(row.get("Latitude")),
            "Longitude": clean_num_str(row.get("Longitude")),
            "OffenderName": row.get("OffenderName") or "غير مسجل",
            "OffenderNationalID": clean_num_str(row.get("NationalID")),
            "OffenderAddress": row.get("OffenderAddress") or "",
            "Phone": clean_num_str(row.get("Phone")),
            "OffenderNotes": row.get("OffenderNotes") or "",
            "StreetName": row.get("StreetName") or "",
            "DistrictName": row.get("DistrictName") or "",
            "FullAddress": row.get("FullAddress") or "",
            "Landmark": row.get("Landmark") or "",
            "ExecutionStatusName": row.get("ExecutionStatusName") or "تنفيذ جزئي",
            "VerifiableState": row.get("VerifiableState") or "لم يتم الرفع",
            "InabilityReportNumber": row.get("InabilityReportNumber") or "",
            "InabilityReportDate": inability_date_str,
            "procedure": row.get("procedure") or "",
            "ExecutionDate": row.get("ExecutionDate") or "",
            "ExecutionLevel": row.get("ExecutionLevel") or "",
            "IsClosed": bool(row.get("IsClosed")) if row.get("IsClosed") is not None else False,
            "ExecNotes": row.get("ExecNotes") or "",
            "HasAppeal": bool(row.get("HasAppeal")) if row.get("HasAppeal") is not None else False,
            "CourtDecision": row.get("CourtDecision") or "",
            "CourtDecisionDate": row.get("CourtDecisionDate"),
            "DeputyGovernorDecision": row.get("DeputyGovernorDecision"),
            "DateDeputyGovernorDecision": row.get("DateDeputyGovernorDecision"),
            "FinalJudgement": row.get("FinalJudgement"),
            "FinalJudgementDate": row.get("FinalJudgementDate"),
            "TheFine": row.get("TheFine"),
            "NonExecutionNumber": row.get("NonExecutionNumber"),
            "DepartmentIssueDate": row.get("DepartmentIssueDate"),
            "FelonyNumber": row.get("FelonyNumber"),
            "JudgementNotes": row.get("JudgementNotes") or "",
            "ReconciliationNumber": row.get("ReconciliationNumber") or "",
            "ReconciliationDate": row.get("ReconciliationDate") or "",
            "FineAmount": row.get("FineAmount"),
            "ReconNotes": row.get("ReconNotes") or "",
            "ViolationTypeName": row.get("ViolationTypeName") or "",
            "ViolationDescription": row.get("ViolationDescription") or "",
        })

    return {
        "status": "success",
        "total": total_count,
        "page": page,
        "limit": limit,
        "total_pages": math.ceil(total_count / limit) if total_count > 0 else 1,
        "data": data,
    }

# --- مسارات الإضافة والتعديل والأرشيف والتصدير ---
@app.post("/api/cases")
def create_case(payload: CaseFullPayload, user_data: dict = Depends(get_current_user_payload), db: Session = Depends(get_db)):
    if user_data.get("role") == "Viewer": raise HTTPException(status_code=403, detail="غير مسموح")
    try:
        parsed_year = parse_optional_int(payload.year)
        if payload.CaseNumber and payload.CaseNumber.strip() and payload.CaseNumber != "-":
            existing_case = db.query(Case).filter(Case.CaseNumber == payload.CaseNumber.strip(), Case.year == parsed_year).first()
            if existing_case:
                return {"status": "error", "message": f"عذراً، رقم المحضر ({payload.CaseNumber}) لنفس السنة مسجل مسبقاً ولا يمكن تكراره لنفس السنة!"}

        clean_nid = format_clean_id(payload.OffenderNationalID) or None
        clean_phone = format_clean_id(payload.Phone) or None

        new_case = Case(
            SerialNo=parse_optional_int(payload.SerialNo),
            VariableCode=payload.VariableCode or None,
            VariableDate=payload.VariableDate or None,
            CaseNumber=payload.CaseNumber or None,
            CaseDate=payload.CaseDate or None,
            year=parsed_year,
            StopNumber=payload.StopNumber or None,
            AdminNumber=payload.AdminNumber or None,
            DecisionNumber=payload.DecisionNumber or None,
            DecisionDate=payload.DecisionDate or None,
            AreaSize=parse_optional_float(payload.AreaSize),
            Notes=payload.Notes or None,
            Latitude=payload.Latitude or None,
            Longitude=payload.Longitude or None
        )
        db.add(new_case); db.flush()
        cid = new_case.CaseID

        db.add(Offender(CaseID=cid, OffenderName=payload.OffenderName or None, NationalID=clean_nid, OffenderAddress=payload.OffenderAddress or None, Phone=clean_phone, Notes=payload.OffenderNotes or None))
        db.add(Location(CaseID=cid, StreetName=payload.StreetName or None, DistrictName=payload.DistrictName or None, FullAddress=payload.FullAddress or None, Landmark=payload.Landmark or None))
        db.add(ExecutionStatus(
            CaseID=cid,
            ExecutionStatusName=payload.ExecutionStatusName or "تنفيذ جزئي",
            VerifiableState=payload.VerifiableState or "لم يتم الرفع",
            InabilityReportNumber=(payload.InabilityReportNumber or None) if payload.VerifiableState == "محضر تعذر" else None,
            InabilityReportDate=parse_optional_date(payload.InabilityReportDate) if payload.VerifiableState == "محضر تعذر" else None,
            procedure=payload.procedure or None,
            ExecutionDate=payload.ExecutionDate or None,
            ExecutionLevel=payload.ExecutionLevel or None,
            IsClosed=bool(payload.IsClosed) if payload.IsClosed is not None else False,
            Notes=payload.ExecNotes or None
        ))
        db.add(Judgement(
            CaseID=cid,
            HasAppeal=bool(payload.HasAppeal) if payload.HasAppeal is not None else False,
            CourtDecision=payload.CourtDecision or None,
            CourtDecisionDate=str(payload.CourtDecisionDate).strip() if payload.CourtDecisionDate not in (None, "") else None,
            DeputyGovernorDecision=str(payload.DeputyGovernorDecision).strip() if payload.DeputyGovernorDecision not in (None, "") else None,
            DateDeputyGovernorDecision=str(payload.DateDeputyGovernorDecision).strip() if payload.DateDeputyGovernorDecision not in (None, "") else None,
            FinalJudgement=str(payload.FinalJudgement).strip() if payload.FinalJudgement not in (None, "") else None,
            FinalJudgementDate=str(payload.FinalJudgementDate).strip() if payload.FinalJudgementDate not in (None, "") else None,
            TheFine=str(payload.TheFine).strip() if payload.TheFine not in (None, "") else None,
            NonExecutionNumber=str(payload.NonExecutionNumber).strip() if payload.NonExecutionNumber not in (None, "") else None,
            DepartmentIssueDate=str(payload.DepartmentIssueDate).strip() if payload.DepartmentIssueDate not in (None, "") else None,
            FelonyNumber=str(payload.FelonyNumber).strip() if payload.FelonyNumber not in (None, "") else None,
            Notes=payload.JudgementNotes or None
        ))
        db.add(Reconciliation(
            CaseID=cid,
            ReconciliationNumber=payload.ReconciliationNumber or None,
            ReconciliationDate=payload.ReconciliationDate or None,
            FineAmount=parse_optional_float(payload.FineAmount),
            Notes=payload.ReconNotes or None
        ))
        db.add(ViolationType(CaseID=cid, ViolationTypeName=payload.ViolationTypeName or None, ViolationDescription=payload.ViolationDescription or None))

        db.commit()
        log_audit(db, user_data.get("sub"), "INSERT", "tbl_cases", f"إضافة محضر جديد ID: {cid}")
        return {"status": "success", "message": "تم إضافة المحضر بنجاح"}
    except Exception as e:
        db.rollback()
        return {"status": "error", "message": str(e)}

@app.put("/api/cases/{case_id}")
def update_case(
    case_id: int,
    payload: CaseFullPayload,
    user_data: dict = Depends(get_current_user_payload),
    db: Session = Depends(get_db),
):
    if user_data.get("role") == "Viewer":
        raise HTTPException(status_code=403, detail="غير مسموح")
    try:
        c = db.query(Case).filter(Case.CaseID == case_id).first()
        if not c:
            raise HTTPException(status_code=404, detail="غير موجود")

        try:
            c.SerialNo = parse_optional_int(payload.SerialNo)
            c.VariableCode = payload.VariableCode or None
            c.VariableDate = payload.VariableDate or None
            c.CaseNumber = payload.CaseNumber or None
            c.CaseDate = payload.CaseDate or None
            c.year = parse_optional_int(payload.year)
            c.StopNumber = payload.StopNumber or None
            c.AdminNumber = payload.AdminNumber or None
            c.DecisionNumber = payload.DecisionNumber or None
            c.DecisionDate = payload.DecisionDate or None
            c.AreaSize = parse_optional_float(payload.AreaSize)
            c.Notes = payload.Notes or None
            c.Latitude = payload.Latitude or None
            c.Longitude = payload.Longitude or None
        except Exception as e:
            raise Exception(f"tbl_cases: {e}")

        try:
            clean_nid = format_clean_id(payload.OffenderNationalID) or None
            clean_phone = format_clean_id(payload.Phone) or None
            off = db.query(Offender).filter(Offender.CaseID == case_id).first()
            if off:
                off.OffenderName = payload.OffenderName or None
                off.NationalID = clean_nid
                off.OffenderAddress = payload.OffenderAddress or None
                off.Phone = clean_phone
                off.Notes = payload.OffenderNotes or None
            else:
                db.add(
                    Offender(
                        CaseID=case_id,
                        OffenderName=payload.OffenderName or None,
                        NationalID=clean_nid,
                        OffenderAddress=payload.OffenderAddress or None,
                        Phone=clean_phone,
                        Notes=payload.OffenderNotes or None,
                    )
                )
        except Exception as e:
            raise Exception(f"tbl_offenders: {e}")

        try:
            loc = db.query(Location).filter(Location.CaseID == case_id).first()
            if loc:
                loc.StreetName = payload.StreetName or None
                loc.DistrictName = payload.DistrictName or None
                loc.FullAddress = payload.FullAddress or None
                loc.Landmark = payload.Landmark or None
            else:
                db.add(
                    Location(
                        CaseID=case_id,
                        StreetName=payload.StreetName or None,
                        DistrictName=payload.DistrictName or None,
                        FullAddress=payload.FullAddress or None,
                        Landmark=payload.Landmark or None,
                    )
                )
        except Exception as e:
            raise Exception(f"tbl_locations: {e}")

        try:
            ex = db.query(ExecutionStatus).filter(ExecutionStatus.CaseID == case_id).first()
            inability_num = (
                (payload.InabilityReportNumber or None)
                if payload.VerifiableState == "محضر تعذر"
                else None
            )
            inability_dt = (
                parse_optional_date(payload.InabilityReportDate)
                if payload.VerifiableState == "محضر تعذر"
                else None
            )
            if ex:
                ex.ExecutionStatusName = payload.ExecutionStatusName or "تنفيذ جزئي"
                ex.VerifiableState = payload.VerifiableState or "لم يتم الرفع"
                ex.InabilityReportNumber = inability_num
                ex.InabilityReportDate = inability_dt
                ex.procedure = payload.procedure or None
                ex.ExecutionDate = payload.ExecutionDate or None
                ex.ExecutionLevel = payload.ExecutionLevel or None
                ex.IsClosed = bool(payload.IsClosed) if payload.IsClosed is not None else False
                ex.Notes = payload.ExecNotes or None
            else:
                db.add(
                    ExecutionStatus(
                        CaseID=case_id,
                        ExecutionStatusName=payload.ExecutionStatusName or "تنفيذ جزئي",
                        VerifiableState=payload.VerifiableState or "لم يتم الرفع",
                        InabilityReportNumber=inability_num,
                        InabilityReportDate=inability_dt,
                        procedure=payload.procedure or None,
                        ExecutionDate=payload.ExecutionDate or None,
                        ExecutionLevel=payload.ExecutionLevel or None,
                        IsClosed=bool(payload.IsClosed) if payload.IsClosed is not None else False,
                        Notes=payload.ExecNotes or None,
                    )
                )
        except Exception as e:
            raise Exception(f"tbl_executionstatus: {e}")

        try:
            jd = db.query(Judgement).filter(Judgement.CaseID == case_id).first()
            jd_fields = {
                "HasAppeal": bool(payload.HasAppeal) if payload.HasAppeal is not None else False,
                "CourtDecision": payload.CourtDecision or None,
                "CourtDecisionDate": str(payload.CourtDecisionDate).strip() if payload.CourtDecisionDate not in (None, "") else None,
                "DeputyGovernorDecision": str(payload.DeputyGovernorDecision).strip() if payload.DeputyGovernorDecision not in (None, "") else None,
                "DateDeputyGovernorDecision": str(payload.DateDeputyGovernorDecision).strip() if payload.DateDeputyGovernorDecision not in (None, "") else None,
                "FinalJudgement": str(payload.FinalJudgement).strip() if payload.FinalJudgement not in (None, "") else None,
                "FinalJudgementDate": str(payload.FinalJudgementDate).strip() if payload.FinalJudgementDate not in (None, "") else None,
                "TheFine": str(payload.TheFine).strip() if payload.TheFine not in (None, "") else None,
                "NonExecutionNumber": str(payload.NonExecutionNumber).strip() if payload.NonExecutionNumber not in (None, "") else None,
                "DepartmentIssueDate": str(payload.DepartmentIssueDate).strip() if payload.DepartmentIssueDate not in (None, "") else None,
                "FelonyNumber": str(payload.FelonyNumber).strip() if payload.FelonyNumber not in (None, "") else None,
                "Notes": payload.JudgementNotes or None,
            }
            if jd:
                for k, v in jd_fields.items():
                    setattr(jd, k, v)
            else:
                db.add(Judgement(CaseID=case_id, **jd_fields))
        except Exception as e:
            raise Exception(f"tbl_judgements: {e}")

        try:
            rc = db.query(Reconciliation).filter(Reconciliation.CaseID == case_id).first()
            rc_fields = {
                "ReconciliationNumber": payload.ReconciliationNumber or None,
                "ReconciliationDate": payload.ReconciliationDate or None,
                "FineAmount": str(payload.FineAmount).strip() if payload.FineAmount not in (None, "") else None,
                "Notes": payload.ReconNotes or None,
            }
            if rc:
                for k, v in rc_fields.items():
                    setattr(rc, k, v)
            else:
                db.add(Reconciliation(CaseID=case_id, **rc_fields))
        except Exception as e:
            raise Exception(f"tbl_reconciliation: {e}")

        try:
            vt = db.query(ViolationType).filter(ViolationType.CaseID == case_id).first()
            if vt:
                vt.ViolationTypeName = payload.ViolationTypeName or None
                vt.ViolationDescription = payload.ViolationDescription or None
            else:
                db.add(
                    ViolationType(
                        CaseID=case_id,
                        ViolationTypeName=payload.ViolationTypeName or None,
                        ViolationDescription=payload.ViolationDescription or None,
                    )
                )
        except Exception as e:
            raise Exception(f"tbl_violationtypes: {e}")

        try:
            db.commit()
        except Exception as e:
            raise Exception(f"db.commit: {e}")

        log_audit(db, user_data.get("sub"), "UPDATE", "tbl_cases", f"تعديل المحضر ID: {case_id}")
        return {"status": "success", "message": "تم تعديل بيانات المحضر بنجاح"}
    except HTTPException:
        raise
    except Exception as e:
        db.rollback()
        return {"status": "error", "message": str(e)}

@app.delete("/api/cases/{case_id}")
def delete_case(case_id: int, user_data: dict = Depends(get_current_user_payload), db: Session = Depends(get_db)):
    if user_data.get("role") not in ["Admin", "Supervisor"]:
        raise HTTPException(status_code=403, detail="غير مسموح - الحذف متاح لمدير النظام والمشرف فقط")
    try:
        existing = db.query(Case).filter(Case.CaseID == case_id).first()
        if not existing:
            return {"status": "error", "message": "السجل غير موجود أو تم حذفه مسبقاً"}
        db.query(ExecutionStatus).filter(ExecutionStatus.CaseID == case_id).delete(synchronize_session=False)
        db.query(Offender).filter(Offender.CaseID == case_id).delete(synchronize_session=False)
        db.query(Location).filter(Location.CaseID == case_id).delete(synchronize_session=False)
        db.query(Judgement).filter(Judgement.CaseID == case_id).delete(synchronize_session=False)
        db.query(Reconciliation).filter(Reconciliation.CaseID == case_id).delete(synchronize_session=False)
        db.query(ViolationType).filter(ViolationType.CaseID == case_id).delete(synchronize_session=False)
        db.query(Archive).filter(Archive.CaseID == case_id).delete(synchronize_session=False)
        db.query(Case).filter(Case.CaseID == case_id).delete(synchronize_session=False)
        db.commit()
        log_audit(db, user_data.get("sub"), "DELETE", "tbl_cases", f"حذف سجل ID: {case_id}")
        return {"status": "success", "message": "تم الحذف بنجاح"}
    except Exception as e:
        db.rollback()
        return {"status": "error", "message": f"تعذر الحذف: {str(e)}"}

DEFAULT_ARCHIVE_DIR = os.path.join(BASE_DIR, "archive_violations") if os.path.exists(r"D:\\") is False else r"D:\Archive_Violations"
ARCHIVE_BASE_DIR = os.getenv("ARCHIVE_BASE_DIR", DEFAULT_ARCHIVE_DIR)

def get_offender_folder_and_prefix(db: Session, case_id: int):
    case = db.query(Case).filter(Case.CaseID == case_id).first()
    offender = db.query(Offender).filter(Offender.CaseID == case_id).first()
    offender_name = (offender.OffenderName if offender and offender.OffenderName else "مخالف_غير_معروف").strip()
    offender_name = "".join([c for c in offender_name if c.isalnum() or c in (' ', '_', '-')]).strip()
    file_prefix = "مستند"
    if case:
        if case.VariableCode and case.VariableCode.strip() and case.VariableCode != "-":
            file_prefix = case.VariableCode.strip()
        elif case.CaseNumber and case.CaseNumber.strip() and case.CaseNumber != "-":
            file_prefix = case.CaseNumber.strip()
    return offender_name, file_prefix

@app.get("/api/cases/{case_id}/archive-files")
def get_case_archive_files(case_id: int, user_data: dict = Depends(get_current_user_payload), db: Session = Depends(get_db)):
    offender_name, file_prefix = get_offender_folder_and_prefix(db, case_id)
    offender_dir = os.path.join(ARCHIVE_BASE_DIR, offender_name)
    found_files = []
    if os.path.exists(offender_dir):
        pattern = os.path.join(offender_dir, f"{file_prefix}_*.*")
        for file_path in glob.glob(pattern):
            rel_path = os.path.join(offender_name, os.path.basename(file_path)).replace("\\", "/")
            if rel_path not in found_files:
                found_files.append(rel_path)
    return {"status": "success", "files": found_files}

@app.get("/api/archive/file/{path:path}")
def serve_archive_file(path: str):
    file_path = os.path.join(ARCHIVE_BASE_DIR, path)
    if os.path.exists(file_path):
        return FileResponse(file_path)
    raise HTTPException(status_code=404, detail="الملف غير موجود على القرص")

@app.get("/api/archive/open-folder/{case_id}")
def open_offender_folder(case_id: int, user_data: dict = Depends(get_current_user_payload), db: Session = Depends(get_db)):
    offender_name, _ = get_offender_folder_and_prefix(db, case_id)
    offender_dir = os.path.join(ARCHIVE_BASE_DIR, offender_name)
    os.makedirs(offender_dir, exist_ok=True)
    return {"status": "info", "message": "فتح مجلدات الويندوز محلياً متاح من النسخة المحلية فقط، ويمكن رفع أو عرض الملفات مباشرة من المتصفح"}

@app.post("/api/cases/{case_id}/archive/upload")
async def upload_archive_file(case_id: int, file: UploadFile = File(...), user_data: dict = Depends(get_current_user_payload), db: Session = Depends(get_db)):
    if user_data.get("role") == "Viewer": raise HTTPException(status_code=403, detail="غير مسموح")
    offender_name, file_prefix = get_offender_folder_and_prefix(db, case_id)
    offender_dir = os.path.join(ARCHIVE_BASE_DIR, offender_name)
    os.makedirs(offender_dir, exist_ok=True)
    ext = os.path.splitext(file.filename)[1]
    safe_filename = f"{file_prefix}_{int(datetime.now().timestamp())}{ext}"
    file_path = os.path.join(offender_dir, safe_filename)
    try:
        contents = await file.read()
        with open(file_path, "wb") as f:
            f.write(contents)
        rel_p = os.path.join(offender_name, safe_filename).replace("\\", "/")
        return {"status": "success", "filename": rel_p}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@app.post("/api/cases/{case_id}/archive/scan")
def scan_and_save_document(case_id: int, user_data: dict = Depends(get_current_user_payload), db: Session = Depends(get_db)):
    if user_data.get("role") == "Viewer": raise HTTPException(status_code=403, detail="غير مسموح")
    return {"status": "error", "message": "المسح الضوئي المباشر (WIA) غير مدعوم على السيرفر السحابي؛ يرجى استخدام زر رفع ملف من الجهاز"}

@app.delete("/api/archive/file/{path:path}")
def delete_archive_file(path: str, user_data: dict = Depends(get_current_user_payload)):
    if user_data.get("role") not in ["Admin", "Supervisor"]: raise HTTPException(status_code=403, detail="غير مسموح")
    file_path = os.path.join(ARCHIVE_BASE_DIR, path)
    if os.path.exists(file_path):
        try:
            os.remove(file_path)
            return {"status": "success", "message": "تم حذف الملف من الأرشيف بنجاح"}
        except Exception as e:
            raise HTTPException(status_code=500, detail=str(e))
    raise HTTPException(status_code=404, detail="الملف غير موجود")

# --- التصدير (Excel & PDF & KML) ---
@app.get("/api/cases/export-excel")
def export_excel(
    q: Optional[str] = "",
    var_code: Optional[str] = "",
    case_no: Optional[str] = "",
    decision_no: Optional[str] = "",
    national_id: Optional[str] = "",
    lat: Optional[str] = "",
    lon: Optional[str] = "",
    offender: Optional[str] = "",
    address: Optional[str] = "",
    v_type: Optional[str] = "",
    verifiable: Optional[str] = "",
    status: Optional[str] = "",
    district: Optional[str] = "",
    vtype: Optional[str] = "",
    year: Optional[str] = "",
    user_data: dict = Depends(get_current_user_payload),
    db: Session = Depends(get_db)
):
    parsed_year = parse_optional_year(year)
    results = build_filtered_cases_query(
        db=db, q=q, var_code=var_code, case_no=case_no, decision_no=decision_no,
        national_id=national_id, lat=lat, lon=lon, offender=offender, address=address,
        v_type=v_type, verifiable=verifiable, status=status, district=district, vtype=vtype, year=parsed_year
    )

    headers = [
        "م", "معرف السجل", "مسلسل", "كود المتغير", "تاريخ المتغير",
        "رقم المحضر", "تاريخ المحضر", "السنة", "رقم الإيقاف", "الرقم الإداري",
        "رقم القرار", "تاريخ القرار", "المساحة", "ملاحظات المحضر", "خط العرض",
        "خط الطول", "اسم المخالف", "الرقم القومي", "عنوان المخالف", "رقم الهاتف",
        "الشارع", "المنطقة / الحي", "العنوان التفصيلي", "حالة التنفيذ", "حالة المتغير",
        "رقم محضر التعذر", "تاريخ التعذر", "الإجراء المتخذ", "تاريخ التنفيذ",
        "نوع المخالفة", "وصف المخالفة"
    ]

    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet(title="تقرير المحاضر والمخالفات")
    ws.views.sheetView[0].rightToLeft = True

    header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    header_font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    even_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    odd_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    thin_border = Border(
        left=Side(style='thin', color='CBD5E1'),
        right=Side(style='thin', color='CBD5E1'),
        top=Side(style='thin', color='CBD5E1'),
        bottom=Side(style='thin', color='CBD5E1')
    )

    header_cells = []
    for h_text in headers:
        c = openpyxl.cell.WriteOnlyCell(ws, value=h_text)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = thin_border
        header_cells.append(c)
    ws.append(header_cells)

    row_font = Font(name="Arial", size=10, color="0F172A")
    col_widths = {idx + 1: max(len(h) + 5, 13) for idx, h in enumerate(headers)}
    col_widths[1] = 7
    col_widths[8] = 10
    col_widths[14] = 30
    col_widths[17] = 26
    col_widths[18] = 20
    col_widths[23] = 32
    col_widths[31] = 30

    for idx, row in enumerate(results, 1):
        nat_id_str = format_clean_id(row.get("NationalID"))
        phone_str = format_clean_id(row.get("Phone"))
        inab_dt = row.get("InabilityReportDate")
        inab_str = inab_dt.isoformat() if hasattr(inab_dt, "isoformat") else (str(inab_dt) if inab_dt else "")
        current_fill = even_fill if idx % 2 == 0 else odd_fill

        row_values = [
            idx,
            row.get("CaseID") or "",
            row.get("SerialNo") or "",
            row.get("VariableCode") or "",
            row.get("VariableDate") or "",
            row.get("CaseNumber") or "",
            row.get("CaseDate") or "",
            row.get("year") or "",
            row.get("StopNumber") or "",
            row.get("AdminNumber") or "",
            row.get("DecisionNumber") or "",
            row.get("DecisionDate") or "",
            row.get("AreaSize") or "",
            row.get("Notes") or "",
            row.get("Latitude") or "",
            row.get("Longitude") or "",
            row.get("OffenderName") or "",
            nat_id_str,
            row.get("OffenderAddress") or "",
            phone_str,
            row.get("StreetName") or "",
            row.get("DistrictName") or "",
            row.get("FullAddress") or "",
            row.get("ExecutionStatusName") or "",
            row.get("VerifiableState") or "",
            row.get("InabilityReportNumber") or "",
            inab_str,
            row.get("procedure") or "",
            row.get("ExecutionDate") or "",
            row.get("ViolationTypeName") or "",
            row.get("ViolationDescription") or ""
        ]

        row_cells = []
        for col_idx, val in enumerate(row_values, 1):
            c = openpyxl.cell.WriteOnlyCell(ws, value=val)
            c.font = row_font
            c.fill = current_fill
            c.border = thin_border
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=(col_idx in (14, 17, 19, 23, 31)))
            if headers[col_idx - 1] in ["الرقم القومي", "رقم الهاتف"]:
                c.number_format = '@'
            if idx <= 200:
                val_len = len(str(val or '')) + 4
                if val_len > col_widths[col_idx]:
                    col_widths[col_idx] = min(val_len, 45)
            row_cells.append(c)
        ws.append(row_cells)

    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    filename = f"Sovereign_Violations_Report_{datetime.now().strftime('%Y-%m-%d')}.xlsx"
    headers_res = {
        "Content-Disposition": f'attachment; filename="{filename}"; filename*=UTF-8\'\'{filename}',
        "X-Content-Type-Options": "nosniff",
        "Cache-Control": "no-store"
    }
    return StreamingResponse(output, headers=headers_res, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.get("/api/cases/export-pdf")
def export_pdf(
    q: Optional[str] = "",
    var_code: Optional[str] = "",
    case_no: Optional[str] = "",
    decision_no: Optional[str] = "",
    national_id: Optional[str] = "",
    lat: Optional[str] = "",
    lon: Optional[str] = "",
    offender: Optional[str] = "",
    address: Optional[str] = "",
    v_type: Optional[str] = "",
    verifiable: Optional[str] = "",
    status: Optional[str] = "",
    district: Optional[str] = "",
    vtype: Optional[str] = "",
    year: Optional[str] = "",
    user_data: dict = Depends(get_current_user_payload),
    db: Session = Depends(get_db)
):
    parsed_year = parse_optional_year(year)
    results = build_filtered_cases_query(
        db=db, q=q, var_code=var_code, case_no=case_no, decision_no=decision_no,
        national_id=national_id, lat=lat, lon=lon, offender=offender, address=address,
        v_type=v_type, verifiable=verifiable, status=status, district=district, vtype=vtype, year=parsed_year
    )

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=landscape(A4), rightMargin=18, leftMargin=18, topMargin=20, bottomMargin=20)
    story = []

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle('ArabicTitle', parent=styles['Heading1'], fontName=ARABIC_FONT_NAME, alignment=1, fontSize=15, leading=21, textColor=colors.HexColor('#0F172A'))
    subtitle_style = ParagraphStyle('ArabicSubtitle', parent=styles['Normal'], fontName=ARABIC_FONT_NAME, alignment=1, fontSize=9, leading=13, textColor=colors.HexColor('#475569'))
    cell_style = ParagraphStyle('ArabicCell', fontName=ARABIC_FONT_NAME, alignment=1, fontSize=8.5, leading=11.5, textColor=colors.HexColor('#1E293B'))
    header_style = ParagraphStyle('ArabicHeader', fontName=ARABIC_FONT_NAME, alignment=1, fontSize=9, leading=12, textColor=colors.whitesmoke)

    story.append(Paragraph(ar_text("تقرير المحاضر والمخالفات - المنظومة السيادية المؤمنة"), title_style))
    story.append(Paragraph(ar_text(f"تاريخ الإصدار: {datetime.now().strftime('%Y-%m-%d %H:%M')}"), subtitle_style))
    story.append(Spacer(1, 12))

    raw_headers = ["حالة التنفيذ", "السنة", "رقم القرار", "العنوان", "اسم المخالف", "رقم المحضر", "كود المتغير", "#"]
    headers = [Paragraph(ar_text(h), header_style) for h in raw_headers]

    table_data = [headers]

    for idx, row in enumerate(results, 1):
        address_text = (row.get("FullAddress") or row.get("OffenderAddress") or '-')
        row_cells = [
            Paragraph(ar_text(row.get("ExecutionStatusName") or 'تنفيذ جزئي'), cell_style),
            Paragraph(ar_text(str(row.get("year")) if row.get("year") else '-'), cell_style),
            Paragraph(ar_text(row.get("DecisionNumber") or '-'), cell_style),
            Paragraph(ar_text(address_text), cell_style),
            Paragraph(ar_text(row.get("OffenderName") or 'غير مسجل'), cell_style),
            Paragraph(ar_text(row.get("CaseNumber") or '-'), cell_style),
            Paragraph(ar_text(row.get("VariableCode") or '-'), cell_style),
            Paragraph(ar_text(str(idx)), cell_style)
        ]
        table_data.append(row_cells)

    t = Table(table_data, colWidths=[92, 48, 82, 232, 152, 85, 85, 32], repeatRows=1)
    t.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#0F172A')),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 7),
        ('TOPPADDING', (0, 0), (-1, 0), 7),
        ('LEFTPADDING', (0, 0), (-1, -1), 5),
        ('RIGHTPADDING', (0, 0), (-1, -1), 5),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.HexColor('#FFFFFF'), colors.HexColor('#F8FAFC')]),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CBD5E1')),
    ]))

    story.append(t)
    doc.build(story)
    buffer.seek(0)
    filename = f"Sovereign_Violations_Report_{datetime.now().strftime('%Y-%m-%d')}.pdf"
    headers_res = {
        "Content-Disposition": f'attachment; filename="{filename}"; filename*=UTF-8\'\'{filename}',
        "X-Content-Type-Options": "nosniff",
        "Cache-Control": "no-store"
    }
    return StreamingResponse(buffer, headers=headers_res, media_type="application/pdf")

@app.get("/api/cases/export-kml")
def export_kml(
    q: Optional[str] = "",
    var_code: Optional[str] = "",
    case_no: Optional[str] = "",
    decision_no: Optional[str] = "",
    national_id: Optional[str] = "",
    lat: Optional[str] = "",
    lon: Optional[str] = "",
    offender: Optional[str] = "",
    address: Optional[str] = "",
    v_type: Optional[str] = "",
    verifiable: Optional[str] = "",
    status: Optional[str] = "",
    district: Optional[str] = "",
    vtype: Optional[str] = "",
    year: Optional[str] = "",
    user_data: dict = Depends(get_current_user_payload),
    db: Session = Depends(get_db)
):
    parsed_year = parse_optional_year(year)
    results = build_filtered_cases_query(
        db=db, q=q, var_code=var_code, case_no=case_no, decision_no=decision_no,
        national_id=national_id, lat=lat, lon=lon, offender=offender, address=address,
        v_type=v_type, verifiable=verifiable, status=status, district=district, vtype=vtype, year=parsed_year
    )
    kml_items = []
    for row in results:
        if row.get("Latitude") and row.get("Longitude"):
            try:
                lat_val, lon_val = float(row.get("Latitude")), float(row.get("Longitude"))
                if math.isnan(lat_val) or math.isnan(lon_val):
                    continue
                name = f"مخالفة: {row.get('OffenderName') or 'غير مسجل'} - محضر: {row.get('CaseNumber') or '-'}"
                kml_items.append(f"""<Placemark><name><![CDATA[{name}]]></name><Point><coordinates>{lon_val},{lat_val},0</coordinates></Point></Placemark>""")
            except Exception:
                continue
    kml_content = f"""<?xml version="1.0" encoding="UTF-8"?><kml xmlns="http://www.opengis.net/kml/2.2"><Document><name>مخالفات المنظومة السيادية</name>{''.join(kml_items)}</Document></kml>"""
    response = Response(content=kml_content, media_type="application/vnd.google-earth.kml+xml")
    kml_filename = f"Sovereign_Violations_{datetime.now().strftime('%Y-%m-%d')}.kml"
    response.headers["Content-Disposition"] = f'attachment; filename="{kml_filename}"; filename*=UTF-8\'\'{kml_filename}'
    response.headers["X-Content-Type-Options"] = "nosniff"
    return response

# --- الواجهة الأمامية الشاملة برؤية بصرية فائقة وخريطة موسعة ودبابيس احترافية ---
@app.get("/", response_class=HTMLResponse)
def serve_dashboard():
    return """
<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>نظام إدارة المحاضر - المنظومة السيادية المؤمنة (JWT & RBAC)</title>
    <script src="https://cdn.tailwindcss.com"></script>
    <link href="https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700;800;900&display=swap" rel="stylesheet">
    <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css">
    <script defer src="/static/alpine.min.js"></script>
    <script src="/static/chart.umd.min.js"></script>

    <!-- تحميل مكتبة Leaflet محلياً أولاً مع احتياطي تلقائي من CDN وتجميع الدبابيس -->
    <link rel="stylesheet" href="/static/leaflet.css" onerror="this.onerror=null;this.href='https://unpkg.com/leaflet@1.9.4/dist/leaflet.css';" />
    <script src="/static/leaflet.js" onerror="var s=document.createElement('script');s.src='https://unpkg.com/leaflet@1.9.4/dist/leaflet.js';document.head.appendChild(s);"></script>
    <link rel="stylesheet" href="https://unpkg.com/leaflet.markercluster@1.5.3/dist/MarkerCluster.css" />
    <link rel="stylesheet" href="https://unpkg.com/leaflet.markercluster@1.5.3/dist/MarkerCluster.Default.css" />
    <script src="https://unpkg.com/leaflet.markercluster@1.5.3/dist/leaflet.markercluster.js"></script>

    <style>
        body {
            font-family: 'Cairo', 'Segoe UI', Tahoma, Arial, sans-serif !important;
            background-image:
                radial-gradient(at 12% 8%, rgba(37, 99, 235, 0.11) 0px, transparent 48%),
                radial-gradient(at 88% 12%, rgba(16, 185, 129, 0.08) 0px, transparent 45%);
        }
        #map {
            height: 440px;
            width: 100%;
            border-radius: 1rem;
            z-index: 10;
            box-shadow: inset 0 0 0 1px rgba(148, 163, 184, 0.14);
        }
        .leaflet-container {
            font-family: 'Cairo', 'Segoe UI', Tahoma, Arial, sans-serif !important;
            background: #060b16 !important;
        }
        .clean-pin-marker {
            background: transparent !important;
            border: none !important;
        }
        .clean-pin-box {
            position: relative;
            width: 30px;
            height: 40px;
            display: flex;
            align-items: flex-start;
            justify-content: center;
            transition: transform 0.16s ease, filter 0.16s ease;
            filter: drop-shadow(0 4px 6px rgba(2, 6, 23, 0.55));
            transform-origin: 14px 36px;
        }
        .clean-pin-box:hover,
        .clean-pin-box.is-active {
            transform: scale(1.2) translateY(-2px);
            filter: drop-shadow(0 8px 14px rgba(14, 165, 233, 0.55));
        }
        .sovereign-cluster {
            background: linear-gradient(145deg, rgba(15, 23, 42, 0.96), rgba(30, 41, 59, 0.94));
            border: 2px solid rgba(56, 189, 248, 0.85);
            color: #f8fafc;
            border-radius: 9999px;
            display: flex;
            align-items: center;
            justify-content: center;
            font-weight: 800;
            font-size: 12px;
            box-shadow: 0 6px 16px rgba(2, 6, 23, 0.6), 0 0 0 3px rgba(56, 189, 248, 0.2);
            transition: transform 0.16s ease;
        }
        .sovereign-cluster:hover {
            transform: scale(1.08);
        }
        .leaflet-popup-content-wrapper {
            background: rgba(15, 23, 42, 0.98);
            backdrop-filter: blur(12px);
            color: #f8fafc;
            border: 1px solid rgba(148, 163, 184, 0.25);
            border-radius: 14px;
            font-family: 'Cairo', sans-serif;
            direction: rtl;
            text-align: right;
            box-shadow: 0 18px 36px rgba(0, 0, 0, 0.65);
        }
        .leaflet-popup-tip { background: rgba(15, 23, 42, 0.98); border: 1px solid rgba(148, 163, 184, 0.25); }
        .leaflet-container a.leaflet-popup-close-button { color: #94a3b8; }
        .leaflet-container a.leaflet-popup-close-button:hover { color: #ffffff; }
        select.compact-filter-select {
            max-width: 100%;
            width: 100%;
            text-overflow: ellipsis;
            white-space: nowrap;
            overflow: hidden;
        }
        [x-cloak] { display: none !important; }
    </style>
</head>
<body class="bg-slate-950 text-slate-100 font-sans antialiased select-text" x-data="appData()">

    <!-- شاشة تسجيل الدخول السيادية -->
    <div x-show="!isLoggedIn" class="fixed inset-0 bg-slate-950/95 backdrop-blur-md z-50 flex items-center justify-center p-4">
        <div class="bg-slate-900/95 border border-slate-800/90 w-full max-w-md p-8 rounded-3xl shadow-2xl space-y-6">
            <div class="text-center space-y-2">
                <div class="bg-gradient-to-br from-blue-600/20 to-indigo-600/20 text-blue-400 w-16 h-16 mx-auto rounded-2xl flex items-center justify-center border border-blue-500/30 text-2xl shadow-inner"><i class="fa-solid fa-shield-halved"></i></div>
                <h2 class="text-xl font-black text-white">البوابة السيادية المؤمنة</h2>
                <p class="text-xs text-slate-400">أدخل بيانات الاعتماد الرسمية للمتابعة</p>
            </div>
            <form @submit.prevent="login()" autocomplete="off" class="space-y-4">
                <div>
                    <label class="block text-xs text-slate-400 mb-1">اسم المستخدم</label>
                    <input type="text" x-model="loginForm.username" required autocomplete="off" placeholder="أدخل اسم المستخدم" class="w-full bg-slate-950 border border-slate-700/80 rounded-xl px-4 py-3 text-sm text-white outline-none focus:border-blue-500 transition">
                </div>
                <div>
                    <label class="block text-xs text-slate-400 mb-1">كلمة المرور</label>
                    <input type="password" x-model="loginForm.password" required autocomplete="new-password" placeholder="••••••••" class="w-full bg-slate-950 border border-slate-700/80 rounded-xl px-4 py-3 text-sm text-white outline-none focus:border-blue-500 transition">
                </div>
                <button type="submit" class="w-full bg-gradient-to-l from-blue-600 to-indigo-600 hover:from-blue-500 hover:to-indigo-500 text-white py-3 rounded-xl font-bold text-sm shadow-lg transition cursor-pointer">مصادقة ودخول آمن</button>
            </form>
            <div class="text-center text-xs text-slate-500 font-mono">حماية متطورة بنظام الرموز المشفرة (JWT)</div>
        </div>
    </div>

    <!-- Header السيادي -->
    <header class="bg-slate-900/85 backdrop-blur-xl border-b border-slate-800/90 px-6 py-4 flex flex-col lg:flex-row justify-between items-center gap-4 shadow-xl sticky top-0 z-40">
        <div class="flex items-center gap-3 w-full lg:w-auto justify-between lg:justify-start">
            <div class="flex items-center gap-3">
                <div class="bg-gradient-to-br from-blue-600 to-indigo-700 p-2.5 rounded-xl shadow-md shadow-blue-950/60 text-white"><i class="fa-solid fa-building-shield text-xl"></i></div>
                <div>
                    <h1 class="text-base sm:text-lg font-extrabold tracking-wide text-white">نظام إدارة المحاضر والمخالفات (المنظومة السيادية المؤمنة)</h1>
                    <p class="text-xs text-slate-400">المستخدم النشط: <span class="text-emerald-400 font-bold" x-text="currentUser"></span> (<span class="text-amber-400" x-text="currentRole"></span>)</p>
                </div>
            </div>
        </div>

        <div class="flex items-center gap-2.5 flex-wrap justify-end w-full lg:w-auto">
            <button @click="openModal()" class="bg-gradient-to-l from-blue-600 to-indigo-600 hover:from-blue-500 hover:to-indigo-500 px-4 py-2 rounded-xl text-xs sm:text-sm font-bold transition flex items-center gap-2 shadow cursor-pointer text-white"><i class="fa-solid fa-plus"></i> إضافة محضر</button>
            
            <button @click="loadData(currentPage); loadStats();" class="bg-emerald-600 hover:bg-emerald-500 px-4 py-2 rounded-xl text-sm font-semibold shadow cursor-pointer flex items-center gap-2 text-white transition">
                <svg xmlns="http://www.w3.org/2000/svg" class="h-4 w-4" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                    <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M4 4v5h.582m15.356 2A8.001 8.001 0 004.582 9m0 0H9m11 11v-5h-.581m0 0a8.003 8.003 0 01-15.357-2m15.357 2H15" />
                </svg>
                <span>تحديث البيانات</span>
            </button>

            <template x-if="currentRole === 'Admin'">
                <div class="flex items-center gap-2">
                    <button @click="openBackupModal()" class="bg-emerald-600/15 hover:bg-emerald-600 text-emerald-300 hover:text-white px-3.5 py-2 rounded-xl text-xs sm:text-sm font-semibold transition border border-emerald-500/30 flex items-center gap-1.5 cursor-pointer shadow"><i class="fa-solid fa-database"></i> النسخة الاحتياطية</button>
                    <button @click="openUsersModal()" class="bg-indigo-600/15 hover:bg-indigo-600 text-indigo-300 hover:text-white px-3.5 py-2 rounded-xl text-xs sm:text-sm font-semibold transition border border-indigo-500/30 flex items-center gap-1.5 cursor-pointer shadow"><i class="fa-solid fa-users-gear"></i> إدارة المستخدمين</button>
                    <button @click="openAuditModal()" class="bg-purple-600/15 hover:bg-purple-600 text-purple-300 hover:text-white px-3.5 py-2 rounded-xl text-xs sm:text-sm font-semibold transition border border-purple-500/30 flex items-center gap-1.5 cursor-pointer shadow"><i class="fa-solid fa-user-shield"></i> سجل التدقيق</button>
                </div>
            </template>
            
            <div class="flex items-center gap-1.5 bg-slate-950/80 p-1 rounded-xl border border-slate-800/90">
                <button @click="exportToExcel()" :disabled="isExporting" class="bg-emerald-600/15 hover:bg-emerald-600 disabled:opacity-50 text-emerald-300 hover:text-white px-3 py-1.5 rounded-lg text-xs font-semibold transition flex items-center gap-1.5 cursor-pointer"><i class="fa-solid fa-file-excel"></i> إكسل</button>
                <button @click="exportToPDF()" :disabled="isExporting" class="bg-amber-600/15 hover:bg-amber-600 disabled:opacity-50 text-amber-300 hover:text-white px-3 py-1.5 rounded-lg text-xs font-semibold transition flex items-center gap-1.5 cursor-pointer"><i class="fa-solid fa-file-pdf"></i> PDF</button>
                <button @click="printFilteredReport()" :disabled="isExporting" class="bg-cyan-600/15 hover:bg-cyan-600 disabled:opacity-50 text-cyan-300 hover:text-white px-3 py-1.5 rounded-lg text-xs font-semibold transition flex items-center gap-1.5 cursor-pointer"><i class="fa-solid fa-print"></i> طباعة</button>
                <button @click="exportToKML()" :disabled="isExporting" class="bg-indigo-600/15 hover:bg-indigo-600 disabled:opacity-50 text-indigo-300 hover:text-white px-3 py-1.5 rounded-lg text-xs font-semibold transition flex items-center gap-1.5 cursor-pointer"><i class="fa-solid fa-globe"></i> KML</button>
            </div>

            <button @click="logout()" class="bg-rose-600/15 hover:bg-rose-600 text-rose-300 hover:text-white px-3.5 py-2 rounded-xl text-xs sm:text-sm font-semibold transition border border-rose-500/30 flex items-center gap-1.5 cursor-pointer shadow"><i class="fa-solid fa-right-from-bracket"></i> خروج آمن</button>
        </div>
    </header>

    <main class="p-6 max-w-[1780px] mx-auto space-y-6">
        <!-- الإحصائيات -->
        <div class="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-4">
            <div class="bg-slate-900/90 backdrop-blur-sm p-4 rounded-2xl border border-slate-800/90 shadow-lg flex items-center justify-between hover:border-blue-500/35 transition">
                <div><p class="text-xs text-slate-400">إجمالي السجلات (PostgreSQL)</p><h3 class="text-2xl font-black text-blue-400 mt-1" x-text="stats.total_cases ? stats.total_cases.toLocaleString() : '0'"></h3></div>
                <div class="bg-blue-600/15 text-blue-400 p-3 rounded-xl border border-blue-500/25"><i class="fa-solid fa-database text-xl"></i></div>
            </div>
            <div class="bg-slate-900/90 backdrop-blur-sm p-4 rounded-2xl border border-slate-800/90 shadow-lg flex items-center justify-between hover:border-emerald-500/35 transition">
                <div><p class="text-xs text-slate-400">النتائج المفلترة</p><h3 class="text-2xl font-black text-emerald-400 mt-1" x-text="totalRecords.toLocaleString()"></h3></div>
                <div class="bg-emerald-600/15 text-emerald-400 p-3 rounded-xl border border-emerald-500/25"><i class="fa-solid fa-filter-circle-dollar text-xl"></i></div>
            </div>
            <div class="bg-slate-900/90 backdrop-blur-sm p-4 rounded-2xl border border-slate-800/90 shadow-lg flex items-center justify-between hover:border-amber-500/35 transition">
                <div><p class="text-xs text-slate-400">الحالة النشطة</p><h3 class="text-base font-bold text-amber-400 mt-1" x-text="statusFilter ? statusFilter : 'الكل'"></h3></div>
                <div class="bg-amber-600/15 text-amber-400 p-3 rounded-xl border border-amber-500/25"><i class="fa-solid fa-bars-progress text-xl"></i></div>
            </div>
            <div class="bg-slate-900/90 backdrop-blur-sm p-4 rounded-2xl border border-slate-800/90 shadow-lg flex items-center justify-between hover:border-purple-500/35 transition">
                <div><p class="text-xs text-slate-400">السجلات المكودة</p><h3 class="text-2xl font-black text-purple-400 mt-1" x-text="stats.variable_coded_count ? stats.variable_coded_count.toLocaleString() : '0'"></h3></div>
                <div class="bg-purple-600/15 text-purple-400 p-3 rounded-xl border border-purple-500/25"><i class="fa-solid fa-barcode text-xl"></i></div>
            </div>
        </div>

        <!-- الخريطة الموسعة الفائقة وكرت الرسم البياني المدمج المتناسق -->
        <div class="grid grid-cols-1 lg:grid-cols-12 gap-6 items-stretch">
            <div class="bg-slate-900/90 backdrop-blur-sm p-4 rounded-2xl border border-slate-800/90 shadow-xl lg:col-span-4 flex flex-col justify-between min-w-0">
                <div class="flex justify-between items-center mb-1">
                    <div>
                        <h3 class="text-sm font-extrabold text-slate-100 flex items-center gap-1.5"><i class="fa-solid fa-chart-pie text-blue-400"></i> حالات التنفيذ التفاعلي</h3>
                        <p class="text-[11px] text-slate-400 mt-0.5">انقر على شريحة لتصفية الخريطة والجدول</p>
                    </div>
                    <button x-show="statusFilter" @click="statusFilter=''; selectedCaseId=null; shouldAutoFitMap=true; loadData(1);" class="text-[11px] bg-rose-500/15 hover:bg-rose-500/25 text-rose-300 px-2.5 py-1 rounded-lg border border-rose-500/30 transition cursor-pointer">إلغاء الفلتر</button>
                </div>
                <div class="relative w-full h-[355px] flex justify-center items-center"><canvas id="statusChart"></canvas></div>
            </div>

            <div class="bg-slate-900/90 backdrop-blur-sm p-5 rounded-2xl border border-slate-800/90 shadow-xl lg:col-span-8 flex flex-col justify-between min-w-0">
                <div class="flex justify-between items-center mb-2.5 flex-wrap gap-2">
                    <div class="flex items-center gap-2.5 flex-wrap">
                        <h3 class="text-sm font-extrabold text-slate-100 flex items-center gap-1.5"><i class="fa-solid fa-location-dot text-rose-400"></i> الخريطة الجغرافية التفاعلية</h3>
                        <span class="bg-slate-950/90 border border-slate-700/80 text-emerald-300 px-2.5 py-0.5 rounded-full text-[11px] font-mono" x-text="'دبابيس نشطة: ' + activeMapPinsCount"></span>
                        <span x-show="measureDistanceText" class="bg-sky-950/90 border border-sky-500/40 text-sky-300 px-2.5 py-0.5 rounded-full text-[11px] font-mono" x-text="measureDistanceText"></span>
                    </div>
                    <div class="flex gap-1.5 items-center flex-wrap">
                        <button @click="toggleMeasureMode()" :class="measureMode ? 'bg-sky-600 text-white shadow' : 'bg-slate-800/90 hover:bg-slate-700 text-slate-200 border border-slate-700/80'" class="px-2.5 py-1 rounded-lg text-xs font-bold transition cursor-pointer" title="قياس مسافة بين نقطتين على الخريطة"><i class="fa-solid fa-ruler"></i> قياس</button>
                        <button x-show="measurePoints.length > 0" @click="clearMeasurement()" class="bg-rose-600/20 hover:bg-rose-600 text-rose-300 hover:text-white px-2 py-1 rounded-lg text-xs font-bold transition cursor-pointer border border-rose-500/30" title="مسح القياس"><i class="fa-solid fa-xmark"></i></button>
                        <button @click="fitAllVisiblePins()" class="bg-slate-800/90 hover:bg-slate-700 text-slate-200 px-2.5 py-1 rounded-lg text-xs font-bold transition cursor-pointer border border-slate-700/80" title="توسيط الدبابيس الظاهرة">توسيط 🎯</button>
                        <button @click="switchMapLayer('satellite')" :class="{'bg-emerald-600 text-white shadow': currentLayer==='satellite', 'bg-slate-800/90 text-slate-300 border border-slate-700/80': currentLayer!=='satellite'}" class="px-2.5 py-1 rounded-lg text-xs font-bold transition cursor-pointer">أقمار صناعية 🛰️</button>
                        <button @click="switchMapLayer('hybrid')" :class="{'bg-teal-600 text-white shadow': currentLayer==='hybrid', 'bg-slate-800/90 text-slate-300 border border-slate-700/80': currentLayer!=='hybrid'}" class="px-2.5 py-1 rounded-lg text-xs font-bold transition cursor-pointer">هجين 🏷️</button>
                        <button @click="switchMapLayer('streets')" :class="{'bg-blue-600 text-white shadow': currentLayer==='streets', 'bg-slate-800/90 text-slate-300 border border-slate-700/80': currentLayer!=='streets'}" class="px-2.5 py-1 rounded-lg text-xs font-bold transition cursor-pointer">شوارع 🗺️</button>
                    </div>
                </div>

                <!-- شريط انتقال سريع للإحداثيات -->
                <div class="flex items-center gap-2 mb-2.5 flex-wrap bg-slate-950/75 p-2 rounded-xl border border-slate-800/80">
                    <span class="text-[11px] text-slate-400 font-bold px-1"><i class="fa-solid fa-compass text-sky-400"></i> انتقال سريع:</span>
                    <input type="text" autocomplete="off" x-model="jumpCoordsInput" @keydown.enter.prevent="jumpToCoordinates()" placeholder="مثال: 31.489788, 30.466545" class="flex-1 min-w-[200px] bg-slate-900 border border-slate-800 focus:border-sky-500 rounded-lg px-3 py-1 text-xs text-white font-mono outline-none">
                    <button type="button" @click="jumpToCoordinates()" class="bg-sky-600/20 hover:bg-sky-600 text-sky-300 hover:text-white px-3 py-1 rounded-lg text-xs font-bold border border-sky-500/30 transition cursor-pointer">اذهب للموقع</button>
                </div>

                <div id="map" class="relative bg-slate-950 border border-slate-800 flex items-center justify-center">
                    <div x-show="mapOfflineNotice" class="absolute bottom-2 right-2 z-[500] bg-slate-900/95 border border-amber-500/40 text-amber-300 px-3 py-1.5 rounded-lg text-[11px] pointer-events-none">
                        وضع بدون إنترنت: بلاطات الخريطة تتطلب اتصالاً بالإنترنت، بينما الدبابيس والإحداثيات والبحث والتصدير تعمل محلياً.
                    </div>
                </div>

                <!-- مفتاح ألوان الدبابيس -->
                <div class="flex items-center justify-between flex-wrap gap-3 mt-2.5 pt-2 border-t border-slate-800/80 text-[11px] text-slate-300">
                    <div class="flex items-center gap-4 flex-wrap">
                        <span class="flex items-center gap-1.5"><span class="w-2.5 h-2.5 rounded-full bg-emerald-400 inline-block shadow-sm"></span> تنفيذ كلي / تم التنفيذ</span>
                        <span class="flex items-center gap-1.5"><span class="w-2.5 h-2.5 rounded-full bg-sky-400 inline-block shadow-sm"></span> تنفيذ جزئي</span>
                        <span class="flex items-center gap-1.5"><span class="w-2.5 h-2.5 rounded-full bg-amber-400 inline-block shadow-sm"></span> موقوف / قيد المراجعة / تصالح</span>
                        <span class="flex items-center gap-1.5"><span class="w-2.5 h-2.5 rounded-full bg-rose-400 inline-block shadow-sm"></span> لم يتم التنفيذ / مغلق / متعذر</span>
                    </div>
                    <span class="text-slate-400 font-mono" x-text="mapCursorCoords"></span>
                </div>
            </div>
        </div>

        <!-- أدوات البحث المتقدم الشاملة -->
        <div class="bg-slate-900/90 backdrop-blur-sm p-4 rounded-2xl border border-slate-800/90 space-y-3.5 shadow-lg">
            <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
                <div class="min-w-0">
                    <label class="block text-[11px] text-amber-400 mb-1 font-bold">بحث دقيق: كود المتغير</label>
                    <input type="text" readonly @focus="$event.target.removeAttribute('readonly')" autocomplete="new-password" name="filter_var_code_x" x-model="searchVarCode" @input.debounce.300ms="shouldAutoFitMap=true; loadData(1)" placeholder="بحث دقيق بكود المتغير..." class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2 text-xs outline-none focus:border-blue-500 text-white font-mono">
                </div>
                <div class="min-w-0">
                    <label class="block text-[11px] text-blue-400 mb-1 font-bold">بحث دقيق: رقم المحضر</label>
                    <input type="text" readonly @focus="$event.target.removeAttribute('readonly')" autocomplete="new-password" name="filter_case_no_x" x-model="searchCaseNo" @input.debounce.300ms="shouldAutoFitMap=true; loadData(1)" placeholder="بحث دقيق برقم المحضر..." class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2 text-xs outline-none focus:border-blue-500 text-white font-mono">
                </div>
                <div class="min-w-0">
                    <label class="block text-[11px] text-purple-400 mb-1 font-bold">بحث دقيق: قرار المحافظ</label>
                    <input type="text" readonly @focus="$event.target.removeAttribute('readonly')" autocomplete="new-password" name="filter_decision_no_x" x-model="searchDecisionNo" @input.debounce.300ms="shouldAutoFitMap=true; loadData(1)" placeholder="بحث برقم قرار المحافظ..." class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2 text-xs outline-none focus:border-blue-500 text-white font-mono">
                </div>
                <div class="min-w-0">
                    <label class="block text-[11px] text-indigo-400 mb-1 font-bold">بحث دقيق: الرقم القومي للمخالف</label>
                    <input type="text" readonly @focus="$event.target.removeAttribute('readonly')" autocomplete="new-password" name="filter_national_id_x" x-model="searchNationalID" @input.debounce.300ms="shouldAutoFitMap=true; loadData(1)" placeholder="بحث دقيق بالرقم القومي..." class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2 text-xs outline-none focus:border-blue-500 text-white font-mono">
                </div>
            </div>

            <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
                <div class="min-w-0">
                    <label class="block text-[11px] text-emerald-400 mb-1 font-bold">حالة المتغير</label>
                    <select x-model="verifiableFilter" @change="shouldAutoFitMap=true; loadData(1)" class="compact-filter-select bg-slate-950 border border-slate-800 rounded-xl px-3 py-2 text-xs outline-none focus:border-emerald-500 text-slate-200 cursor-pointer">
                        <option value="">جميع حالات المتغير</option>
                        <option value="تم الرفع">تم الرفع</option>
                        <option value="لم يتم الرفع">لم يتم الرفع</option>
                        <option value="محضر تعذر">محضر تعذر</option>
                    </select>
                </div>
                <div class="min-w-0">
                    <label class="block text-[11px] text-cyan-400 mb-1 font-bold">حالة التنفيذ</label>
                    <select x-model="statusFilter" @change="shouldAutoFitMap=true; loadData(1)" class="compact-filter-select bg-slate-950 border border-slate-800 rounded-xl px-3 py-2 text-xs outline-none focus:border-blue-500 text-slate-200 cursor-pointer">
                        <option value="">جميع حالات التنفيذ</option>
                        <option value="تنفيذ جزئي">تنفيذ جزئي</option>
                        <option value="تنفيذ كلي">تنفيذ كلي</option>
                        <option value="موقوف">موقوف</option>
                        <option value="قيد المراجعة">قيد المراجعة</option>
                        <option value="تم التنفيذ">تم التنفيذ</option>
                        <option value="لم يتم التنفيذ">لم يتم التنفيذ</option>
                        <option value="مأهول">مأهول</option>
                        <option value="دراسة امنية">دراسة امنية</option>
                        <option value="طلب تصالح">طلب تصالح</option>
                    </select>
                </div>
                <div class="min-w-0">
                    <label class="block text-[11px] text-orange-400 mb-1 font-bold">نوع المخالفة</label>
                    <select x-model="vtypeFilter" @change="shouldAutoFitMap=true; loadData(1)" class="compact-filter-select bg-slate-950 border border-slate-800 rounded-xl px-3 py-2 text-xs outline-none focus:border-blue-500 text-slate-200 cursor-pointer">
                        <option value="">جميع أنواع المخالفات</option>
                        <template x-for="vt in defaultViolationTypes" :key="vt">
                            <option :value="vt" x-text="vt.length > 42 ? vt.slice(0, 42) + '...' : vt"></option>
                        </template>
                    </select>
                </div>
                <div class="min-w-0">
                    <label class="block text-[11px] text-teal-400 mb-1 font-bold">المناطق والأحياء</label>
                    <select x-model="districtFilter" @change="shouldAutoFitMap=true; loadData(1)" class="compact-filter-select bg-slate-950 border border-slate-800 rounded-xl px-3 py-2 text-xs outline-none focus:border-blue-500 text-slate-200 cursor-pointer">
                        <option value="">جميع المناطق والأحياء</option>
                        <template x-for="d in defaultDistricts" :key="d">
                            <option :value="d" x-text="d"></option>
                        </template>
                    </select>
                </div>
            </div>

            <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
                <input type="text" readonly @focus="$event.target.removeAttribute('readonly')" autocomplete="new-password" name="filter_offender_x" x-model="searchOffender" @input.debounce.300ms="shouldAutoFitMap=true; loadData(1)" placeholder="ابحث باسم المخالف..." class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2 text-xs outline-none focus:border-blue-500 text-white">
                <input type="text" readonly @focus="$event.target.removeAttribute('readonly')" autocomplete="new-password" name="filter_address_x" x-model="searchAddress" @input.debounce.300ms="shouldAutoFitMap=true; loadData(1)" placeholder="ابحث بالعنوان أو الشارع..." class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2 text-xs outline-none focus:border-blue-500 text-white">
                <input type="text" readonly @focus="$event.target.removeAttribute('readonly')" autocomplete="new-password" name="filter_lat_x" x-model="searchLat" @input.debounce.300ms="shouldAutoFitMap=true; loadData(1)" placeholder="خط العرض (Latitude)..." class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2 text-xs outline-none focus:border-blue-500 text-white font-mono">
                <input type="text" readonly @focus="$event.target.removeAttribute('readonly')" autocomplete="new-password" name="filter_lon_x" x-model="searchLon" @input.debounce.300ms="shouldAutoFitMap=true; loadData(1)" placeholder="خط الطول (Longitude)..." class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2 text-xs outline-none focus:border-blue-500 text-white font-mono">
            </div>

            <div class="flex flex-wrap gap-3 items-center justify-between pt-2.5 border-t border-slate-800/80">
                <div class="relative flex-1 min-w-[280px]">
                    <span class="absolute inset-y-0 right-0 flex items-center pr-3 text-slate-400"><i class="fa-solid fa-magnifying-glass"></i></span>
                    <input type="text" readonly @focus="$event.target.removeAttribute('readonly')" autocomplete="new-password" name="filter_global_q_x" x-model="searchQuery" @input.debounce.300ms="shouldAutoFitMap=true; loadData(1)" placeholder="بحث عام سريع في كافة الحقول..." class="w-full bg-slate-950 border border-slate-800 rounded-xl pr-10 pl-4 py-2 text-xs outline-none focus:border-blue-500 transition text-white">
                </div>
                <div class="flex items-center gap-2">
                    <input type="text" readonly @focus="$event.target.removeAttribute('readonly')" inputmode="numeric" pattern="[0-9]*" name="filter_year_x" autocomplete="new-password" data-lpignore="true" x-model="yearFilter" @input="yearFilter = String(yearFilter || '').replace(/[^0-9٠-٩۰-۹]/g, '');" @input.debounce.300ms="shouldAutoFitMap=true; loadData(1)" placeholder="السنة" class="w-24 bg-slate-950 border border-slate-800 rounded-xl px-3 py-2 text-xs outline-none focus:border-blue-500 text-slate-200 font-mono">
                    <button @click="resetAllFilters()" class="bg-slate-800 hover:bg-slate-700 text-slate-300 px-4 py-2 rounded-xl text-xs transition border border-slate-700 cursor-pointer">مسح جميع الفلاتر</button>
                </div>
            </div>
        </div>

        <!-- جدول العرض الرئيسي -->
        <div class="bg-slate-900/90 backdrop-blur-sm rounded-2xl border border-slate-800/90 overflow-hidden shadow-xl">
            <div class="overflow-x-auto">
                <table class="w-full text-right border-collapse">
                    <thead>
                        <tr class="bg-slate-950/80 border-b border-slate-800 text-slate-400 text-xs uppercase">
                            <th class="p-4">#</th>
                            <th class="p-4">كود المتغير</th>
                            <th class="p-4">رقم المحضر</th>
                            <th class="p-4">رقم القرار</th>
                            <th class="p-4">اسم المخالف والرقم القومي</th>
                            <th class="p-4">العنوان (مع الإحداثيات)</th>
                            <th class="p-4">نوع المخالفة</th>
                            <th class="p-4">السنة</th>
                            <th class="p-4">حالة التنفيذ</th>
                            <th class="p-4 text-center">الإجراءات</th>
                        </tr>
                    </thead>
                    <tbody class="divide-y divide-slate-800/70 text-sm">
                        <template x-for="(row, index) in tableData" :key="row.CaseID">
                            <tr :class="selectedCaseId === row.CaseID ? 'bg-blue-950/50 ring-1 ring-inset ring-blue-500/40' : 'hover:bg-slate-800/40'" class="transition">
                                <td class="p-4 text-slate-400" x-text="((currentPage - 1) * 50) + index + 1"></td>
                                <td class="p-4 font-bold text-amber-400 select-all" x-text="row.VariableCode"></td>
                                <td class="p-4 font-bold text-blue-400 select-all" x-text="row.CaseNumber"></td>
                                <td class="p-4 font-bold text-amber-300 select-all" x-text="row.DecisionNumber"></td>
                                <td class="p-4 select-all">
                                    <div class="font-semibold text-slate-100" x-text="row.OffenderName"></div>
                                    <div class="text-xs text-indigo-400 font-mono mt-0.5" x-show="row.OffenderNationalID" x-text="'القومي: ' + row.OffenderNationalID"></div>
                                </td>
                                <td class="p-4 text-slate-300 select-all">
                                    <div x-text="row.FullAddress || row.OffenderAddress || '-'"></div>
                                    <div class="text-xs font-mono text-emerald-400 mt-1" x-show="row.Latitude && row.Longitude" x-text="'📍 ' + row.Latitude + ', ' + row.Longitude"></div>
                                </td>
                                <td class="p-4 font-semibold text-purple-300 select-all" x-text="row.ViolationTypeName || '-'"></td>
                                <td class="p-4 text-cyan-400" x-text="row.year"></td>
                                <td class="p-4">
                                    <span class="px-3 py-1 rounded-full text-xs font-semibold bg-emerald-500/15 text-emerald-400 border border-emerald-500/30" x-text="row.ExecutionStatusName"></span>
                                    <div class="text-[11px] text-amber-300 mt-1" x-show="row.VerifiableState" x-text="'المتغير: ' + row.VerifiableState"></div>
                                </td>
                                <td class="p-4 text-center">
                                    <div class="flex justify-center gap-1.5">
                                        <button @click="focusOnMap(row)" class="bg-emerald-600/15 hover:bg-emerald-600 text-emerald-400 hover:text-white px-2.5 py-1 rounded text-xs font-semibold transition border border-emerald-500/30 cursor-pointer" title="عرض بالخريطة"><i class="fa-solid fa-location-dot"></i></button>
                                        <button @click="editCase(row)" class="bg-amber-600/15 hover:bg-amber-600 text-amber-400 hover:text-white px-2 py-1 rounded text-xs font-semibold transition border border-amber-500/30 cursor-pointer" title="تعديل"><i class="fa-solid fa-pen-to-square"></i></button>
                                        <button @click="deleteCase(row.CaseID)" class="bg-rose-600/15 hover:bg-rose-600 text-rose-400 hover:text-white px-2 py-1 rounded text-xs font-semibold transition border border-rose-500/30 cursor-pointer" title="حذف"><i class="fa-solid fa-trash"></i></button>
                                    </div>
                                </td>
                            </tr>
                        </template>
                    </tbody>
                </table>
            </div>

            <div class="bg-slate-900/95 border-t border-slate-800 px-6 py-4 flex justify-between items-center flex-wrap gap-4">
                <div class="text-xs text-slate-400">
                    عرض الصفحة <span class="text-white font-bold" x-text="currentPage"></span> من <span class="text-white font-bold" x-text="totalPages"></span> (إجمالي السجلات: <span class="text-emerald-400 font-bold" x-text="totalRecords"></span>)
                </div>
                <div class="flex gap-2">
                    <button @click="loadData(1)" :disabled="currentPage === 1" class="bg-slate-800 hover:bg-slate-700 px-3.5 py-2 rounded-xl text-xs font-bold disabled:opacity-40 cursor-pointer transition border border-slate-700">« الأولى</button>
                    <button @click="loadData(currentPage - 1)" :disabled="currentPage === 1" class="bg-slate-800 hover:bg-slate-700 px-3.5 py-2 rounded-xl text-xs font-bold disabled:opacity-40 cursor-pointer transition border border-slate-700">‹ السابق</button>
                    <button @click="loadData(currentPage + 1)" :disabled="currentPage >= totalPages" class="bg-slate-800 hover:bg-slate-700 px-3.5 py-2 rounded-xl text-xs font-bold disabled:opacity-40 cursor-pointer transition border border-slate-700">التالي ›</button>
                    <button @click="loadData(totalPages)" :disabled="currentPage >= totalPages" class="bg-slate-800 hover:bg-slate-700 px-3.5 py-2 rounded-xl text-xs font-bold disabled:opacity-40 cursor-pointer transition border border-slate-700">الأخيرة »</button>
                </div>
            </div>
        </div>
    </main>

    <!-- Modal المحاضر الشامل بالتبويبات -->
    <div x-show="showModal" x-cloak class="fixed inset-0 bg-black/85 backdrop-blur-sm z-50 flex items-center justify-center p-2 sm:p-4 overflow-hidden">
        <div class="bg-slate-900 border border-slate-800 w-full max-w-7xl h-[92vh] rounded-3xl shadow-2xl overflow-hidden flex flex-col" @click.away="closeModal()">
            
            <div class="bg-slate-900 border-b border-slate-800 px-6 py-3 flex justify-between items-center shrink-0">
                <h3 class="text-base sm:text-lg font-bold text-white flex items-center gap-2">
                    <i class="fa-solid fa-folder-tree text-blue-500"></i>
                    <span x-text="isEditMode ? 'تعديل المحضر والبيانات الشاملة' : 'إضافة محضر جديد (ترقيم تلقائي SerialNo)'"></span>
                </h3>
                <button @click="closeModal()" class="text-slate-400 hover:text-white text-xl cursor-pointer"><i class="fa-solid fa-xmark"></i></button>
            </div>

            <div class="grid grid-cols-2 sm:grid-cols-4 lg:grid-cols-8 bg-slate-950 border-b border-slate-800 p-2 gap-2 text-center shrink-0">
                <button @click="activeTab = 'cases'" :class="{'bg-blue-600 text-white shadow-lg': activeTab==='cases', 'bg-slate-900 text-slate-300 hover:bg-slate-800': activeTab!=='cases'}" class="py-2 px-2 rounded-xl text-xs font-bold transition cursor-pointer truncate">جدول المحاضر</button>
                <button @click="activeTab = 'offenders'" :class="{'bg-blue-600 text-white shadow-lg': activeTab==='offenders', 'bg-slate-900 text-slate-300 hover:bg-slate-800': activeTab!=='offenders'}" class="py-2 px-2 rounded-xl text-xs font-bold transition cursor-pointer truncate">المخالفين</button>
                <button @click="activeTab = 'violationtypes'" :class="{'bg-blue-600 text-white shadow-lg': activeTab==='violationtypes', 'bg-slate-900 text-slate-300 hover:bg-slate-800': activeTab!=='violationtypes'}" class="py-2 px-2 rounded-xl text-xs font-bold transition cursor-pointer truncate">نوع المخالفة</button>
                <button @click="activeTab = 'locations'" :class="{'bg-blue-600 text-white shadow-lg': activeTab==='locations', 'bg-slate-900 text-slate-300 hover:bg-slate-800': activeTab!=='locations'}" class="py-2 px-2 rounded-xl text-xs font-bold transition cursor-pointer truncate">المواقع</button>
                <button @click="activeTab = 'execution'" :class="{'bg-blue-600 text-white shadow-lg': activeTab==='execution', 'bg-slate-900 text-slate-300 hover:bg-slate-800': activeTab!=='execution'}" class="py-2 px-2 rounded-xl text-xs font-bold transition cursor-pointer truncate">التنفيذ</button>
                <button @click="activeTab = 'judgements'" :class="{'bg-blue-600 text-white shadow-lg': activeTab==='judgements', 'bg-slate-900 text-slate-300 hover:bg-slate-800': activeTab!=='judgements'}" class="py-2 px-2 rounded-xl text-xs font-bold transition cursor-pointer truncate">تنفيذ الأحكام</button>
                <button @click="activeTab = 'reconciliation'" :class="{'bg-blue-600 text-white shadow-lg': activeTab==='reconciliation', 'bg-slate-900 text-slate-300 hover:bg-slate-800': activeTab!=='reconciliation'}" class="py-2 px-2 rounded-xl text-xs font-bold transition cursor-pointer truncate">التصالح</button>
                <button @click="activeTab = 'archive'" :class="{'bg-blue-600 text-white shadow-lg': activeTab==='archive', 'bg-slate-900 text-slate-300 hover:bg-slate-800': activeTab!=='archive'}" class="py-2 px-2 rounded-xl text-xs font-bold transition cursor-pointer truncate">الأرشيف الفعلي 📂</button>
            </div>

            <div class="p-4 sm:p-6 overflow-y-auto flex-1 space-y-6">
                <div x-show="activeTab === 'cases'" class="space-y-4">
                    <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
                        <div><label class="block text-xs text-slate-400 mb-1">مسلسل تلقائي (SerialNo)</label><input type="number" x-model.number="form.SerialNo" class="w-full bg-slate-950 border border-emerald-500/50 rounded-xl px-3 py-2.5 text-sm font-bold text-emerald-400 outline-none"></div>
                        <div><label class="block text-xs text-slate-400 mb-1">كود المتغير (VariableCode)</label><input type="text" x-model="form.VariableCode" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm outline-none"></div>
                        <div><label class="block text-xs text-slate-400 mb-1">تاريخ المتغير (VariableDate)</label><input type="text" x-model="form.VariableDate" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm outline-none"></div>
                        <div><label class="block text-xs text-slate-400 mb-1">رقم المحضر (CaseNumber)</label><input type="text" x-model="form.CaseNumber" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm outline-none"></div>
                        <div><label class="block text-xs text-slate-400 mb-1">تاريخ المحضر (CaseDate)</label><input type="text" x-model="form.CaseDate" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm outline-none"></div>
                        <div><label class="block text-xs text-slate-400 mb-1">السنة (year)</label><input type="number" x-model.number="form.year" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm outline-none"></div>
                        <div><label class="block text-xs text-slate-400 mb-1">رقم الإيقاف (StopNumber)</label><input type="text" x-model="form.StopNumber" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm outline-none"></div>
                        <div><label class="block text-xs text-slate-400 mb-1">الرقم الإداري (AdminNumber)</label><input type="text" x-model="form.AdminNumber" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm outline-none"></div>
                        <div><label class="block text-xs text-slate-400 mb-1">رقم القرار (DecisionNumber)</label><input type="text" x-model="form.DecisionNumber" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm outline-none"></div>
                        <div><label class="block text-xs text-slate-400 mb-1">تاريخ القرار (DecisionDate)</label><input type="text" x-model="form.DecisionDate" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm outline-none"></div>
                        <div><label class="block text-xs text-slate-400 mb-1">مساحة الأرض (AreaSize)</label><input type="number" step="any" x-model.number="form.AreaSize" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm outline-none"></div>
                    </div>
                    <div class="bg-slate-950 p-4 rounded-2xl border border-slate-800 space-y-3">
                        <div class="flex justify-between items-center">
                            <span class="text-xs font-bold text-emerald-400"><i class="fa-solid fa-location-crosshairs"></i> الإحداثيات الجغرافية (Latitude & Longitude)</span>
                            <button type="button" @click="captureCurrentLocation()" class="bg-emerald-600 hover:bg-emerald-500 text-white px-3.5 py-1.5 rounded-xl text-xs font-bold transition cursor-pointer">📍 التقاط موقعي الحالي (GPS)</button>
                        </div>
                        <div class="grid grid-cols-1 md:grid-cols-2 gap-4">
                            <div><label class="block text-xs text-slate-400 mb-1">خط العرض (Latitude - طولي)</label><input type="text" x-model="form.Latitude" class="w-full bg-slate-900 border border-slate-800 rounded-xl px-3 py-2.5 text-sm font-mono"></div>
                            <div><label class="block text-xs text-slate-400 mb-1">خط الطول (Longitude - عرضي)</label><input type="text" x-model="form.Longitude" class="w-full bg-slate-900 border border-slate-800 rounded-xl px-3 py-2.5 text-sm font-mono"></div>
                        </div>
                    </div>
                    <div><label class="block text-xs text-slate-400 mb-1">ملاحظات المحضر (Notes)</label><textarea x-model="form.Notes" rows="2" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm outline-none"></textarea></div>
                </div>

                <div x-show="activeTab === 'offenders'" class="grid grid-cols-1 sm:grid-cols-2 gap-4">
                    <div><label class="block text-xs text-slate-400 mb-1">اسم المخالف (OffenderName)</label><input type="text" x-model="form.OffenderName" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm"></div>
                    <div><label class="block text-xs text-slate-400 mb-1">الرقم القومي (NationalID)</label><input type="text" x-model="form.OffenderNationalID" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm font-mono"></div>
                    <div><label class="block text-xs text-slate-400 mb-1">رقم الهاتف (Phone)</label><input type="text" x-model="form.Phone" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm font-mono"></div>
                    <div class="sm:col-span-2"><label class="block text-xs text-slate-400 mb-1">عنوان المخالف (OffenderAddress)</label><input type="text" x-model="form.OffenderAddress" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm"></div>
                    <div class="sm:col-span-2"><label class="block text-xs text-slate-400 mb-1">ملاحظات المخالف (Notes)</label><textarea x-model="form.OffenderNotes" rows="2" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm"></textarea></div>
                </div>

                <div x-show="activeTab === 'violationtypes'" class="grid grid-cols-1 sm:grid-cols-2 gap-4">
                    <div>
                        <label class="block text-xs text-slate-400 mb-1">اختر نوع المخالفة من القائمة المعيارية</label>
                        <select x-model="form.ViolationTypeName" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm text-white outline-none focus:border-blue-500">
                            <option value="">-- اختر نوع المخالفة --</option>
                            <template x-for="vt in defaultViolationTypes" :key="vt">
                                <option :value="vt" x-text="vt"></option>
                            </template>
                        </select>
                    </div>
                    <div>
                        <label class="block text-xs text-slate-400 mb-1">أو اكتب نوع المخالفة يدوياً</label>
                        <input type="text" x-model="form.ViolationTypeName" placeholder="اكتب نوع المخالفة..." class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm outline-none focus:border-blue-500">
                    </div>
                    <div class="sm:col-span-2">
                        <label class="block text-xs text-slate-400 mb-1">وصف المخالفة التفصيلي (ViolationDescription)</label>
                        <textarea x-model="form.ViolationDescription" rows="3" placeholder="أدخل تفاصيل ووصف المخالفة..." class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm outline-none focus:border-blue-500"></textarea>
                    </div>
                </div>

                <div x-show="activeTab === 'locations'" class="grid grid-cols-1 sm:grid-cols-2 gap-4">
                    <div><label class="block text-xs text-slate-400 mb-1">اسم الشارع (StreetName)</label><input type="text" x-model="form.StreetName" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm"></div>
                    <div>
                        <label class="block text-xs text-slate-400 mb-1">اسم المنطقة / الحي (DistrictName)</label>
                        <select x-model="form.DistrictName" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm text-white outline-none focus:border-blue-500">
                            <option value="">-- اختر المنطقة / الحي --</option>
                            <template x-for="d in defaultDistricts" :key="d">
                                <option :value="d" x-text="d"></option>
                            </template>
                        </select>
                    </div>
                    <div><label class="block text-xs text-slate-400 mb-1">العنوان التفصيلي (FullAddress)</label><input type="text" x-model="form.FullAddress" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm"></div>
                    <div><label class="block text-xs text-slate-400 mb-1">المعلم المميز (Landmark)</label><input type="text" x-model="form.Landmark" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm"></div>
                </div>

                <div x-show="activeTab === 'execution'" class="space-y-4">
                    <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
                        <div>
                            <label class="block text-xs text-slate-400 mb-1">حالة التنفيذ (ExecutionStatusName)</label>
                            <select x-model="form.ExecutionStatusName" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm text-white outline-none focus:border-blue-500">
                                <option value="تنفيذ جزئي">تنفيذ جزئي</option>
                                <option value="تنفيذ كلي">تنفيذ كلي</option>
                                <option value="موقوف">موقوف</option>
                                <option value="قيد المراجعة">قيد المراجعة</option>
                                <option value="تم التنفيذ">تم التنفيذ</option>
                                <option value="لم يتم التنفيذ">لم يتم التنفيذ</option>
                                <option value="مأهول">مأهول</option>
                                <option value="دراسة امنية">دراسة امنية</option>
                                <option value="طلب تصالح">طلب تصالح</option>
                            </select>
                        </div>

                        <div>
                            <label class="block text-xs text-emerald-400 mb-1 font-bold">حالة المتغير (VerifiableState)</label>
                            <select x-model="form.VerifiableState" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm text-white outline-none focus:border-emerald-500">
                                <option value="تم الرفع">تم الرفع</option>
                                <option value="لم يتم الرفع">لم يتم الرفع</option>
                                <option value="محضر تعذر">محضر تعذر</option>
                            </select>
                        </div>

                        <div>
                            <label class="block text-xs text-amber-400 mb-1 font-bold">رقم محضر التعذر (InabilityReportNumber)</label>
                            <input type="text" x-model="form.InabilityReportNumber" :disabled="form.VerifiableState !== 'محضر تعذر'" placeholder="أدخل رقم محضر التعذر..." class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm text-white outline-none focus:border-amber-500 disabled:opacity-45">
                        </div>

                        <div>
                            <label class="block text-xs text-amber-400 mb-1 font-bold">تاريخ التعذر (InabilityReportDate)</label>
                            <input type="date" x-model="form.InabilityReportDate" :disabled="form.VerifiableState !== 'محضر تعذر'" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm text-white outline-none focus:border-amber-500 disabled:opacity-45">
                        </div>

                        <div>
                            <label class="block text-xs text-slate-400 mb-1">الإجراء (procedure)</label>
                            <input type="text" x-model="form.procedure" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm text-white outline-none focus:border-blue-500">
                        </div>

                        <div>
                            <label class="block text-xs text-slate-400 mb-1">تاريخ التنفيذ (ExecutionDate)</label>
                            <input type="text" x-model="form.ExecutionDate" placeholder="مثال: 2026-12-06" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm text-white outline-none focus:border-blue-500">
                        </div>

                        <div>
                            <label class="block text-xs text-slate-400 mb-1">مستوى التنفيذ (ExecutionLevel)</label>
                            <input type="text" x-model="form.ExecutionLevel" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm text-white outline-none focus:border-blue-500">
                        </div>

                        <div>
                            <label class="block text-xs text-slate-400 mb-1">حالة الإغلاق (IsClosed)</label>
                            <select x-model="form.IsClosed" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm text-white outline-none focus:border-blue-500">
                                <option :value="false">مفتوح (لا)</option>
                                <option :value="true">مغلق (نعم)</option>
                            </select>
                        </div>
                    </div>
                    <div>
                        <label class="block text-xs text-slate-400 mb-1">ملاحظات التنفيذ (Notes)</label>
                        <textarea x-model="form.ExecNotes" rows="2" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm text-white outline-none focus:border-blue-500"></textarea>
                    </div>
                </div>

                <div x-show="activeTab === 'judgements'" class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
                    <div>
                        <label class="block text-xs text-slate-400 mb-1">يوجد استئناف (HasAppeal)</label>
                        <select x-model="form.HasAppeal" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm text-white">
                            <option :value="false">لا</option>
                            <option :value="true">نعم</option>
                        </select>
                    </div>
                    <div><label class="block text-xs text-slate-400 mb-1">قرار المحكمة (CourtDecision)</label><input type="text" x-model="form.CourtDecision" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm"></div>
                    <div><label class="block text-xs text-slate-400 mb-1">تاريخ قرار المحكمة (CourtDecisionDate)</label><input type="number" step="any" x-model.number="form.CourtDecisionDate" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm"></div>
                    <div><label class="block text-xs text-slate-400 mb-1">رقم قرار المحافظ (Deputy Governor Decision)</label><input type="number" x-model.number="form.DeputyGovernorDecision" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm"></div>
                    <div><label class="block text-xs text-slate-400 mb-1">تاريخ قرار المحافظ (Date Deputy Governor's Decision)</label><input type="number" step="any" x-model.number="form.DateDeputyGovernorDecision" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm"></div>
                    <div><label class="block text-xs text-slate-400 mb-1">الحكم النهائي (FinalJudgement)</label><input type="number" step="any" x-model.number="form.FinalJudgement" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm"></div>
                    <div><label class="block text-xs text-slate-400 mb-1">تاريخ الحكم النهائي (FinalJudgementDate)</label><input type="number" step="any" x-model.number="form.FinalJudgementDate" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm"></div>
                    <div><label class="block text-xs text-slate-400 mb-1">الغرامة (The fine)</label><input type="number" step="any" x-model.number="form.TheFine" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm"></div>
                    <div><label class="block text-xs text-slate-400 mb-1">رقم عدم التنفيذ (NonExecutionNumber)</label><input type="number" x-model.number="form.NonExecutionNumber" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm"></div>
                    <div><label class="block text-xs text-slate-400 mb-1">تاريخ صدور الإدارة (Department issue date)</label><input type="number" step="any" x-model.number="form.DepartmentIssueDate" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm"></div>
                    <div><label class="block text-xs text-slate-400 mb-1">رقم الجناية (FelonyNumber)</label><input type="number" step="any" x-model.number="form.FelonyNumber" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm"></div>
                    <div class="sm:col-span-2 lg:col-span-3"><label class="block text-xs text-slate-400 mb-1">ملاحظات تنفيذ الأحكام (Notes)</label><textarea x-model="form.JudgementNotes" rows="2" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm"></textarea></div>
                </div>

                <div x-show="activeTab === 'reconciliation'" class="grid grid-cols-1 sm:grid-cols-2 gap-4">
                    <div><label class="block text-xs text-slate-400 mb-1">رقم التصالح (ReconciliationNumber)</label><input type="text" x-model="form.ReconciliationNumber" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm"></div>
                    <div><label class="block text-xs text-slate-400 mb-1">تاريخ التصالح (ReconciliationDate)</label><input type="text" x-model="form.ReconciliationDate" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm"></div>
                    <div><label class="block text-xs text-slate-400 mb-1">مبلغ التصالح (FineAmount)</label><input type="number" step="any" x-model.number="form.FineAmount" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm"></div>
                    <div class="sm:col-span-2"><label class="block text-xs text-slate-400 mb-1">ملاحظات التصالح (Notes)</label><textarea x-model="form.ReconNotes" rows="2" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2.5 text-sm"></textarea></div>
                </div>

                <div x-show="activeTab === 'archive'" class="space-y-4">
                    <div class="bg-slate-950 p-4 sm:p-6 rounded-2xl border border-slate-800 text-center space-y-4">
                        <div class="flex justify-between items-center border-b border-slate-800 pb-3 flex-wrap gap-2">
                            <span class="text-sm font-bold text-amber-400 flex items-center gap-2">
                                <i class="fa-solid fa-box-archive"></i> الأرشيف الفعلي للمستندات
                            </span>
                            <span class="bg-slate-900 px-3 py-1 rounded-full text-xs font-mono text-slate-300 border border-slate-800" 
                                  x-text="'المستند ' + (archiveList.length > 0 && !archiveList[0].includes('لا توجد') ? archiveIndex + 1 : 0) + ' من ' + (archiveList[0] && archiveList[0].includes('لا توجد') ? 0 : archiveList.length)">
                            </span>
                        </div>

                        <div class="min-h-[420px] bg-slate-900 rounded-2xl border border-slate-800 flex items-center justify-center relative overflow-auto p-2">
                            <template x-if="archiveList.length > 0 && !archiveList[archiveIndex].includes('لا توجد')">
                                <div class="text-center space-y-3 w-full h-full flex flex-col items-center justify-center">
                                    <template x-if="archiveList[archiveIndex].match(/\.(jpg|jpeg|png|gif)$/i)">
                                        <div class="w-full flex justify-center items-center overflow-auto">
                                            <img :src="('/api/archive/file/' + archiveList[archiveIndex])" 
                                                 class="max-h-[450px] w-auto max-w-full rounded-xl border border-slate-700 object-contain shadow-2xl transition-all duration-300">
                                        </div>
                                    </template>
                                    <template x-if="!archiveList[archiveIndex].match(/\.(jpg|jpeg|png|gif)$/i)">
                                        <div class="py-12 space-y-3">
                                            <i class="fa-solid fa-file-pdf text-6xl text-rose-500"></i>
                                            <div class="text-sm text-slate-300 font-bold">ملف مستند PDF</div>
                                        </div>
                                    </template>
                                    
                                    <div class="text-xs text-emerald-400 font-mono truncate max-w-lg dir-ltr text-center" x-text="archiveList[archiveIndex]"></div>
                                    
                                    <div class="flex gap-2 flex-wrap justify-center pt-1">
                                        <button @click="openOffenderFolder()" class="bg-emerald-600 hover:bg-emerald-500 text-white px-4 py-2 rounded-xl text-xs font-bold transition shadow cursor-pointer flex items-center gap-1.5">
                                            <i class="fa-solid fa-folder-open"></i> فتح مجلد الأرشيف
                                        </button>
                                        <a :href="('/api/archive/file/' + archiveList[archiveIndex])" target="_blank" class="bg-amber-600 hover:bg-amber-500 text-white px-4 py-2 rounded-xl text-xs font-bold transition shadow flex items-center gap-1.5">
                                            <i class="fa-solid fa-up-right-and-down-left-from-center"></i> عرض بحجم كامل / طباعة
                                        </a>
                                        <button @click="deleteArchiveFile(archiveList[archiveIndex])" class="bg-rose-600 hover:bg-rose-500 text-white px-4 py-2 rounded-xl text-xs font-bold transition shadow cursor-pointer flex items-center gap-1.5">
                                            <i class="fa-solid fa-trash"></i> حذف الملف
                                        </button>
                                    </div>
                                </div>
                            </template>

                            <template x-if="archiveList.length === 0 || archiveList[archiveIndex].includes('لا توجد')">
                                <div class="text-slate-400 text-sm py-16 space-y-3">
                                    <i class="fa-solid fa-folder-open text-5xl text-slate-600 block"></i>
                                    <div>لا توجد مستندات مطابقة لهذا السجل حالياً</div>
                                    <button @click="openOffenderFolder()" class="bg-emerald-600 hover:bg-emerald-500 text-white px-4 py-2 rounded-xl text-xs font-bold transition shadow cursor-pointer inline-flex items-center gap-2">
                                        <i class="fa-solid fa-folder-open"></i> فتح مجلد الأرشيف
                                    </button>
                                </div>
                            </template>
                        </div>

                        <div class="flex flex-wrap justify-center gap-2 pt-2">
                            <button @click="prevArchive()" :disabled="archiveList.length <= 1 || archiveList[0].includes('لا توجد')" class="bg-slate-900 hover:bg-slate-800 px-4 py-2 rounded-xl text-xs font-bold disabled:opacity-40 cursor-pointer shadow border border-slate-800">
                                <i class="fa-solid fa-chevron-right"></i> السابق
                            </button>
                            <button @click="nextArchive()" :disabled="archiveList.length <= 1 || archiveList[0].includes('لا توجد')" class="bg-slate-900 hover:bg-slate-800 px-4 py-2 rounded-xl text-xs font-bold disabled:opacity-40 cursor-pointer shadow border border-slate-800">
                                التالي <i class="fa-solid fa-chevron-left"></i>
                            </button>
                            <label class="bg-blue-600 hover:bg-blue-500 text-white px-4 py-2 rounded-xl text-xs font-bold transition cursor-pointer shadow flex items-center gap-1.5">
                                <i class="fa-solid fa-upload"></i> رفع ملف جديد
                                <input type="file" @change="uploadArchiveFile($event)" class="hidden">
                            </label>
                            <button @click="scanArchiveDocument()" class="bg-purple-600 hover:bg-purple-500 text-white px-4 py-2 rounded-xl text-xs font-bold transition cursor-pointer shadow flex items-center gap-1.5">
                                <i class="fa-solid fa-print"></i> مسح ضوئي مباشر (Scanner)
                            </button>
                        </div>
                    </div>
                </div>
            </div>

            <div class="bg-slate-900 border-t border-slate-800 px-6 py-3 flex justify-between items-center shrink-0">
                <div class="text-xs text-slate-400">جميع العمليات موثقة أمنياً عبر رمز الجلسة السيادية.</div>
                <div class="flex gap-3">
                    <button @click="closeModal()" class="bg-slate-800 hover:bg-slate-700 px-4 py-2 rounded-xl text-sm font-semibold cursor-pointer border border-slate-700">إلغاء</button>
                    <button @click="saveCase()" :disabled="isSaving" class="bg-blue-600 hover:bg-blue-500 disabled:opacity-50 px-6 py-2 rounded-xl text-sm font-semibold shadow cursor-pointer flex items-center gap-2">
                        <span x-show="isSaving"><i class="fa-solid fa-spinner fa-spin"></i></span>
                        <span x-text="isSaving ? 'جاري الحفظ...' : 'حفظ وتوثيق أمني'"></span>
                    </button>
                </div>
            </div>

        </div>
    </div>

    <!-- Modal النسخة الاحتياطية -->
    <div x-show="showBackupModal" x-cloak class="fixed inset-0 bg-black/85 backdrop-blur-sm z-50 flex items-center justify-center p-4">
        <div class="bg-slate-900 border border-slate-800 w-full max-w-2xl rounded-3xl shadow-2xl overflow-hidden" @click.away="showBackupModal = false">
            <div class="bg-slate-900 border-b border-slate-800 px-6 py-4 flex justify-between items-center">
                <h3 class="text-base font-bold text-white flex items-center gap-2"><i class="fa-solid fa-database text-emerald-400"></i> إدارة النسخ الاحتياطي لقاعدة البيانات</h3>
                <button @click="showBackupModal = false" class="text-slate-400 hover:text-white text-xl cursor-pointer"><i class="fa-solid fa-xmark"></i></button>
            </div>
            <div class="p-6 space-y-6">
                <div class="bg-slate-950 border border-slate-800 p-5 rounded-2xl flex items-center justify-between">
                    <div>
                        <h4 class="text-sm font-bold text-white">إنشاء نسخة احتياطية جديدة</h4>
                        <p class="text-xs text-slate-400 mt-0.5">حفظ نسخة كاملة من قاعدة بيانات PostgreSQL في المجلد المخصص</p>
                    </div>
                    <button @click="generateBackup()" class="bg-emerald-600 hover:bg-emerald-500 text-white px-5 py-2.5 rounded-xl text-xs font-bold shadow transition cursor-pointer">توليد نسخة الآن 💾</button>
                </div>
                <div class="space-y-3">
                    <h4 class="text-xs font-bold text-slate-300 uppercase tracking-wider">النسخ الاحتياطية المتوفرة على القرص</h4>
                    <div class="bg-slate-950 border border-slate-800 rounded-2xl max-h-60 overflow-y-auto divide-y divide-slate-800/70">
                        <template x-for="b in backupsList" :key="b.filename">
                            <div class="p-4 flex items-center justify-between hover:bg-slate-900/50">
                                <div>
                                    <div class="text-sm font-bold text-emerald-400 font-mono" x-text="b.filename"></div>
                                    <div class="text-xs text-slate-400 mt-0.5" x-text="'الحجم: ' + b.size + ' | التوقيت: ' + b.time"></div>
                                </div>
                                <a :href="'/api/admin/backup/download/' + b.filename + '?token=' + authToken" target="_blank" class="bg-blue-600/15 hover:bg-blue-600 text-blue-300 hover:text-white px-3 py-1.5 rounded-xl text-xs font-semibold transition border border-blue-500/30 flex items-center gap-1 cursor-pointer"><i class="fa-solid fa-download"></i> تحميل</a>
                            </div>
                        </template>
                        <template x-if="backupsList.length === 0">
                            <div class="p-6 text-center text-xs text-slate-500">لا توجد نسخ احتياطية مسجلة حالياً</div>
                        </template>
                    </div>
                </div>
            </div>
        </div>
    </div>

    <!-- Modal إدارة المستخدمين -->
    <div x-show="showUsersModal" x-cloak class="fixed inset-0 bg-black/85 backdrop-blur-sm z-50 flex items-center justify-center p-4 overflow-y-auto">
        <div class="bg-slate-900 border border-slate-800 w-full max-w-5xl rounded-3xl shadow-2xl overflow-hidden my-4" @click.away="showUsersModal = false">
            <div class="bg-slate-900 border-b border-slate-800 px-6 py-4 flex justify-between items-center">
                <h3 class="text-base font-bold text-white flex items-center gap-2"><i class="fa-solid fa-users-gear text-indigo-400"></i> لوحة التحكم السيادية لإدارة المستخدمين والصلاحيات (RBAC)</h3>
                <button @click="showUsersModal = false" class="text-slate-400 hover:text-white text-xl cursor-pointer"><i class="fa-solid fa-xmark"></i></button>
            </div>
            <div class="p-6 space-y-6 max-h-[70vh] overflow-y-auto">
                <div class="bg-slate-950 border border-slate-800 p-5 rounded-2xl space-y-4">
                    <h4 class="text-xs font-bold text-indigo-400 uppercase tracking-wider" x-text="userEditMode ? 'تعديل بيانات المستخدم' : 'إضافة مستخدم جديد للنظام'"></h4>
                    <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
                        <div><label class="block text-xs text-slate-400 mb-1">اسم المستخدم</label><input type="text" x-model="userForm.Username" :disabled="userEditMode" class="w-full bg-slate-900 border border-slate-800 rounded-xl px-3 py-2 text-sm text-white disabled:opacity-50"></div>
                        <div><label class="block text-xs text-slate-400 mb-1">الاسم الكامل</label><input type="text" x-model="userForm.FullName" class="w-full bg-slate-900 border border-slate-800 rounded-xl px-3 py-2 text-sm text-white"></div>
                        <div><label class="block text-xs text-slate-400 mb-1">كلمة المرور</label><input type="password" x-model="userForm.Password" placeholder="اتركه فارغاً لعدم التغيير" class="w-full bg-slate-900 border border-slate-800 rounded-xl px-3 py-2 text-sm text-white"></div>
                        <div>
                            <label class="block text-xs text-slate-400 mb-1">الصلاحية (Role)</label>
                            <select x-model="userForm.Role" class="w-full bg-slate-900 border border-slate-800 rounded-xl px-3 py-2 text-sm text-white">
                                <option value="Admin">مدير النظام (Admin)</option>
                                <option value="Supervisor">مشرف (Supervisor)</option>
                                <option value="DataEntry">مدخل بيانات (DataEntry)</option>
                                <option value="Viewer">مستعرض فقط (Viewer)</option>
                            </select>
                        </div>
                    </div>
                    <div class="flex justify-between items-center pt-2">
                        <label class="flex items-center gap-2 cursor-pointer text-xs text-slate-300">
                            <input type="checkbox" x-model="userForm.IsActive" class="w-4 h-4 rounded accent-blue-600"> الحساب نشط وفعال
                        </label>
                        <div class="flex gap-2">
                            <button @click="resetUserForm()" x-show="userEditMode" class="bg-slate-800 hover:bg-slate-700 px-4 py-2 rounded-xl text-xs font-bold text-white">إلغاء</button>
                            <button @click="saveUser()" class="bg-indigo-600 hover:bg-indigo-500 px-5 py-2 rounded-xl text-xs font-bold text-white shadow" x-text="userEditMode ? 'حفظ التعديلات' : 'إضافة المستخدم'"></button>
                        </div>
                    </div>
                </div>

                <div class="bg-slate-950 border border-slate-800 rounded-2xl overflow-hidden">
                    <table class="w-full text-right text-xs">
                        <thead>
                            <tr class="bg-slate-900 border-b border-slate-800 text-slate-400">
                                <th class="p-3">#</th>
                                <th class="p-3">اسم المستخدم</th>
                                <th class="p-3">الاسم الكامل</th>
                                <th class="p-3">الصلاحية</th>
                                <th class="p-3">الحالة</th>
                                <th class="p-3">تاريخ الإنشاء</th>
                                <th class="p-3 text-center">الإجراءات</th>
                            </tr>
                        </thead>
                        <tbody class="divide-y divide-slate-800/70">
                            <template x-for="u in usersList" :key="u.UserID">
                                <tr class="hover:bg-slate-900/50">
                                    <td class="p-3 text-slate-500" x-text="u.UserID"></td>
                                    <td class="p-3 font-bold text-indigo-300" x-text="u.Username"></td>
                                    <td class="p-3 text-slate-200" x-text="u.FullName || '-'"></td>
                                    <td class="p-3"><span class="px-2 py-0.5 rounded text-[10px] font-bold bg-indigo-500/20 text-indigo-400" x-text="u.Role"></span></td>
                                    <td class="p-3"><span class="px-2 py-0.5 rounded text-[10px] font-bold" :class="u.IsActive ? 'bg-emerald-500/20 text-emerald-400' : 'bg-rose-500/20 text-rose-400'" x-text="u.IsActive ? 'نشط' : 'معطل'"></span></td>
                                    <td class="p-3 text-slate-400 font-mono text-[11px]" x-text="u.CreatedAt || '-'"></td>
                                    <td class="p-3 text-center">
                                        <div class="flex justify-center gap-1.5">
                                            <button @click="editUser(u)" class="bg-amber-600/15 hover:bg-amber-600 text-amber-400 hover:text-white px-2 py-1 rounded text-xs transition" title="تعديل"><i class="fa-solid fa-pen-to-square"></i></button>
                                            <button @click="deleteUser(u.UserID)" class="bg-rose-600/15 hover:bg-rose-600 text-rose-400 hover:text-white px-2 py-1 rounded text-xs transition" title="حذف"><i class="fa-solid fa-trash"></i></button>
                                        </div>
                                    </td>
                                </tr>
                            </template>
                        </tbody>
                    </table>
                </div>
            </div>
        </div>
    </div>

    <!-- Modal سجل التدقيق الأمني -->
    <div x-show="showAuditModal" x-cloak class="fixed inset-0 bg-black/85 backdrop-blur-sm z-50 flex items-center justify-center p-4 overflow-y-auto">
        <div class="bg-slate-900 border border-slate-800 w-full max-w-6xl rounded-3xl shadow-2xl overflow-hidden my-4" @click.away="showAuditModal = false">
            <div class="bg-slate-900 border-b border-slate-800 px-6 py-4 flex justify-between items-center">
                <h3 class="text-base font-bold text-white flex items-center gap-2"><i class="fa-solid fa-user-shield text-purple-400"></i> لوحة تتبع نشاط المستخدمين والتدقيق الأمني (Audit Trail)</h3>
                <button @click="showAuditModal = false" class="text-slate-400 hover:text-white text-xl cursor-pointer"><i class="fa-solid fa-xmark"></i></button>
            </div>
            <div class="p-6 space-y-6 max-h-[75vh] overflow-y-auto">
                <div>
                    <h4 class="text-xs font-bold text-purple-400 uppercase tracking-wider mb-3">إحصائيات نشاط الموظفين وسجلات الإدخال</h4>
                    <div class="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
                        <template x-for="(statsObj, uname) in auditSummary" :key="uname">
                            <div class="bg-slate-950 border border-slate-800 p-4 rounded-2xl space-y-3 shadow">
                                <div class="flex justify-between items-center border-b border-slate-800 pb-2">
                                    <span class="font-bold text-emerald-400 text-sm flex items-center gap-1.5"><i class="fa-solid fa-user-tie"></i> <span x-text="uname"></span></span>
                                    <span class="bg-purple-600/20 text-purple-300 px-2.5 py-0.5 rounded-full text-xs font-bold" x-text="'إجمالي السجلات: ' + (statsObj.TOTAL_ADDED_RECORDS || 0)"></span>
                                </div>
                                <div class="grid grid-cols-2 gap-2 text-xs">
                                    <div class="bg-slate-900 p-2 rounded-xl"><span class="text-slate-400 block">إدخال (INSERT):</span><span class="text-blue-400 font-bold text-sm" x-text="statsObj.INSERT || 0"></span></div>
                                    <div class="bg-slate-900 p-2 rounded-xl"><span class="text-slate-400 block">تعديل (UPDATE):</span><span class="text-amber-400 font-bold text-sm" x-text="statsObj.UPDATE || 0"></span></div>
                                    <div class="bg-slate-900 p-2 rounded-xl"><span class="text-slate-400 block">حذف (DELETE):</span><span class="text-rose-400 font-bold text-sm" x-text="statsObj.DELETE || 0"></span></div>
                                    <div class="bg-slate-900 p-2 rounded-xl"><span class="text-slate-400 block">دخول (LOGIN):</span><span class="text-emerald-400 font-bold text-sm" x-text="statsObj.LOGIN || 0"></span></div>
                                </div>
                            </div>
                        </template>
                    </div>
                </div>

                <div class="bg-slate-950 border border-slate-800 rounded-2xl overflow-hidden">
                    <div class="bg-slate-900 px-4 py-3 border-b border-slate-800 text-xs font-bold text-slate-300">سجل العمليات الأخير المفصل</div>
                    <table class="w-full text-right text-xs">
                        <thead>
                            <tr class="bg-slate-900/60 border-b border-slate-800 text-slate-400">
                                <th class="p-3">#</th>
                                <th class="p-3">المستخدم</th>
                                <th class="p-3">نوع العملية</th>
                                <th class="p-3">الجدول</th>
                                <th class="p-3">التفاصيل</th>
                                <th class="p-3">التوقيت</th>
                            </tr>
                        </thead>
                        <tbody class="divide-y divide-slate-800/70">
                            <template x-for="log in auditLogs" :key="log.LogID">
                                <tr class="hover:bg-slate-900/50">
                                    <td class="p-3 text-slate-500" x-text="log.LogID"></td>
                                    <td class="p-3 font-bold text-emerald-400" x-text="log.Username"></td>
                                    <td class="p-3"><span class="px-2 py-0.5 rounded text-[10px] font-bold bg-blue-500/20 text-blue-400" x-text="log.ActionType"></span></td>
                                    <td class="p-3 text-slate-300 font-mono" x-text="log.TargetTable"></td>
                                    <td class="p-3 text-slate-300" x-text="log.Details"></td>
                                    <td class="p-3 text-slate-400 font-mono text-[11px]" x-text="log.Timestamp"></td>
                                </tr>
                            </template>
                        </tbody>
                    </table>
                </div>
            </div>
        </div>
    </div>

    <script>
        function appData() {
            return {
                isLoggedIn: false, currentUser: '', currentRole: '', authToken: '',
                loginForm: { username: '', password: '' },
                tableData: [], stats: {}, currentPage: 1, totalPages: 1, totalRecords: 0,
                searchQuery: '', searchVarCode: '', searchCaseNo: '', searchDecisionNo: '', searchNationalID: '', searchLat: '', searchLon: '', searchOffender: '', searchAddress: '',
                verifiableFilter: '', statusFilter: '', districtFilter: '', vtypeFilter: '', yearFilter: '', loading: false, isExporting: false,
                searchAbortController: null,
                showModal: false, showAuditModal: false, showUsersModal: false, showBackupModal: false, isEditMode: false, currentCaseId: null, selectedCaseId: null, activeTab: 'cases',
                isSaving: false, activeMapPinsCount: 0, shouldAutoFitMap: true, mapCursorCoords: 'Lat: -- | Lon: --',
                jumpCoordsInput: '', measureMode: false, measurePoints: [], measureLayer: null, measureDistanceText: '',
                map: null, markersLayer: null, markersByCaseId: {}, rowsByCaseId: {}, chartInstance: null,
                currentLayer: 'satellite', satelliteLayer: null, labelsLayer: null, streetsLayer: null, mapOfflineNotice: false,
                archiveList: [], archiveIndex: 0,
                auditSummary: {}, auditLogs: [],
                usersList: [], userEditMode: false, currentUserId: null,
                backupsList: [],
                defaultDistricts: [
                    "المرج الغربي", "المرج الشرقية", "المرج البحرية", "المرج القبلية", "كفر ابو صير", "كفر الباشا", "كفر الشرفا", "منطقة زينب الوكيل", "ابو حوشان", "المنية", "العزبه البيضاء", "بركة الحاج", "الاندلس", "العصاره الجديدة", "بركة النصر"
                ],
                defaultViolationTypes: [
                    "بناء بدون ترخيص", "مخالفة ترخيص البناء المنصرف", "تعدي على أملاك الدولة", "تجاوز قيود الارتفاع / زيادة أدوار", "بناء على أرض زراعية", "تغيير استخدام (من سكني إلى تجاري/إداري)", "مخالفة خط التنظيم / البروزات", "عدم الالتزام بالرسومات الهندسية المعتمدة", "استئناف أعمال بعد صدور قرار وقف", "ترميم / تعديل بإنشاءات بدون ترخيص", "هدم بدون ترخيص"
                ],
                userForm: { Username: '', Password: '', FullName: '', Role: 'DataEntry', IsActive: true },
                form: {
                    SerialNo: null, VariableCode: '', VariableDate: '', CaseNumber: '', CaseDate: '', year: new Date().getFullYear(), StopNumber: '', AdminNumber: '', DecisionNumber: '', DecisionDate: '', AreaSize: null, Notes: '', Latitude: '', Longitude: '',
                    OffenderName: '', OffenderNationalID: null, OffenderAddress: '', Phone: null, OffenderNotes: '',
                    StreetName: '', DistrictName: '', FullAddress: '', Landmark: '',
                    ExecutionStatusName: 'تنفيذ جزئي', VerifiableState: 'لم يتم الرفع', InabilityReportNumber: '', InabilityReportDate: '', procedure: '', ExecutionDate: '', ExecutionLevel: '', IsClosed: false, ExecNotes: '',
                    HasAppeal: false, CourtDecision: '', CourtDecisionDate: null, DeputyGovernorDecision: null, DateDeputyGovernorDecision: null, FinalJudgement: null, FinalJudgementDate: null, TheFine: null, NonExecutionNumber: null, DepartmentIssueDate: null, FelonyNumber: null, JudgementNotes: '',
                    ReconciliationNumber: '', ReconciliationDate: '', FineAmount: null, ReconNotes: '',
                    ViolationTypeName: '', ViolationDescription: ''
                },
                normalizeDigitsClient(str) {
                    const ar = "٠١٢٣٤٥٦٧٨٩";
                    const fa = "۰۱۲۳۴۵۶۷۸۹";
                    let out = String(str || '');
                    for (let i = 0; i < 10; i++) {
                        out = out.split(ar[i]).join(String(i)).split(fa[i]).join(String(i));
                    }
                    return out.trim();
                },
                resetAllFilters() {
                    this.searchVarCode = '';
                    this.searchCaseNo = '';
                    this.searchDecisionNo = '';
                    this.searchNationalID = '';
                    this.searchLat = '';
                    this.searchLon = '';
                    this.searchOffender = '';
                    this.searchAddress = '';
                    this.searchQuery = '';
                    this.verifiableFilter = '';
                    this.statusFilter = '';
                    this.districtFilter = '';
                    this.vtypeFilter = '';
                    this.yearFilter = '';
                    this.selectedCaseId = null;
                    this.shouldAutoFitMap = true;
                    this.loadData(1);
                },
                buildFilterQueryString() {
                    let params = new URLSearchParams();
                    if (this.searchQuery && this.searchQuery.trim()) params.append('q', this.searchQuery.trim());
                    if (this.searchVarCode && this.searchVarCode.trim()) params.append('var_code', this.searchVarCode.trim());
                    if (this.searchCaseNo && this.searchCaseNo.trim()) params.append('case_no', this.searchCaseNo.trim());
                    if (this.searchDecisionNo && this.searchDecisionNo.trim()) params.append('decision_no', this.searchDecisionNo.trim());
                    if (this.searchNationalID && this.searchNationalID.trim()) params.append('national_id', this.searchNationalID.trim());
                    if (this.searchLat && this.searchLat.trim()) params.append('lat', this.searchLat.trim());
                    if (this.searchLon && this.searchLon.trim()) params.append('lon', this.searchLon.trim());
                    if (this.searchOffender && this.searchOffender.trim()) params.append('offender', this.searchOffender.trim());
                    if (this.searchAddress && this.searchAddress.trim()) params.append('address', this.searchAddress.trim());
                    if (this.verifiableFilter && this.verifiableFilter.trim()) params.append('verifiable', this.verifiableFilter.trim());
                    if (this.statusFilter && this.statusFilter.trim()) params.append('status', this.statusFilter.trim());
                    if (this.districtFilter && this.districtFilter.trim()) params.append('district', this.districtFilter.trim());
                    if (this.vtypeFilter && this.vtypeFilter.trim()) params.append('vtype', this.vtypeFilter.trim());
                    let cleanYear = this.normalizeDigitsClient(this.yearFilter);
                    if (cleanYear && /^\d+$/.test(cleanYear)) {
                        params.append('year', cleanYear);
                    }
                    return params.toString();
                },
                async login() {
                    try {
                        let res = await fetch('/api/auth/login', {
                            method: 'POST',
                            headers: { 'Content-Type': 'application/json' },
                            body: JSON.stringify(this.loginForm)
                        });
                        let data = await res.json();
                        if (res.ok) {
                            this.isLoggedIn = true;
                            this.authToken = data.access_token;
                            this.currentUser = data.username;
                            this.currentRole = data.role;
                            this.searchNationalID = '';
                            this.yearFilter = '';
                            this.shouldAutoFitMap = true;
                            this.$nextTick(() => {
                                setTimeout(() => {
                                    this.searchNationalID = '';
                                    this.yearFilter = '';
                                }, 120);
                                this.waitForLeafletAndInit(() => {
                                    this.loadStats();
                                    this.loadData(1);
                                });
                            });
                        } else { alert(data.detail || "فشل المصادقة الأمنية"); }
                    } catch(e) { alert("خطأ في الاتصال بالخادم"); }
                },
                waitForLeafletAndInit(cb, attempts = 0) {
                    if (typeof L !== 'undefined') {
                        this.initMap();
                        if (cb) cb();
                        return;
                    }
                    if (attempts < 25) {
                        setTimeout(() => this.waitForLeafletAndInit(cb, attempts + 1), 120);
                    } else {
                        this.mapOfflineNotice = true;
                        if (cb) cb();
                    }
                },
                logout() {
                    if (this.searchAbortController) {
                        try { this.searchAbortController.abort(); } catch (_) {}
                    }
                    this.isLoggedIn = false;
                    this.currentUser = '';
                    this.currentRole = '';
                    this.authToken = '';
                    this.selectedCaseId = null;
                    this.clearMeasurement();
                    this.loginForm = { username: '', password: '' };
                },
                async loadStats() {
                    try {
                        let res = await fetch('/api/stats', { headers: { 'Authorization': 'Bearer ' + this.authToken } });
                        let data = await res.json();
                        if (res.ok && data.status === 'success') {
                            this.stats = data;
                            if (Array.isArray(data.districts) && data.districts.length > 0) {
                                const mergedD = Array.from(new Set([...this.defaultDistricts, ...data.districts]));
                                if (mergedD.length !== this.defaultDistricts.length) this.defaultDistricts = mergedD;
                            }
                            if (Array.isArray(data.violation_types) && data.violation_types.length > 0) {
                                const mergedV = Array.from(new Set([...this.defaultViolationTypes, ...data.violation_types]));
                                if (mergedV.length !== this.defaultViolationTypes.length) this.defaultViolationTypes = mergedV;
                            }
                            this.updateChart(data.status_breakdown || {});
                        }
                    } catch(e) {}
                },
                updateChart(breakdown) {
                    if (typeof Chart === 'undefined') return;
                    const canvas = document.getElementById('statusChart');
                    if (!canvas) return;
                    const labels = Object.keys(breakdown);
                    const values = Object.values(breakdown);
                    if (this.chartInstance) {
                        this.chartInstance.destroy();
                    }
                    this.chartInstance = new Chart(canvas, {
                        type: 'doughnut',
                        data: {
                            labels: labels,
                            datasets: [{
                                data: values,
                                backgroundColor: ['#10b981', '#0ea5e9', '#f59e0b', '#f43f5e', '#8b5cf6', '#06b6d4', '#ec4899', '#84cc16', '#f97316'],
                                borderColor: '#0f172a',
                                borderWidth: 2,
                                hoverOffset: 6
                            }]
                        },
                        options: {
                            responsive: true,
                            maintainAspectRatio: false,
                            cutout: '56%',
                            radius: '84%',
                            layout: { padding: { top: 2, bottom: 2, left: 4, right: 4 } },
                            plugins: {
                                legend: {
                                    position: 'bottom',
                                    labels: {
                                        color: '#cbd5e1',
                                        boxWidth: 10,
                                        padding: 8,
                                        font: { family: 'Cairo', size: 11, weight: '600' }
                                    }
                                }
                            },
                            onClick: (_, elements) => {
                                if (elements && elements.length > 0) {
                                    const clickedLabel = labels[elements[0].index];
                                    this.statusFilter = (this.statusFilter === clickedLabel) ? '' : clickedLabel;
                                    this.shouldAutoFitMap = true;
                                    this.loadData(1);
                                }
                            }
                        }
                    });
                },
                async loadData(page = 1) {
                    if (!this.authToken) return;
                    if (this.searchAbortController) {
                        try { this.searchAbortController.abort(); } catch (_) {}
                    }
                    const controller = new AbortController();
                    this.searchAbortController = controller;

                    this.loading = true;
                    this.currentPage = page;
                    try {
                        let qs = this.buildFilterQueryString();
                        let joiner = qs ? '&' : '';
                        let res = await fetch(`/api/cases/search?${qs}${joiner}page=${page}&limit=50`, {
                            headers: { 'Authorization': 'Bearer ' + this.authToken },
                            signal: controller.signal
                        });
                        let data = await res.json();
                        if (controller.signal.aborted) return;
                        if (res.ok && data.status === 'success') {
                            this.tableData = data.data || [];
                            this.totalRecords = data.total || 0;
                            this.totalPages = data.total_pages || 1;
                            this.updateMapPins(this.tableData);
                        }
                    } catch(e) {
                        if (e && e.name === 'AbortError') return;
                    } finally {
                        if (!controller.signal.aborted) {
                            this.loading = false;
                        }
                    }
                },
                getPinThemeByStatus(statusName, isClosed, verifiable) {
                    const st = String(statusName || '').trim();
                    const vr = String(verifiable || '').trim();
                    if (st.includes('تنفيذ كلي') || st.includes('تم التنفيذ')) {
                        return { top: '#34d399', bottom: '#059669', core: '#047857' };
                    }
                    if (st.includes('تنفيذ جزئي')) {
                        return { top: '#38bdf8', bottom: '#0284c7', core: '#0369a1' };
                    }
                    if (st.includes('موقوف') || st.includes('مراجعة') || st.includes('تصالح') || st.includes('أمنية')) {
                        return { top: '#fbbf24', bottom: '#d97706', core: '#b45309' };
                    }
                    if (st.includes('لم يتم') || vr.includes('تعذر') || isClosed) {
                        return { top: '#fb7185', bottom: '#e11d48', core: '#be123c' };
                    }
                    return { top: '#818cf8', bottom: '#4f46e5', core: '#3730a3' };
                },
                createCleanPinIcon(theme, isSelected = false, uid = '') {
                    const activeClass = isSelected ? 'is-active' : '';
                    const gradId = `pinGrad_${uid || 'def'}`;
                    return L.divIcon({
                        className: 'clean-pin-marker',
                        html: `
                            <div class="clean-pin-box ${activeClass}">
                                <svg viewBox="0 0 28 38" width="28" height="38" xmlns="http://www.w3.org/2000/svg">
                                    <defs>
                                        <linearGradient id="${gradId}" x1="0%" y1="0%" x2="0%" y2="100%">
                                            <stop offset="0%" stop-color="${theme.top}" />
                                            <stop offset="100%" stop-color="${theme.bottom}" />
                                        </linearGradient>
                                    </defs>
                                    <ellipse cx="14" cy="35.5" rx="4.5" ry="1.6" fill="rgba(15,23,42,0.38)" />
                                    <path d="M14 1.5C7.925 1.5 3 6.425 3 12.5c0 8.35 11 21.5 11 21.5s11-13.15 11-21.5C25 6.425 20.075 1.5 14 1.5z"
                                          fill="url(#${gradId})" />
                                    <circle cx="14" cy="12.2" r="4.6" fill="rgba(255,255,255,0.92)" />
                                    <circle cx="14" cy="12.2" r="2.1" fill="${theme.core}" />
                                </svg>
                            </div>
                        `,
                        iconSize: [28, 38],
                        iconAnchor: [14, 36],
                        popupAnchor: [0, -32]
                    });
                },
                ensureMarkersContainer() {
                    if (!this.map || typeof L === 'undefined') return null;
                    if (!this.markersLayer) {
                        if (typeof L.markerClusterGroup === 'function') {
                            this.markersLayer = L.markerClusterGroup({
                                maxClusterRadius: 42,
                                spiderfyOnMaxZoom: true,
                                showCoverageOnHover: false,
                                zoomToBoundsOnClick: true,
                                animate: false,
                                iconCreateFunction: (cluster) => {
                                    const n = cluster.getChildCount();
                                    return L.divIcon({
                                        html: `<div class="sovereign-cluster w-9 h-9 font-mono">${n}</div>`,
                                        className: 'clean-pin-marker',
                                        iconSize: [36, 36],
                                        iconAnchor: [18, 18]
                                    });
                                }
                            }).addTo(this.map);
                        } else {
                            this.markersLayer = L.layerGroup().addTo(this.map);
                        }
                    }
                    return this.markersLayer;
                },
                copyCoordsText(textVal) {
                    if (navigator.clipboard && navigator.clipboard.writeText) {
                        navigator.clipboard.writeText(textVal).catch(() => {});
                    }
                },
                updateMapPins(rows) {
                    if (!this.map || typeof L === 'undefined') return;
                    const container = this.ensureMarkersContainer();
                    if (!container) return;
                    container.clearLayers();
                    this.markersByCaseId = {};
                    this.rowsByCaseId = {};
                    let count = 0;
                    const bounds = [];

                    (rows || []).forEach((r, idx) => {
                        this.rowsByCaseId[r.CaseID] = r;
                        const lat = parseFloat(r.Latitude);
                        const lon = parseFloat(r.Longitude);
                        if (!Number.isNaN(lat) && !Number.isNaN(lon) && Math.abs(lat) <= 90 && Math.abs(lon) <= 180) {
                            const isSel = (this.selectedCaseId === r.CaseID);
                            const theme = this.getPinThemeByStatus(r.ExecutionStatusName, r.IsClosed, r.VerifiableState);
                            const pinIcon = this.createCleanPinIcon(theme, isSel, `${r.CaseID || idx}`);
                            const coordStr = `${lat.toFixed(6)}, ${lon.toFixed(6)}`;
                            const gmapsUrl = `https://www.google.com/maps?q=${lat},${lon}`;

                            const popupHtml = `
                                <div class="text-xs leading-6 min-w-[235px]">
                                    <div class="font-black text-amber-400 border-b border-slate-700/80 pb-1 mb-1.5">${r.OffenderName || 'غير مسجل'}</div>
                                    <div><span class="text-slate-400">رقم المحضر:</span> <strong class="text-sky-300 font-mono">${r.CaseNumber || '-'}</strong></div>
                                    <div><span class="text-slate-400">رقم القرار:</span> <strong class="text-amber-200 font-mono">${r.DecisionNumber || '-'}</strong></div>
                                    <div><span class="text-slate-400">كود المتغير:</span> <strong class="text-emerald-300 font-mono">${r.VariableCode || '-'}</strong></div>
                                    <div><span class="text-slate-400">حالة التنفيذ:</span> <strong class="text-white">${r.ExecutionStatusName || '-'}</strong></div>
                                    <div class="text-slate-300 mt-1">${r.FullAddress || r.OffenderAddress || ''}</div>
                                    <div class="text-[10px] text-slate-400 font-mono mt-1">${coordStr}</div>
                                    <div class="flex items-center gap-1.5 mt-2 pt-1.5 border-t border-slate-800">
                                        <button type="button" onclick="window.dispatchEvent(new CustomEvent('sovereign-pin-edit', { detail: ${r.CaseID} }))" class="bg-amber-600/25 hover:bg-amber-600 text-amber-300 hover:text-white px-2 py-0.5 rounded text-[11px] font-bold cursor-pointer transition">تعديل</button>
                                        <button type="button" onclick="window.dispatchEvent(new CustomEvent('sovereign-pin-copy', { detail: '${coordStr}' }))" class="bg-slate-800 hover:bg-slate-700 text-slate-200 px-2 py-0.5 rounded text-[11px] font-bold cursor-pointer transition">نسخ الإحداثي</button>
                                        <a href="${gmapsUrl}" target="_blank" rel="noopener" class="bg-sky-600/25 hover:bg-sky-600 text-sky-300 hover:text-white px-2 py-0.5 rounded text-[11px] font-bold transition">خرائط جوجل</a>
                                    </div>
                                </div>
                            `;

                            const marker = L.marker([lat, lon], {
                                icon: pinIcon,
                                zIndexOffset: isSel ? 500 : 0
                            }).bindPopup(popupHtml);

                            marker.on('click', () => {
                                this.selectedCaseId = r.CaseID;
                            });

                            container.addLayer(marker);
                            this.markersByCaseId[r.CaseID] = marker;
                            bounds.push([lat, lon]);
                            count++;
                        }
                    });

                    this.activeMapPinsCount = count;
                    this.map.invalidateSize({ pan: false });
                    if (this.shouldAutoFitMap && bounds.length > 0 && this.map._loaded) {
                        this.map.fitBounds(bounds, { padding: [28, 28], maxZoom: 15, animate: false });
                        this.shouldAutoFitMap = false;
                    }
                },
                focusOnMap(row) {
                    this.selectedCaseId = row.CaseID;
                    const lat = parseFloat(row.Latitude);
                    const lon = parseFloat(row.Longitude);
                    if (!this.map || Number.isNaN(lat) || Number.isNaN(lon)) {
                        alert("لا توجد إحداثيات جغرافية صالحة لهذا السجل");
                        return;
                    }
                    this.map.invalidateSize({ pan: false });
                    this.map.setView([lat, lon], 17, { animate: false });
                    const marker = this.markersByCaseId[row.CaseID];
                    if (marker) {
                        if (typeof this.markersLayer.zoomToShowLayer === 'function') {
                            this.markersLayer.zoomToShowLayer(marker, () => marker.openPopup());
                        } else {
                            marker.openPopup();
                        }
                    }
                },
                fitAllVisiblePins() {
                    if (!this.map) return;
                    this.map.invalidateSize({ pan: false });
                    const bounds = L.latLngBounds([]);
                    (this.tableData || []).forEach(r => {
                        const lat = parseFloat(r.Latitude);
                        const lon = parseFloat(r.Longitude);
                        if (!Number.isNaN(lat) && !Number.isNaN(lon)) bounds.extend([lat, lon]);
                    });
                    if (bounds.isValid()) {
                        this.map.fitBounds(bounds, { padding: [28, 28], maxZoom: 15, animate: false });
                    }
                },
                jumpToCoordinates() {
                    if (!this.map || !this.jumpCoordsInput) return;
                    const parts = this.normalizeDigitsClient(this.jumpCoordsInput).split(/[,\s]+/).map(s => s.trim()).filter(Boolean);
                    if (parts.length < 2) {
                        alert("أدخل خط العرض وخط الطول مثل: 31.489788, 30.466545");
                        return;
                    }
                    const lat = parseFloat(parts[0]);
                    const lon = parseFloat(parts[1]);
                    if (Number.isNaN(lat) || Number.isNaN(lon) || Math.abs(lat) > 90 || Math.abs(lon) > 180) {
                        alert("إحداثيات غير صالحة");
                        return;
                    }
                    this.map.invalidateSize({ pan: false });
                    this.map.setView([lat, lon], 16, { animate: false });
                },
                toggleMeasureMode() {
                    this.measureMode = !this.measureMode;
                    if (!this.measureMode) {
                        this.measureDistanceText = this.measureDistanceText || '';
                    } else {
                        this.clearMeasurement();
                        this.measureMode = true;
                        this.measureDistanceText = 'انقر على نقطتين على الخريطة لقياس المسافة';
                    }
                },
                clearMeasurement() {
                    this.measurePoints = [];
                    this.measureDistanceText = '';
                    if (this.measureLayer && this.map) {
                        this.map.removeLayer(this.measureLayer);
                        this.measureLayer = null;
                    }
                },
                switchMapLayer(layerName) {
                    if (!this.map) return;
                    this.currentLayer = layerName;
                    [this.satelliteLayer, this.labelsLayer, this.streetsLayer].forEach(lyr => {
                        if (lyr && this.map.hasLayer(lyr)) this.map.removeLayer(lyr);
                    });
                    if (layerName === 'satellite') {
                        if (this.satelliteLayer) this.satelliteLayer.addTo(this.map);
                    } else if (layerName === 'hybrid') {
                        if (this.satelliteLayer) this.satelliteLayer.addTo(this.map);
                        if (this.labelsLayer) this.labelsLayer.addTo(this.map);
                    } else {
                        if (this.streetsLayer) this.streetsLayer.addTo(this.map);
                    }
                    this.map.invalidateSize({ pan: false });
                },
                captureCurrentLocation() {
                    if (!navigator.geolocation) {
                        alert("المتصفح لا يدعم تحديد الموقع الجغرافي GPS");
                        return;
                    }
                    navigator.geolocation.getCurrentPosition(
                        (pos) => {
                            this.form.Latitude = pos.coords.latitude.toFixed(6);
                            this.form.Longitude = pos.coords.longitude.toFixed(6);
                        },
                        () => { alert("تعذر الحصول على الموقع الحالي، تأكد من السماح بالوصول للموقع"); }
                    );
                },
                async loadCaseArchive(caseId) {
                    this.archiveIndex = 0;
                    try {
                        let res = await fetch(`/api/cases/${caseId}/archive-files`, {
                            headers: { 'Authorization': 'Bearer ' + this.authToken }
                        });
                        let data = await res.json();
                        if (res.ok && data.status === 'success' && Array.isArray(data.files) && data.files.length > 0) {
                            this.archiveList = data.files;
                        } else {
                            this.archiveList = ['لا توجد مستندات مطابقة لهذا السجل'];
                        }
                    } catch(e) {
                        this.archiveList = ['لا توجد مستندات مطابقة لهذا السجل'];
                    }
                },
                async uploadArchiveFile(event) {
                    const file = event.target.files && event.target.files[0];
                    if (!file) return;
                    if (!this.currentCaseId) { alert("يجب حفظ السجل أو فتحه أولاً قبل رفع المستند"); return; }
                    const formData = new FormData();
                    formData.append('file', file);
                    try {
                        let res = await fetch(`/api/cases/${this.currentCaseId}/archive/upload`, {
                            method: 'POST',
                            headers: { 'Authorization': 'Bearer ' + this.authToken },
                            body: formData
                        });
                        let data = await res.json();
                        if (res.ok && data.status === 'success') {
                            alert("✔ تم رفع الملف بنجاح");
                            this.loadCaseArchive(this.currentCaseId);
                        } else { alert(data.detail || data.message || "فشل رفع الملف"); }
                    } catch(e) { alert("خطأ أثناء رفع الملف"); }
                    event.target.value = '';
                },
                async deleteArchiveFile(relPath) {
                    if (!confirm("هل أنت متأكد من حذف هذا الملف من الأرشيف؟")) return;
                    try {
                        let res = await fetch(`/api/archive/file/${relPath}`, {
                            method: 'DELETE',
                            headers: { 'Authorization': 'Bearer ' + this.authToken }
                        });
                        let data = await res.json();
                        if (res.ok && data.status === 'success') {
                            alert("✔ " + data.message);
                            this.loadCaseArchive(this.currentCaseId);
                        } else { alert(data.detail || data.message || "تعذر حذف الملف"); }
                    } catch(e) { alert("خطأ أثناء حذف الملف"); }
                },
                async openOffenderFolder() {
                    if (!this.currentCaseId) { alert("يرجى فتح السجل أولاً"); return; }
                    try {
                        let res = await fetch(`/api/archive/open-folder/${this.currentCaseId}`, {
                            headers: { 'Authorization': 'Bearer ' + this.authToken }
                        });
                        let data = await res.json();
                        if (res.ok) {
                            if (data.message) alert(data.message);
                        } else { alert(data.detail || "تعذر فتح مجلد الأرشيف"); }
                    } catch(e) { alert("خطأ في الاتصال بالخادم"); }
                },
                async scanArchiveDocument() {
                    if(!this.currentCaseId) { alert("يجب حفظ السجل أو فتحه أولاً قبل إجراء المسح الضوئي"); return; }
                    try {
                        let res = await fetch(`/api/cases/${this.currentCaseId}/archive/scan`, {
                            method: 'POST',
                            headers: { 'Authorization': 'Bearer ' + this.authToken }
                        });
                        let data = await res.json();
                        if(res.ok && data.status === 'success') {
                            alert("✔ " + data.message);
                            this.loadCaseArchive(this.currentCaseId);
                        } else { alert(data.detail || data.message || "فشل إجراء المسح الضوئي"); }
                    } catch(e) { alert("حدث خطأ أثناء الاتصال بالماسح الضوئي"); }
                },
                async openBackupModal() {
                    try {
                        let res = await fetch('/api/admin/backups', { headers: { 'Authorization': 'Bearer ' + this.authToken } });
                        let data = await res.json();
                        if(res.ok && data.status === 'success') {
                            this.backupsList = data.backups;
                            this.showBackupModal = true;
                        } else { alert(data.detail || "غير مسموح"); }
                    } catch(e) { alert("تعذر جلب قائمة النسخ الاحتياطية"); }
                },
                async generateBackup() {
                    try {
                        let res = await fetch('/api/admin/backup', {
                            method: 'POST',
                            headers: { 'Authorization': 'Bearer ' + this.authToken }
                        });
                        let data = await res.json();
                        if(res.ok && data.status === 'success') {
                            alert("✔ " + data.message);
                            this.openBackupModal();
                        } else { alert(data.detail || "فشل إنشاء النسخة الاحتياطية"); }
                    } catch(e) { alert("خطأ في الاتصال"); }
                },
                async openUsersModal() {
                    try {
                        let res = await fetch('/api/admin/users', { headers: { 'Authorization': 'Bearer ' + this.authToken } });
                        let data = await res.json();
                        if(res.ok && data.status === 'success') {
                            this.usersList = data.data;
                            this.resetUserForm();
                            this.showUsersModal = true;
                        } else { alert(data.detail || "غير مسموح"); }
                    } catch(e) { alert("تعذر جلب قائمة المستخدمين"); }
                },
                resetUserForm() {
                    this.userEditMode = false;
                    this.currentUserId = null;
                    this.userForm = { Username: '', Password: '', FullName: '', Role: 'DataEntry', IsActive: true };
                },
                editUser(u) {
                    this.userEditMode = true;
                    this.currentUserId = u.UserID;
                    this.userForm = { Username: u.Username, Password: '', FullName: u.FullName, Role: u.Role, IsActive: u.IsActive };
                },
                async saveUser() {
                    try {
                        let url = this.userEditMode ? `/api/admin/users/${this.currentUserId}` : `/api/admin/users`;
                        let method = this.userEditMode ? 'PUT' : 'POST';
                        let res = await fetch(url, {
                            method: method,
                            headers: { 'Content-Type': 'application/json', 'Authorization': 'Bearer ' + this.authToken },
                            body: JSON.stringify(this.userForm)
                        });
                        let data = await res.json();
                        if(res.ok && data.status === 'success') {
                            alert("✔ " + data.message);
                            this.openUsersModal();
                        } else { alert(data.detail || data.message || "خطأ في الصلاحيات"); }
                    } catch(e) { alert("خطأ في حفظ بيانات المستخدم"); }
                },
                async deleteUser(uid) {
                    if(confirm("هل أنت متأكد من حذف هذا المستخدم نهائياً؟")) {
                        try {
                            let res = await fetch(`/api/admin/users/${uid}`, {
                                method: 'DELETE',
                                headers: { 'Authorization': 'Bearer ' + this.authToken }
                            });
                            let data = await res.json();
                            if(res.ok && data.status === 'success') {
                                alert("✔ " + data.message);
                                this.openUsersModal();
                            } else { alert(data.detail || "تعذر الحذف"); }
                        } catch(e) { alert("خطأ أثناء الحذف"); }
                    }
                },
                async openAuditModal() {
                    try {
                        let res = await fetch('/api/users/stats', { headers: { 'Authorization': 'Bearer ' + this.authToken } });
                        let data = await res.json();
                        if(res.ok && data.status === 'success') {
                            this.auditSummary = data.summary;
                            this.auditLogs = data.logs;
                            this.showAuditModal = true;
                        } else { alert(data.detail || "غير مسموح"); }
                    } catch(e) { alert("تعذر جلب سجل التدقيق"); }
                },
                initMap() {
                    if(typeof L === 'undefined') return;
                    if(this.map) {
                        setTimeout(() => { if(this.map && this.map._loaded) this.map.invalidateSize({ pan: false }); }, 150);
                        return;
                    }
                    try {
                        this.map = L.map('map', { zoomAnimation: false, markerZoomAnimation: false, fadeAnimation: false }).setView([30.165, 31.345], 12);
                        this.satelliteLayer = L.tileLayer('https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}', { maxZoom: 19, attribution: 'Esri World Imagery' });
                        this.labelsLayer = L.tileLayer('https://server.arcgisonline.com/ArcGIS/rest/services/Reference/World_Boundaries_and_Places/MapServer/tile/{z}/{y}/{x}', { maxZoom: 19, attribution: 'Esri Reference' });
                        this.streetsLayer = L.tileLayer('https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png', { maxZoom: 19, attribution: 'OpenStreetMap' });

                        this.mapOfflineNotice = !navigator.onLine;
                        const handleTileError = () => { this.mapOfflineNotice = true; };
                        this.satelliteLayer.on('tileerror', handleTileError);
                        this.labelsLayer.on('tileerror', handleTileError);
                        this.streetsLayer.on('tileerror', handleTileError);

                        this.map.on('mousemove', (e) => {
                            this.mapCursorCoords = `Lat: ${e.latlng.lat.toFixed(5)} | Lon: ${e.latlng.lng.toFixed(5)}`;
                        });
                        this.map.on('mouseout', () => {
                            this.mapCursorCoords = 'Lat: -- | Lon: --';
                        });

                        this.map.on('click', (e) => {
                            if (!this.measureMode) return;
                            this.measurePoints.push(e.latlng);
                            if (this.measurePoints.length === 1) {
                                this.measureDistanceText = 'اختر النقطة الثانية لقياس المسافة';
                            } else if (this.measurePoints.length >= 2) {
                                const p1 = this.measurePoints[0];
                                const p2 = this.measurePoints[1];
                                if (this.measureLayer) this.map.removeLayer(this.measureLayer);
                                this.measureLayer = L.polyline([p1, p2], { color: '#38bdf8', weight: 3, dashArray: '6, 6' }).addTo(this.map);
                                const meters = this.map.distance(p1, p2);
                                this.measureDistanceText = meters >= 1000
                                    ? `المسافة: ${(meters / 1000).toFixed(2)} كم`
                                    : `المسافة: ${Math.round(meters)} م`;
                                this.measureMode = false;
                                this.measurePoints = [];
                            }
                        });

                        window.addEventListener('sovereign-pin-edit', (ev) => {
                            const row = this.rowsByCaseId[ev.detail];
                            if (row) this.editCase(row);
                        });
                        window.addEventListener('sovereign-pin-copy', (ev) => {
                            this.copyCoordsText(ev.detail);
                        });

                        window.addEventListener('offline', () => { this.mapOfflineNotice = true; });
                        window.addEventListener('online', () => { this.mapOfflineNotice = false; if(this.map && this.map._loaded) this.map.invalidateSize({ pan: false }); });
                        window.addEventListener('resize', () => { if(this.map && this.map._loaded) this.map.invalidateSize({ pan: false }); });

                        this.satelliteLayer.addTo(this.map);
                        this.ensureMarkersContainer();
                        setTimeout(() => { if(this.map && this.map._loaded) this.map.invalidateSize({ pan: false }); }, 200);
                    } catch(e) {
                        this.mapOfflineNotice = true;
                    }
                },
                async openModal() {
                    this.isEditMode = false;
                    this.currentCaseId = null;
                    this.activeTab = 'cases';
                    this.isSaving = false;
                    let nextSerial = 1;
                    try {
                        let res = await fetch('/api/next-serial', { headers: { 'Authorization': 'Bearer ' + this.authToken } });
                        let d = await res.json();
                        if (res.ok && d.next_serial) nextSerial = d.next_serial;
                    } catch(_) {}
                    this.form.SerialNo = nextSerial;
                    this.form.VariableCode = ''; this.form.VariableDate = ''; this.form.CaseNumber = ''; this.form.CaseDate = ''; this.form.year = new Date().getFullYear(); this.form.StopNumber = ''; this.form.AdminNumber = ''; this.form.DecisionNumber = ''; this.form.DecisionDate = ''; this.form.AreaSize = null; this.form.Notes = ''; this.form.Latitude = ''; this.form.Longitude = '';
                    this.form.OffenderName = ''; this.form.OffenderNationalID = null; this.form.OffenderAddress = ''; this.form.Phone = null; this.form.OffenderNotes = '';
                    this.form.StreetName = ''; this.form.DistrictName = ''; this.form.FullAddress = ''; this.form.Landmark = '';
                    this.form.ExecutionStatusName = 'تنفيذ جزئي'; this.form.VerifiableState = 'لم يتم الرفع'; this.form.InabilityReportNumber = ''; this.form.InabilityReportDate = ''; this.form.procedure = ''; this.form.ExecutionDate = ''; this.form.ExecutionLevel = ''; this.form.IsClosed = false; this.form.ExecNotes = '';
                    this.form.HasAppeal = false; this.form.CourtDecision = ''; this.form.CourtDecisionDate = null; this.form.DeputyGovernorDecision = null; this.form.DateDeputyGovernorDecision = null; this.form.FinalJudgement = null; this.form.FinalJudgementDate = null; this.form.TheFine = null; this.form.NonExecutionNumber = null; this.form.DepartmentIssueDate = null; this.form.FelonyNumber = null; this.form.JudgementNotes = '';
                    this.form.ReconciliationNumber = ''; this.form.ReconciliationDate = ''; this.form.FineAmount = null; this.form.ReconNotes = '';
                    this.form.ViolationTypeName = ''; this.form.ViolationDescription = '';
                    this.archiveList = ['لا توجد مستندات مطابقة لهذا السجل'];
                    this.showModal = true;
                },
                editCase(row) {
                    this.isEditMode = true; this.currentCaseId = row.CaseID; this.activeTab = 'cases'; this.isSaving = false;
                    this.form = {
                        SerialNo: row.SerialNo === '-' ? null : row.SerialNo,
                        VariableCode: row.VariableCode === '-' ? '' : row.VariableCode,
                        VariableDate: row.VariableDate || '',
                        CaseNumber: row.CaseNumber === '-' ? '' : row.CaseNumber,
                        CaseDate: row.CaseDate || '',
                        year: row.year === '-' ? null : row.year,
                        StopNumber: row.StopNumber || '',
                        AdminNumber: row.AdminNumber || '',
                        DecisionNumber: row.DecisionNumber === '-' ? '' : row.DecisionNumber,
                        DecisionDate: row.DecisionDate || '',
                        AreaSize: row.AreaSize || null,
                        Notes: row.Notes || '',
                        Latitude: row.Latitude || '',
                        Longitude: row.Longitude || '',
                        OffenderName: row.OffenderName || '',
                        OffenderNationalID: row.OffenderNationalID || null,
                        OffenderAddress: row.OffenderAddress || '',
                        Phone: row.Phone || null,
                        OffenderNotes: row.OffenderNotes || '',
                        StreetName: row.StreetName || '',
                        DistrictName: row.DistrictName || '',
                        FullAddress: row.FullAddress || '',
                        Landmark: row.Landmark || '',
                        ExecutionStatusName: row.ExecutionStatusName || 'تنفيذ جزئي',
                        VerifiableState: row.VerifiableState || 'لم يتم الرفع',
                        InabilityReportNumber: row.InabilityReportNumber || '',
                        InabilityReportDate: row.InabilityReportDate || '',
                        procedure: row.procedure || '',
                        ExecutionDate: row.ExecutionDate || '',
                        ExecutionLevel: row.ExecutionLevel || '',
                        IsClosed: row.IsClosed || false,
                        ExecNotes: row.ExecNotes || '',
                        HasAppeal: row.HasAppeal || false,
                        CourtDecision: row.CourtDecision || '',
                        CourtDecisionDate: row.CourtDecisionDate || null,
                        DeputyGovernorDecision: row.DeputyGovernorDecision || null,
                        DateDeputyGovernorDecision: row.DateDeputyGovernorDecision || null,
                        FinalJudgement: row.FinalJudgement || null,
                        FinalJudgementDate: row.FinalJudgementDate || null,
                        TheFine: row.TheFine || null,
                        NonExecutionNumber: row.NonExecutionNumber || null,
                        DepartmentIssueDate: row.DepartmentIssueDate || null,
                        FelonyNumber: row.FelonyNumber || null,
                        JudgementNotes: row.JudgementNotes || '',
                        ReconciliationNumber: row.ReconciliationNumber || '',
                        ReconciliationDate: row.ReconciliationDate || '',
                        FineAmount: row.FineAmount || null,
                        ReconNotes: row.ReconNotes || '',
                        ViolationTypeName: row.ViolationTypeName || '',
                        ViolationDescription: row.ViolationDescription || ''
                    };
                    this.loadCaseArchive(row.CaseID);
                    this.showModal = true;
                },
                closeModal() { this.showModal = false; this.isSaving = false; },
                prevArchive() { if (this.archiveIndex > 0) this.archiveIndex--; },
                nextArchive() { if (this.archiveIndex < this.archiveList.length - 1) this.archiveIndex++; },
                async saveCase() {
                    if (this.isSaving) return;
                    this.isSaving = true;
                    try {
                        let url = this.isEditMode ? `/api/cases/${this.currentCaseId}` : `/api/cases`;
                        let method = this.isEditMode ? 'PUT' : 'POST';
                        let payload = Object.assign({}, this.form);
                        if (payload.SerialNo === "" || payload.SerialNo === null || Number.isNaN(Number(payload.SerialNo))) payload.SerialNo = null;
                        else payload.SerialNo = Number(payload.SerialNo);
                        if (payload.year === "" || payload.year === null || Number.isNaN(Number(payload.year))) payload.year = null;
                        else payload.year = Number(payload.year);
                        if (payload.AreaSize === "" || payload.AreaSize === null || Number.isNaN(Number(payload.AreaSize))) payload.AreaSize = null;
                        else payload.AreaSize = Number(payload.AreaSize);
                        if (payload.FineAmount === "" || payload.FineAmount === null || Number.isNaN(Number(payload.FineAmount))) payload.FineAmount = null;
                        else payload.FineAmount = Number(payload.FineAmount);
                        if (payload.OffenderNationalID === "" || payload.OffenderNationalID === null) payload.OffenderNationalID = null;
                        else payload.OffenderNationalID = String(payload.OffenderNationalID).trim();
                        if (payload.Phone === "" || payload.Phone === null) payload.Phone = null;
                        else payload.Phone = String(payload.Phone).trim();
                        ['CourtDecisionDate','DeputyGovernorDecision','DateDeputyGovernorDecision','FinalJudgement','FinalJudgementDate','TheFine','NonExecutionNumber','DepartmentIssueDate','FelonyNumber'].forEach(k => {
                            if (payload[k] === "" || payload[k] === null || Number.isNaN(Number(payload[k]))) payload[k] = null;
                            else payload[k] = Number(payload[k]);
                        });
                        if (payload.VerifiableState !== 'محضر تعذر') {
                            payload.InabilityReportNumber = '';
                            payload.InabilityReportDate = '';
                        } else if (!payload.InabilityReportDate) {
                            payload.InabilityReportDate = '';
                        }

                        let res = await fetch(url, {
                            method: method,
                            headers: { 'Content-Type': 'application/json', 'Authorization': 'Bearer ' + this.authToken },
                            body: JSON.stringify(payload)
                        });
                        let rawText = await res.text();
                        let data = {};
                        try { data = JSON.parse(rawText); } catch(_) { data = { message: rawText }; }
                        if (res.ok && data.status === 'success') {
                            alert("✔ " + data.message);
                            this.closeModal();
                            this.shouldAutoFitMap = true;
                            this.loadData(this.currentPage);
                            this.loadStats();
                        } else {
                            alert("⚠ " + (data.detail || data.message || `خطأ من الخادم (${res.status})`));
                        }
                    } catch (e) {
                        alert("خطأ أثناء حفظ البيانات: " + (e && e.message ? e.message : e));
                    } finally {
                        this.isSaving = false;
                    }
                },
                async deleteCase(id) {
                    if (confirm("هل أنت متأكد من حذف هذا السجل نهائياً؟ سيتم توثيق العملية أمنياً.")) {
                        try {
                            let res = await fetch(`/api/cases/${id}`, {
                                method: 'DELETE',
                                headers: { 'Authorization': 'Bearer ' + this.authToken }
                            });
                            let rawText = await res.text();
                            let data = {};
                            try { data = JSON.parse(rawText); } catch(_) { data = { message: rawText }; }
                            if (res.ok && data.status === 'success') {
                                if (this.selectedCaseId === id) this.selectedCaseId = null;
                                alert("✔ " + data.message);
                                this.loadData(this.currentPage);
                                this.loadStats();
                            } else {
                                alert("⚠ " + (data.detail || data.message || `تعذر الحذف (${res.status})`));
                            }
                        } catch (e) {
                            alert("خطأ أثناء الحذف: " + (e && e.message ? e.message : e));
                        }
                    }
                },
                async downloadProtectedFile(endpointUrl, fallbackFilename) {
                    this.isExporting = true;
                    try {
                        const res = await fetch(endpointUrl, {
                            method: 'GET',
                            headers: { 'Authorization': 'Bearer ' + this.authToken }
                        });
                        if (!res.ok) {
                            let errMsg = `فشل التصدير (${res.status})`;
                            try {
                                const errJson = await res.json();
                                if (errJson.detail) errMsg = errJson.detail;
                            } catch (_) {}
                            alert("⚠ " + errMsg);
                            return;
                        }
                        const blob = await res.blob();
                        const disposition = res.headers.get('Content-Disposition') || '';
                        let filename = fallbackFilename;
                        const utfMatch = disposition.match(/filename\*=UTF-8''([^;]+)/i);
                        const plainMatch = disposition.match(/filename="([^"]+)"/i);
                        if (utfMatch && utfMatch[1]) {
                            filename = decodeURIComponent(utfMatch[1]);
                        } else if (plainMatch && plainMatch[1]) {
                            filename = plainMatch[1];
                        }
                        const objectUrl = window.URL.createObjectURL(blob);
                        const a = document.createElement('a');
                        a.href = objectUrl;
                        a.download = filename;
                        document.body.appendChild(a);
                        a.click();
                        a.remove();
                        setTimeout(() => window.URL.revokeObjectURL(objectUrl), 10000);
                    } catch (e) {
                        alert("حدث خطأ أثناء تحميل الملف: " + (e && e.message ? e.message : e));
                    } finally {
                        this.isExporting = false;
                    }
                },
                exportToExcel() {
                    const qs = this.buildFilterQueryString();
                    this.downloadProtectedFile(`/api/cases/export-excel?${qs}`, 'Sovereign_Violations_Report.xlsx');
                },
                exportToPDF() {
                    const qs = this.buildFilterQueryString();
                    this.downloadProtectedFile(`/api/cases/export-pdf?${qs}`, 'Sovereign_Violations_Report.pdf');
                },
                exportToKML() {
                    const qs = this.buildFilterQueryString();
                    this.downloadProtectedFile(`/api/cases/export-kml?${qs}`, 'Sovereign_Violations.kml');
                },
                async printFilteredReport() {
                    this.isExporting = true;
                    try {
                        const qs = this.buildFilterQueryString();
                        const joiner = qs ? '&' : '';
                        const res = await fetch(`/api/cases/search?${qs}${joiner}page=1&limit=200`, {
                            headers: { 'Authorization': 'Bearer ' + this.authToken }
                        });
                        const data = await res.json();
                        if (!res.ok || data.status !== 'success') {
                            alert(data.detail || "تعذر تجهيز بيانات الطباعة");
                            return;
                        }
                        const rows = data.data || [];
                        const printWin = window.open('', '_blank', 'width=1100,height=800');
                        if (!printWin) {
                            alert("يرجى السماح بالنوافذ المنبثقة (Pop-ups) لفتح صفحة الطباعة");
                            return;
                        }
                        const rowsHtml = rows.map((r, i) => `
                            <tr>
                                <td>${i + 1}</td>
                                <td class="mono">${r.VariableCode || '-'}</td>
                                <td class="mono">${r.CaseNumber || '-'}</td>
                                <td class="mono">${r.DecisionNumber || '-'}</td>
                                <td>${r.OffenderName || 'غير مسجل'}</td>
                                <td>${r.FullAddress || r.OffenderAddress || '-'}</td>
                                <td>${r.ViolationTypeName || '-'}</td>
                                <td>${r.year || '-'}</td>
                                <td>${r.ExecutionStatusName || '-'}</td>
                            </tr>
                        `).join('');

                        printWin.document.write(`
                            <!DOCTYPE html>
                            <html lang="ar" dir="rtl">
                            <head>
                                <meta charset="UTF-8">
                                <title>تقرير طباعة المحاضر والمخالفات</title>
                                <style>
                                    body { font-family: 'Cairo', Tahoma, Arial, sans-serif; margin: 20px; color: #0f172a; }
                                    .header { display: flex; justify-content: space-between; align-items: center; border-bottom: 2px solid #0f172a; padding-bottom: 10px; margin-bottom: 16px; }
                                    h1 { font-size: 18px; margin: 0; }
                                    .meta { font-size: 12px; color: #475569; }
                                    table { width: 100%; border-collapse: collapse; font-size: 12px; }
                                    th, td { border: 1px solid #cbd5e1; padding: 7px 8px; text-align: center; }
                                    th { background: #0f172a; color: #fff; }
                                    tr:nth-child(even) { background: #f8fafc; }
                                    .mono { font-family: monospace; }
                                    @media print { .no-print { display: none; } }
                                </style>
                            </head>
                            <body>
                                <div class="header">
                                    <div>
                                        <h1>تقرير المحاضر والمخالفات (النتائج المفلترة)</h1>
                                        <div class="meta">إجمالي النتائج المطابقة: ${data.total || rows.length} | المعروض للطباعة: ${rows.length}</div>
                                    </div>
                                    <div class="meta">تاريخ الطباعة: ${new Date().toLocaleString('ar-EG')}</div>
                                </div>
                                <table>
                                    <thead>
                                        <tr>
                                            <th>#</th>
                                            <th>كود المتغير</th>
                                            <th>رقم المحضر</th>
                                            <th>رقم القرار</th>
                                            <th>اسم المخالف</th>
                                            <th>العنوان</th>
                                            <th>نوع المخالفة</th>
                                            <th>السنة</th>
                                            <th>حالة التنفيذ</th>
                                        </tr>
                                    </thead>
                                    <tbody>${rowsHtml || '<tr><td colspan="9">لا توجد بيانات مطابقة</td></tr>'}</tbody>
                                </table>
                                <script>window.onload = function() { setTimeout(function() { window.print(); }, 250); };<\/script>
                            </body>
                            </html>
                        `);
                        printWin.document.close();
                    } catch (e) {
                        alert("حدث خطأ أثناء تجهيز الطباعة");
                    } finally {
                        this.isExporting = false;
                    }
                }
            };
        }
    </script>
</body>
</html>
"""
if __name__ == "__main__":
    import uvicorn
    uvicorn.run("main:app", host="0.0.0.0", port=8000, reload=True)
