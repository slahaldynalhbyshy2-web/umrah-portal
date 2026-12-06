import os
import io
import shutil
import uuid
import hmac
import hashlib
import zipfile
from datetime import datetime, date
from typing import Optional
from fastapi import FastAPI, Request, Form, UploadFile, File, HTTPException
from fastapi.responses import HTMLResponse, RedirectResponse, StreamingResponse, FileResponse, JSONResponse, Response
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
import httpx
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from sqlalchemy import create_engine, Column, Integer, String, Date, DateTime
from sqlalchemy.orm import declarative_base, sessionmaker

# ==================== إعدادات الأمان والواتساب ====================
ADMIN_USERNAME = os.getenv("ADMIN_USERNAME", "admin")
ADMIN_PASSWORD = os.getenv("ADMIN_PASSWORD", "Umrah@2026")
SECRET_KEY = os.getenv("SECRET_KEY", "change-this-secret-key-in-production")

# إعدادات WhatsApp Cloud API (اختيارية - إذا لم تُضبط يتم تسجيل الإشعار في السجل دون إيقاف النظام)
WHATSAPP_TOKEN = os.getenv("WHATSAPP_TOKEN", "")
WHATSAPP_PHONE_ID = os.getenv("WHATSAPP_PHONE_ID", "")

UPLOAD_DIR = "uploads"
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs("templates", exist_ok=True)

SQLALCHEMY_DATABASE_URL = "sqlite:///./umrah_system.db"
engine = create_engine(SQLALCHEMY_DATABASE_URL, connect_args={"check_same_thread": False})
SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)
Base = declarative_base()


class UmrahApplication(Base):
    __tablename__ = "applications"

    id = Column(Integer, primary_key=True, index=True)
    tracking_code = Column(String, unique=True, index=True)
    pilgrim_name = Column(String)
    passport_number = Column(String, index=True)
    host_phone = Column(String)
    national_address = Column(String)
    yemen_relative_phone = Column(String)
    expected_entry_date = Column(String)
    expected_exit_date = Column(String)

    passport_img = Column(String)
    iqama_img = Column(String)
    photo_4x6 = Column(String)

    status = Column(String, default="قيد المراجعة الأولية")
    visa_pdf_path = Column(String, nullable=True)
    actual_entry_date = Column(Date, nullable=True)
    actual_exit_date = Column(Date, nullable=True)
    created_at = Column(DateTime, default=datetime.now)


class WhatsAppLog(Base):
    __tablename__ = "whatsapp_logs"

    id = Column(Integer, primary_key=True, index=True)
    tracking_code = Column(String, index=True)
    recipient_phone = Column(String)
    message_text = Column(String)
    delivery_status = Column(String)
    sent_at = Column(DateTime, default=datetime.now)


Base.metadata.create_all(bind=engine)

app = FastAPI(title="بوابة صلاح الدين فلاي - نظام تخليص تأشيرات العمرة")
app.mount("/uploads", StaticFiles(directory=UPLOAD_DIR), name="uploads")
templates = Jinja2Templates(directory="templates")


# ==================== توليد أيقونة PNG حقيقية وتثبيت PWA للأندرويد ====================
def build_png_icon_bytes(size: int = 512) -> bytes:
    try:
        from PIL import Image, ImageDraw

        img = Image.new("RGBA", (size, size), (27, 67, 50, 255))
        draw = ImageDraw.Draw(img)

        # إطار داخلي أنيق باللون الأخضر الفاتح
        margin = int(size * 0.06)
        draw.rounded_rectangle(
            [margin, margin, size - margin, size - margin],
            radius=int(size * 0.16),
            outline=(116, 198, 157, 255),
            width=max(4, int(size * 0.015)),
        )

        # رسم شكل طائرة مبسط وواضح باللون الأبيض في المنتصف
        plane_points = [
            (size * 0.18, size * 0.57),
            (size * 0.82, size * 0.36),
            (size * 0.85, size * 0.43),
            (size * 0.56, size * 0.57),
            (size * 0.68, size * 0.68),
            (size * 0.78, size * 0.66),
            (size * 0.80, size * 0.71),
            (size * 0.60, size * 0.77),
            (size * 0.36, size * 0.65),
            (size * 0.42, size * 0.61),
            (size * 0.52, size * 0.65),
            (size * 0.50, size * 0.57),
            (size * 0.21, size * 0.63),
        ]
        draw.polygon(plane_points, fill=(255, 255, 255, 255))

        buf = io.BytesIO()
        img.save(buf, format="PNG")
        return buf.getvalue()
    except Exception:
        # بديل PNG صالح 1x1 في حال غياب Pillow على بيئة التشغيل
        import base64
        minimal_png_b64 = (
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="
        )
        return base64.b64decode(minimal_png_b64)


@app.get("/icon-512.png")
async def get_icon_512():
    png_bytes = build_png_icon_bytes(512)
    return Response(content=png_bytes, media_type="image/png")


@app.get("/manifest.json")
async def get_manifest():
    manifest_path = os.path.join("static", "manifest.json")
    if os.path.exists(manifest_path):
        return FileResponse(manifest_path, media_type="application/manifest+json")

    return JSONResponse(
        {
            "name": "بوابة صلاح الدين فلاي - تأشيرات العمرة",
            "short_name": "صلاح الدين فلاي",
            "description": "تقديم طلبات تأشيرات العمرة والاستعلام عن حالة التأشيرة وطباعتها",
            "start_url": "/",
            "scope": "/",
            "display": "standalone",
            "orientation": "portrait",
            "background_color": "#f4f6f9",
            "theme_color": "#1b4332",
            "dir": "rtl",
            "lang": "ar",
            "icons": [
                {
                    "src": "/icon-512.png",
                    "sizes": "192x192",
                    "type": "image/png",
                    "purpose": "any",
                },
                {
                    "src": "/icon-512.png",
                    "sizes": "512x512",
                    "type": "image/png",
                    "purpose": "any",
                },
            ],
        },
        media_type="application/manifest+json",
    )


@app.get("/sw.js")
async def get_sw():
    sw_path = "sw.js"
    if os.path.exists(sw_path):
        return FileResponse(sw_path, media_type="application/javascript")
    sw_code = """
const CACHE_NAME = "salah-aldin-fly-v2";
const STATIC_URLS = ["/", "/manifest.json", "/icon-512.png"];

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => cache.addAll(STATIC_URLS)).catch(() => {})
  );
  self.skipWaiting();
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k)))
    )
  );
  self.clients.claim();
});

self.addEventListener("fetch", (event) => {
  if (event.request.method !== "GET") return;
  event.respondWith(
    fetch(event.request).catch(() => caches.match(event.request))
  );
});
""".strip()
    return Response(content=sw_code, media_type="application/javascript")


# ==================== دوال المصادقة للأدمن ====================
def sign_session(username: str) -> str:
    sig = hmac.new(SECRET_KEY.encode(), username.encode(), hashlib.sha256).hexdigest()
    return f"{username}:{sig}"


def verify_session(token: Optional[str]) -> bool:
    if not token or ":" not in token:
        return False
    username, sig = token.split(":", 1)
    expected = hmac.new(SECRET_KEY.encode(), username.encode(), hashlib.sha256).hexdigest()
    return hmac.compare_digest(sig, expected) and username == ADMIN_USERNAME


def is_admin_authenticated(request: Request) -> bool:
    token = request.cookies.get("admin_session")
    return verify_session(token)


# ==================== دوال الملفات والواتساب ====================
def save_upload_file(upload_file: UploadFile) -> str:
    ext = os.path.splitext(upload_file.filename)[1]
    unique_name = f"{uuid.uuid4().hex}{ext}"
    file_path = os.path.join(UPLOAD_DIR, unique_name)
    with open(file_path, "wb") as buffer:
        shutil.copyfileobj(upload_file.file, buffer)
    return f"/uploads/{unique_name}"


def normalize_phone(phone: str, default_country_code: str = "966") -> str:
    digits = "".join(ch for ch in phone if ch.isdigit())
    if digits.startswith("00"):
        digits = digits[2:]
    if digits.startswith("05") and len(digits) == 10:
        return "966" + digits[1:]
    if digits.startswith("7") and len(digits) == 9 and default_country_code == "967":
        return "967" + digits
    if digits.startswith("0") and default_country_code == "967":
        return "967" + digits.lstrip("0")
    return digits


async def send_whatsapp_notification(
    tracking_code: str,
    raw_phone: str,
    message: str,
    default_cc: str = "966",
):
    phone = normalize_phone(raw_phone, default_cc)
    delivery_status = "مسجل محلياً (بانتظار ربط WhatsApp Cloud API)"

    if WHATSAPP_TOKEN and WHATSAPP_PHONE_ID and phone:
        url = f"https://graph.facebook.com/v20.0/{WHATSAPP_PHONE_ID}/messages"
        headers = {
            "Authorization": f"Bearer {WHATSAPP_TOKEN}",
            "Content-Type": "application/json",
        }
        payload = {
            "messaging_product": "whatsapp",
            "to": phone,
            "type": "text",
            "text": {"body": message},
        }
        try:
            async with httpx.AsyncClient(timeout=15.0) as client:
                resp = await client.post(url, headers=headers, json=payload)
                if resp.status_code in (200, 201):
                    delivery_status = "تم الإرسال عبر واتساب بنجاح"
                else:
                    delivery_status = f"فشل الإرسال ({resp.status_code})"
        except Exception as e:
            delivery_status = f"خطأ اتصال: {str(e)[:60]}"

    db = SessionLocal()
    log = WhatsAppLog(
        tracking_code=tracking_code,
        recipient_phone=phone or raw_phone,
        message_text=message,
        delivery_status=delivery_status,
    )
    db.add(log)
    db.commit()
    db.close()


async def notify_stage_change(app_obj: UmrahApplication, new_status: str):
    base_msg = (
        f"مرحباً، تحديث بخصوص طلب العمرة رقم ({app_obj.tracking_code})\n"
        f"اسم المعتمر: {app_obj.pilgrim_name}\n"
        f"رقم الجواز: {app_obj.passport_number}\n"
        f"الحالة الحالية: {new_status}"
    )

    if "أبشر" in new_status:
        msg = (
            f"{base_msg}\n\n"
            f"يرجى من المستضيف الدخول إلى منصة (أبشر) والموافقة على طلب الاستضافة لاستكمال الإجراءات."
        )
        await send_whatsapp_notification(app_obj.tracking_code, app_obj.host_phone, msg, "966")

    elif "سداد الرسوم" in new_status:
        msg = (
            f"{base_msg}\n\n"
            f"تمت موافقة أبشر، وجارٍ استكمال سداد رسوم تأشيرة العمرة وإصدارها."
        )
        await send_whatsapp_notification(app_obj.tracking_code, app_obj.host_phone, msg, "966")
        await send_whatsapp_notification(app_obj.tracking_code, app_obj.yemen_relative_phone, msg, "967")

    elif "إصدار التأشيرة" in new_status:
        msg = (
            f"{base_msg}\n\n"
            f"تم إصدار تأشيرة العمرة بنجاح. يمكن الاستعلام وطباعة ملف التأشيرة (PDF) عبر بوابة الاستعلام باستخدام رقم الجواز أو رقم الطلب."
        )
        await send_whatsapp_notification(app_obj.tracking_code, app_obj.yemen_relative_phone, msg, "967")
        await send_whatsapp_notification(app_obj.tracking_code, app_obj.host_phone, msg, "966")

    else:
        await send_whatsapp_notification(app_obj.tracking_code, app_obj.yemen_relative_phone, base_msg, "967")


# ==================== حساب مدة الـ 90 يوم وتنبيه الـ 85 يوم ====================
def calculate_stay_alert(actual_entry: Optional[date], actual_exit: Optional[date]):
    if not actual_entry:
        return {"days_passed": None, "days_remaining": None, "alert": "لم يدخل المنفذ بعد", "level": "secondary"}
    if actual_exit:
        return {"days_passed": None, "days_remaining": 0, "alert": "غادر المملكة بسلام", "level": "success"}

    today = date.today()
    days_passed = (today - actual_entry).days
    days_remaining = 90 - days_passed

    if days_passed >= 90:
        return {
            "days_passed": days_passed,
            "days_remaining": days_remaining,
            "alert": f"خطر! تجاوز مدة 90 يوماً ({days_passed} يوم)",
            "level": "danger",
        }
    elif days_passed >= 85:
        return {
            "days_passed": days_passed,
            "days_remaining": days_remaining,
            "alert": f"تنبيه عاجل! أكمل {days_passed} يوم (متبقي {days_remaining} أيام على الـ 90 يوم)",
            "level": "warning",
        }
    else:
        return {
            "days_passed": days_passed,
            "days_remaining": days_remaining,
            "alert": f"داخل المملكة ({days_passed} يوم / متبقي {days_remaining} يوم)",
            "level": "info",
        }


# ==================== واجهات العميل ====================
@app.get("/", response_class=HTMLResponse)
def client_home(request: Request, query: Optional[str] = None, success_code: Optional[str] = None):
    db = SessionLocal()
    searched_app = None
    stay_info = None
    not_found = False

    if query:
        q = query.strip()
        searched_app = db.query(UmrahApplication).filter(
            (UmrahApplication.tracking_code == q) | (UmrahApplication.passport_number == q)
        ).first()
        if searched_app:
            stay_info = calculate_stay_alert(searched_app.actual_entry_date, searched_app.actual_exit_date)
        else:
            not_found = True

    db.close()
    return templates.TemplateResponse(
        request=request,
        name="client.html",
        context={
            "searched_app": searched_app,
            "stay_info": stay_info,
            "not_found": not_found,
            "success_code": success_code,
        },
    )


@app.post("/submit")
async def submit_application(
    pilgrim_name: str = Form(...),
    passport_number: str = Form(...),
    host_phone: str = Form(...),
    national_address: str = Form(...),
    yemen_relative_phone: str = Form(...),
    expected_entry_date: str = Form(...),
    expected_exit_date: str = Form(...),
    passport_img: UploadFile = File(...),
    iqama_img: UploadFile = File(...),
    photo_4x6: UploadFile = File(...),
):
    db = SessionLocal()
    tracking_code = f"UMR-{uuid.uuid4().hex[:6].upper()}"

    new_app = UmrahApplication(
        tracking_code=tracking_code,
        pilgrim_name=pilgrim_name,
        passport_number=passport_number.strip(),
        host_phone=host_phone,
        national_address=national_address,
        yemen_relative_phone=yemen_relative_phone,
        expected_entry_date=expected_entry_date,
        expected_exit_date=expected_exit_date,
        passport_img=save_upload_file(passport_img),
        iqama_img=save_upload_file(iqama_img),
        photo_4x6=save_upload_file(photo_4x6),
        status="قيد المراجعة الأولية",
    )
    db.add(new_app)
    db.commit()
    db.refresh(new_app)
    db.close()

    await send_whatsapp_notification(
        tracking_code,
        yemen_relative_phone,
        f"تم استلام طلب تأشيرة العمرة للمعتمر ({pilgrim_name}) برقم متابعة: {tracking_code}",
        "967",
    )
    return RedirectResponse(url=f"/?success_code={tracking_code}", status_code=303)


# ==================== تسجيل الدخول والخروج للأدمن ====================
@app.get("/admin/login", response_class=HTMLResponse)
def admin_login_page(request: Request, error: Optional[str] = None):
    if is_admin_authenticated(request):
        return RedirectResponse(url="/admin", status_code=303)
    return templates.TemplateResponse(
        request=request,
        name="admin_login.html",
        context={"error": error},
    )


@app.post("/admin/login")
def admin_login_submit(username: str = Form(...), password: str = Form(...)):
    if username == ADMIN_USERNAME and password == ADMIN_PASSWORD:
        response = RedirectResponse(url="/admin", status_code=303)
        response.set_cookie(
            key="admin_session",
            value=sign_session(username),
            httponly=True,
            samesite="lax",
            max_age=60 * 60 * 24,
        )
        return response
    return RedirectResponse(url="/admin/login?error=1", status_code=303)


@app.get("/admin/logout")
def admin_logout():
    response = RedirectResponse(url="/admin/login", status_code=303)
    response.delete_cookie("admin_session")
    return response


# ==================== واجهات الأدمن المحمية ====================
@app.get("/admin", response_class=HTMLResponse)
def admin_dashboard(
    request: Request,
    q: Optional[str] = None,
    status_filter: Optional[str] = "ALL",
    alert_filter: Optional[str] = "ALL",
):
    if not is_admin_authenticated(request):
        return RedirectResponse(url="/admin/login", status_code=303)

    db = SessionLocal()
    query = db.query(UmrahApplication)

    if status_filter and status_filter != "ALL":
        query = query.filter(UmrahApplication.status == status_filter)

    if q and q.strip():
        term = f"%{q.strip()}%"
        query = query.filter(
            (UmrahApplication.pilgrim_name.ilike(term))
            | (UmrahApplication.passport_number.ilike(term))
            | (UmrahApplication.tracking_code.ilike(term))
            | (UmrahApplication.host_phone.ilike(term))
            | (UmrahApplication.yemen_relative_phone.ilike(term))
        )

    apps = query.order_by(UmrahApplication.id.desc()).all()
    logs = db.query(WhatsAppLog).order_by(WhatsAppLog.id.desc()).limit(30).all()

    enriched_apps = []
    for a in apps:
        stay = calculate_stay_alert(a.actual_entry_date, a.actual_exit_date)
        if alert_filter == "ALERT_85":
            if stay["days_passed"] is None or stay["days_passed"] < 85 or a.actual_exit_date is not None:
                continue
        enriched_apps.append({
            "data": a,
            "stay": stay,
        })

    db.close()
    return templates.TemplateResponse(
        request=request,
        name="admin.html",
        context={
            "apps": enriched_apps,
            "logs": logs,
            "q": q or "",
            "status_filter": status_filter or "ALL",
            "alert_filter": alert_filter or "ALL",
        },
    )


@app.post("/admin/update/{app_id}")
async def admin_update_application(
    request: Request,
    app_id: int,
    status: str = Form(...),
    actual_entry_date: Optional[str] = Form(None),
    actual_exit_date: Optional[str] = Form(None),
    visa_pdf: Optional[UploadFile] = File(None),
):
    if not is_admin_authenticated(request):
        return RedirectResponse(url="/admin/login", status_code=303)

    db = SessionLocal()
    application = db.query(UmrahApplication).filter(UmrahApplication.id == app_id).first()
    if not application:
        db.close()
        raise HTTPException(status_code=404, detail="الطلب غير موجود")

    old_status = application.status
    application.status = status

    if actual_entry_date:
        application.actual_entry_date = datetime.strptime(actual_entry_date, "%Y-%m-%d").date()
    else:
        application.actual_entry_date = None

    if actual_exit_date:
        application.actual_exit_date = datetime.strptime(actual_exit_date, "%Y-%m-%d").date()
    else:
        application.actual_exit_date = None

    if visa_pdf and visa_pdf.filename:
        application.visa_pdf_path = save_upload_file(visa_pdf)
        application.status = "تم إصدار التأشيرة"

    final_status = application.status
    db.commit()
    db.refresh(application)
    db.close()

    if final_status != old_status or (visa_pdf and visa_pdf.filename):
        await notify_stage_change(application, final_status)

    stay = calculate_stay_alert(application.actual_entry_date, application.actual_exit_date)
    if stay["days_passed"] is not None and stay["days_passed"] >= 85 and not application.actual_exit_date:
        alert_msg = (
            f"تنبيه هام بخصوص مدة الإقامة (حد الـ 90 يوماً):\n"
            f"المعتمر: {application.pilgrim_name} (جواز: {application.passport_number})\n"
            f"أكمل {stay['days_passed']} يوماً منذ دخوله المنفذ السعودي، والمتبقي {stay['days_remaining']} أيام فقط."
        )
        await send_whatsapp_notification(application.tracking_code, application.yemen_relative_phone, alert_msg, "967")
        await send_whatsapp_notification(application.tracking_code, application.host_phone, alert_msg, "966")

    return RedirectResponse(url="/admin", status_code=303)


@app.post("/admin/create")
async def admin_create_application(
    request: Request,
    pilgrim_name: str = Form(...),
    passport_number: str = Form(...),
    host_phone: str = Form(...),
    national_address: str = Form(...),
    yemen_relative_phone: str = Form(...),
    expected_entry_date: str = Form(...),
    expected_exit_date: str = Form(...),
    passport_img: UploadFile = File(...),
    iqama_img: UploadFile = File(...),
    photo_4x6: UploadFile = File(...),
    visa_pdf: Optional[UploadFile] = File(None),
):
    if not is_admin_authenticated(request):
        return RedirectResponse(url="/admin/login", status_code=303)

    db = SessionLocal()
    tracking_code = f"UMR-{uuid.uuid4().hex[:6].upper()}"
    visa_path = save_upload_file(visa_pdf) if (visa_pdf and visa_pdf.filename) else None
    initial_status = "تم إصدار التأشيرة" if visa_path else "تم الرفع في الموقع (بانتظار أبشر)"

    new_app = UmrahApplication(
        tracking_code=tracking_code,
        pilgrim_name=pilgrim_name,
        passport_number=passport_number.strip(),
        host_phone=host_phone,
        national_address=national_address,
        yemen_relative_phone=yemen_relative_phone,
        expected_entry_date=expected_entry_date,
        expected_exit_date=expected_exit_date,
        passport_img=save_upload_file(passport_img),
        iqama_img=save_upload_file(iqama_img),
        photo_4x6=save_upload_file(photo_4x6),
        visa_pdf_path=visa_path,
        status=initial_status,
    )
    db.add(new_app)
    db.commit()
    db.refresh(new_app)
    db.close()

    await notify_stage_change(new_app, initial_status)
    return RedirectResponse(url="/admin", status_code=303)


# ==================== تصدير Excel والنسخ الاحتياطي ====================
@app.get("/admin/export/excel")
def admin_export_excel(request: Request, status_filter: Optional[str] = None):
    if not is_admin_authenticated(request):
        return RedirectResponse(url="/admin/login", status_code=303)

    db = SessionLocal()
    query = db.query(UmrahApplication).order_by(UmrahApplication.id.asc())
    if status_filter and status_filter != "ALL":
        query = query.filter(UmrahApplication.status == status_filter)
    apps = query.all()
    db.close()

    wb = Workbook()
    ws = wb.active
    ws.title = "كشف طلبات العمرة"
    ws.sheet_view.rightToLeft = True

    headers = [
        "رقم الطلب",
        "اسم المعتمر",
        "رقم الجواز",
        "جوال المستضيف (أبشر)",
        "العنوان الوطني للمستضيف",
        "جوال قريب باليمن",
        "الدخول المتوقع",
        "الخروج المتوقع",
        "الدخول الفعلي للمنفذ",
        "الخروج الفعلي",
        "الأيام المنقضية",
        "المتبقي من 90 يوم",
        "حالة التنبيه (85 يوم)",
        "حالة الطلب",
        "ملف التأشيرة PDF",
        "صورة الجواز",
        "إقامة المستضيف",
        "صورة 4×6",
        "تاريخ التسجيل",
    ]

    header_fill = PatternFill(start_color="1B4332", end_color="1B4332", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)

    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 28

    for a in apps:
        stay = calculate_stay_alert(a.actual_entry_date, a.actual_exit_date)
        row_data = [
            a.tracking_code,
            a.pilgrim_name,
            a.passport_number,
            a.host_phone,
            a.national_address,
            a.yemen_relative_phone,
            a.expected_entry_date,
            a.expected_exit_date,
            str(a.actual_entry_date) if a.actual_entry_date else "",
            str(a.actual_exit_date) if a.actual_exit_date else "",
            stay["days_passed"] if stay["days_passed"] is not None else "",
            stay["days_remaining"] if stay["days_remaining"] is not None else "",
            stay["alert"],
            a.status,
            a.visa_pdf_path or "",
            a.passport_img or "",
            a.iqama_img or "",
            a.photo_4x6 or "",
            a.created_at.strftime("%Y-%m-%d %H:%M") if a.created_at else "",
        ]
        ws.append(row_data)
        for col_idx in range(1, len(headers) + 1):
            c = ws.cell(row=ws.max_row, column=col_idx)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for column_cells in ws.columns:
        max_len = 0
        col_letter = column_cells[0].column_letter
        for cell in column_cells:
            val_len = len(str(cell.value or ""))
            if val_len > max_len:
                max_len = val_len
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 38)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    filename = f"umrah_applications_{date.today().isoformat()}.xlsx"
    return StreamingResponse(
        output,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.get("/admin/backup/zip")
def admin_backup_zip(request: Request):
    if not is_admin_authenticated(request):
        return RedirectResponse(url="/admin/login", status_code=303)

    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        db_file = "umrah_system.db"
        if os.path.exists(db_file):
            zf.write(db_file, arcname=db_file)

        for root, _, files in os.walk(UPLOAD_DIR):
            for fname in files:
                full_path = os.path.join(root, fname)
                rel_path = os.path.relpath(full_path, ".")
                zf.write(full_path, arcname=rel_path)

    zip_buffer.seek(0)
    backup_name = f"umrah_backup_{datetime.now().strftime('%Y%m%d_%H%M')}.zip"
    return StreamingResponse(
        zip_buffer,
        media_type="application/zip",
        headers={"Content-Disposition": f'attachment; filename="{backup_name}"'},
    )
