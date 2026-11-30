import io
from datetime import datetime, date
from flask import Flask, render_template, request, redirect, url_for, session, send_file, flash
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import inspect, text, or_
from werkzeug.security import generate_password_hash, check_password_hash
from reportlab.lib.pagesizes import letter, landscape
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image, KeepTogether, PageBreak
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import os
from werkzeug.utils import secure_filename
from PIL import Image as PilImage
import zipfile
import secrets
import math
from xml.sax.saxutils import escape

app = Flask(__name__)
_db_url = os.environ.get('DATABASE_URL', 'sqlite:///colegio.db')
if _db_url.startswith('postgres://'):  # Heroku/Render entregan 'postgres://', SQLAlchemy exige 'postgresql://'
    _db_url = _db_url.replace('postgres://', 'postgresql://', 1)
app.config['SQLALCHEMY_DATABASE_URI'] = _db_url
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

debug_activo = os.environ.get('FLASK_DEBUG', 'false').strip().lower() in ('1', 'true', 'yes', 'on')

secret_key_env = (os.environ.get('SECRET_KEY') or '').strip()
if secret_key_env:
    app.config['SECRET_KEY'] = secret_key_env
elif not debug_activo and os.environ.get('REQUIRE_SECRET_KEY', '').strip().lower() in ('1', 'true', 'yes', 'on'):
    raise RuntimeError('Debes configurar la variable de entorno SECRET_KEY antes de iniciar la aplicación.')
else:
    # Clave estable de desarrollo local si no se pasa SECRET_KEY por entorno
    app.config['SECRET_KEY'] = 'dev-only-secret-key-cambiar-en-produccion'

app.config['MAX_CONTENT_LENGTH'] = 5 * 1024 * 1024

db = SQLAlchemy(app)



# Lista única de grados (usar siempre esta en rutas y plantillas)
GRADOS = [
    'Pre-kinder', 'Kínder', 'Preparatoria',
    '1ro Primaria', '2do Primaria', '3ro Primaria',
    '4to Primaria', '5to Primaria', '6to Primaria'
]

MESES_COLEGIATURA = {
    'Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo',
    'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre'
}
# -----------------------------------------------------------------------------
# MATERIAS POR NIVEL
# -----------------------------------------------------------------------------
MATERIAS_PREPRIMARIA = [
    'Destrezas de Aprendizaje Matemático',
    'Destrezas de Comunicación y Lenguaje',
    'Educación para la Ciencia y la Ciudadanía',
    'Educación Artística: Educación Musical y Artes Visuales',
    'Educación Física',
    'Inglés',
    'Educación Cristiana',
    'Conducta',
    'Asistencia',
]

MATERIAS_PRIMARIA_BAJA = [
    'Comunicación y Lenguaje L1 (Idioma Materno)',
    'Comunicación y Lenguaje L2 (Segundo Idioma)',
    'Comunicación y Lenguaje L3 (Tercer Idioma)',
    'Matemáticas',
    'Medio Social y Natural',
    'Ciencias Naturales y Tecnología',
    'Ciencias Sociales',
    'Expresión Artística',
    'Educación Física',
    'Formación Ciudadana',
    'Educación Cristiana',
    'Conducta',
    'Asistencia',
]

MATERIAS_PRIMARIA_ALTA = [
    'Comunicación y Lenguaje L1 (Idioma Materno)',
    'Comunicación y Lenguaje L2 (Segundo Idioma)',
    'Comunicación y Lenguaje L3 (Tercer Idioma)',
    'Matemáticas',
    'Medio Social y Natural',
    'Ciencias Naturales y Tecnología',
    'Ciencias Sociales',
    'Expresión Artística',
    'Educación Física',
    'Formación Ciudadana',
    'Productividad y Desarrollo',
    'Educación Cristiana',
    'Conducta',
    'Asistencia',
]

def obtener_materias_por_grado(grado):
    if grado in ['Pre-kinder', 'Kínder', 'Preparatoria', 'Preprimaria']:
        return MATERIAS_PREPRIMARIA
    if grado in ['1ro Primaria', '2do Primaria', '3ro Primaria']:
        return MATERIAS_PRIMARIA_BAJA
    return MATERIAS_PRIMARIA_ALTA


@app.context_processor
def inject_csrf_token():
    if '_csrf_token' not in session:
        session['_csrf_token'] = secrets.token_hex(32)
    return {'csrf_token': session['_csrf_token']}

@app.before_request
def cargar_usuario_y_verificar_csrf():
    if 'user_id' in session:
        usuario_actual = Usuario.query.get(session['user_id'])
        if not usuario_actual:
            session.clear()
            if request.endpoint not in ('login', 'static'):
                flash('Tu sesión ya no es válida. Inicia sesión nuevamente.', 'error')
                return redirect(url_for('login'))
        else:
            session['username'] = usuario_actual.username
            session['rol'] = usuario_actual.rol
            session['grado_asignado'] = usuario_actual.grado_asignado

    if request.method == 'POST':
        token_sesion = session.get('_csrf_token')
        token_form = request.form.get('_csrf_token') or request.headers.get('X-CSRFToken')
        if not token_sesion or not token_form or not secrets.compare_digest(token_sesion, token_form):
            flash('La sesión del formulario expiró o no es válida. Intenta de nuevo.', 'error')
            return redirect(request.referrer or url_for('dashboard'))
# -----------------------------------------------------------------------------
# MODELOS
# -----------------------------------------------------------------------------
class Usuario(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(80), unique=True, nullable=False)
    password = db.Column(db.String(255), nullable=False)
    rol = db.Column(db.String(20), nullable=False)  # admin o maestro
    grado_asignado = db.Column(db.String(50), nullable=True)

class Pago(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    concepto = db.Column(db.String(100), nullable=False)
    monto = db.Column(db.Float, nullable=False)
    mes_aplicado = db.Column(db.String(50), nullable=True)
    fecha = db.Column(db.String(50), nullable=False)
    persona_que_pago = db.Column(db.String(150), nullable=True)
    anio_escolar = db.Column(db.Integer, default=lambda: obtener_anio_escolar_actual(), nullable=False)
    estudiante_id = db.Column(db.Integer, db.ForeignKey('estudiante.id'), nullable=False)
    estado = db.Column(db.String(20), default='Activo', nullable=False) 
    motivo_anulacion = db.Column(db.Text, nullable=True)
    anulado_por = db.Column(db.String(80), nullable=True)
    anulado_en = db.Column(db.String(50), nullable=True)
    editado_por = db.Column(db.String(80), nullable=True)
    editado_en = db.Column(db.String(50), nullable=True)
    
class Estudiante(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    nombre = db.Column(db.String(150), nullable=False)
    cui = db.Column(db.String(20), nullable=True)                  
    fecha_nacimiento = db.Column(db.Date, nullable=True)          
    grado = db.Column(db.String(50), nullable=False)
    genero = db.Column(db.String(20), nullable=True)              
    
    # Datos familiares y de contacto
    padre = db.Column(db.String(150), nullable=True)              
    madre = db.Column(db.String(150), nullable=True)              
    tutor = db.Column(db.String(150), nullable=True)              
    telefono = db.Column(db.String(30), nullable=True)            
    direccion = db.Column(db.String(250), nullable=True)          
    
    # Datos médicos
    tipo_sangre = db.Column(db.String(10), nullable=True)         
    alergias_enfermedades = db.Column(db.Text, nullable=True)     
    
    # Multimedia y estados
    foto = db.Column(db.String(255), nullable=True)               
    estado_academico = db.Column(db.String(20), default='Activo', nullable=False)
    estado_pago = db.Column(db.String(20), default='Al día', nullable=False)

    notas = db.relationship(
        'Nota', backref='estudiante', lazy=True,
        cascade='all, delete-orphan'
    )
    pagos = db.relationship(
        'Pago', backref='estudiante', lazy=True,
        cascade='all, delete-orphan'
    )

    @property
    def edad(self):
        if not self.fecha_nacimiento:
            return 0
        from datetime import date
        today = date.today()
        return today.year - self.fecha_nacimiento.year - ((today.month, today.day) < (self.fecha_nacimiento.month, self.fecha_nacimiento.day))


class Nota(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    materia = db.Column(db.String(120), nullable=False)
    bimestre_1 = db.Column(db.Float, default=0.0, nullable=False)
    bimestre_2 = db.Column(db.Float, default=0.0, nullable=False)
    bimestre_3 = db.Column(db.Float, default=0.0, nullable=False)
    bimestre_4 = db.Column(db.Float, default=0.0, nullable=False)
    promedio_final = db.Column(db.Float, default=0.0, nullable=False)
    anio_escolar = db.Column(db.Integer, default=lambda: obtener_anio_escolar_actual(), nullable=False)
    cerrado = db.Column(db.Boolean, default=False, nullable=False)
    estado_aprobacion = db.Column(db.String(20), default='Pendiente', nullable=False)
    grado = db.Column(db.String(50), nullable=True)  # grado que cursaba el alumno en ese año
    estudiante_id = db.Column(db.Integer, db.ForeignKey('estudiante.id'), nullable=False)


class ConfiguracionSistema(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    anio_escolar_actual = db.Column(db.Integer, nullable=False, default=2026)

def obtener_anio_escolar_actual():
    try:
        config = ConfiguracionSistema.query.first()
        if config and config.anio_escolar_actual:
            return int(config.anio_escolar_actual)
    except Exception:
        pass
    return 2026


@app.context_processor
def inject_anio_escolar():
    anio = obtener_anio_escolar_actual()
    return {
        'anio_escolar_actual': anio,
        'anio_activo': anio,
    }

def ciclo_esta_cerrado(anio):
    try:
        anio_int = int(anio)
    except (TypeError, ValueError):
        return False

    anio_actual = obtener_anio_escolar_actual()
    if anio_int >= anio_actual:
        return False

    tiene_notas_cerradas = Nota.query.filter_by(anio_escolar=anio_int, cerrado=True).count() > 0
    tiene_notas_abiertas = Nota.query.filter_by(anio_escolar=anio_int, cerrado=False).count() > 0
    return tiene_notas_cerradas and not tiene_notas_abiertas

@app.errorhandler(404)
def pagina_no_encontrada(e):
    return render_template('404.html'), 404

@app.errorhandler(500)
def error_interno_servidor(e):
    return render_template('500.html'), 500

@app.errorhandler(413)
def archivo_demasiado_grande(e):
    flash('La imagen excede el tamaño máximo permitido de 5 MB.', 'error')
    return redirect(request.referrer or url_for('dashboard'))

# -----------------------------------------------------------------------------
# MIGRACIÓN DE ESQUEMA Y DATOS INICIALES
# -----------------------------------------------------------------------------
def migrar_esquema_existente():
    inspector = inspect(db.engine)
    tablas = inspector.get_table_names()

    if 'estudiante' in tablas:
        columnas = {col['name'] for col in inspector.get_columns('estudiante')}
        if 'estado_academico' not in columnas:
            db.session.execute(text(
                "ALTER TABLE estudiante ADD COLUMN estado_academico VARCHAR(20) NOT NULL DEFAULT 'Activo'"
            ))
        if 'cui' not in columnas:
            db.session.execute(text("ALTER TABLE estudiante ADD COLUMN cui VARCHAR(20)"))
        if 'fecha_nacimiento' not in columnas:
            db.session.execute(text("ALTER TABLE estudiante ADD COLUMN fecha_nacimiento DATE"))
        if 'genero' not in columnas:
            db.session.execute(text("ALTER TABLE estudiante ADD COLUMN genero VARCHAR(20)"))
        if 'padre' not in columnas:
            db.session.execute(text("ALTER TABLE estudiante ADD COLUMN padre VARCHAR(150)"))
        if 'madre' not in columnas:
            db.session.execute(text("ALTER TABLE estudiante ADD COLUMN madre VARCHAR(150)"))
        if 'tutor' not in columnas:
            db.session.execute(text("ALTER TABLE estudiante ADD COLUMN tutor VARCHAR(150)"))
        if 'telefono' not in columnas:
            db.session.execute(text("ALTER TABLE estudiante ADD COLUMN telefono VARCHAR(30)"))
        if 'direccion' not in columnas:
            db.session.execute(text("ALTER TABLE estudiante ADD COLUMN direccion VARCHAR(250)"))
        if 'tipo_sangre' not in columnas:
            db.session.execute(text("ALTER TABLE estudiante ADD COLUMN tipo_sangre VARCHAR(10)"))
        if 'alergias_enfermedades' not in columnas:
            db.session.execute(text("ALTER TABLE estudiante ADD COLUMN alergias_enfermedades TEXT"))
        if 'foto' not in columnas:
            db.session.execute(text("ALTER TABLE estudiante ADD COLUMN foto VARCHAR(255)"))

    if 'nota' in tablas:
        columnas = {col['name'] for col in inspector.get_columns('nota')}
        if 'anio_escolar' not in columnas:
            db.session.execute(text(
                f'ALTER TABLE nota ADD COLUMN anio_escolar INTEGER NOT NULL DEFAULT {obtener_anio_escolar_actual()}'
            ))
        if 'cerrado' not in columnas:
            _falso = 'FALSE' if db.engine.dialect.name == 'postgresql' else '0'
            db.session.execute(text(f'ALTER TABLE nota ADD COLUMN cerrado BOOLEAN NOT NULL DEFAULT {_falso}'))
        if 'grado' not in columnas:
            db.session.execute(text("ALTER TABLE nota ADD COLUMN grado VARCHAR(50)"))
            # Relleno inicial: el grado actual del alumno (correcto si aún no se ha cerrado ningún ciclo)
            db.session.execute(text(
                "UPDATE nota SET grado = (SELECT grado FROM estudiante WHERE estudiante.id = nota.estudiante_id)"
            ))
            
    if 'pago' in tablas:
        columnas = {col['name'] for col in inspector.get_columns('pago')}
        if 'estado' not in columnas:
            db.session.execute(text(
                "ALTER TABLE pago ADD COLUMN estado VARCHAR(20) NOT NULL DEFAULT 'Activo'"
            ))
        if 'motivo_anulacion' not in columnas:
            db.session.execute(text("ALTER TABLE pago ADD COLUMN motivo_anulacion TEXT"))
        if 'anulado_por' not in columnas:
            db.session.execute(text("ALTER TABLE pago ADD COLUMN anulado_por VARCHAR(80)"))
        if 'anulado_en' not in columnas:
            db.session.execute(text("ALTER TABLE pago ADD COLUMN anulado_en VARCHAR(50)"))
        if 'editado_por' not in columnas:
            db.session.execute(text("ALTER TABLE pago ADD COLUMN editado_por VARCHAR(80)"))
        if 'editado_en' not in columnas:
            db.session.execute(text("ALTER TABLE pago ADD COLUMN editado_en VARCHAR(50)"))
            
    db.session.commit()

def sincronizar_materias_grado_estudiante(estudiante, anio_escolar=None, borrar_sin_nota=True):
    # No tocar notas de alumnos inactivos ni de grados fuera de la lista (p. ej. 'Graduado / Primaria Concluida')
    if estudiante.estado_academico != 'Activo' or estudiante.grado not in GRADOS:
        return
    if anio_escolar is None:
        anio_escolar = obtener_anio_escolar_actual()

    materias_correctas = obtener_materias_por_grado(estudiante.grado)
    notas_ciclo = Nota.query.filter_by(
        estudiante_id=estudiante.id,
        anio_escolar=anio_escolar
    ).all()

    for nota in notas_ciclo:
        if nota.materia not in materias_correctas:
            sin_calificar = (
                (nota.bimestre_1 or 0.0) == 0.0
                and (nota.bimestre_2 or 0.0) == 0.0
                and (nota.bimestre_3 or 0.0) == 0.0
                and (nota.bimestre_4 or 0.0) == 0.0
            )
            if borrar_sin_nota and sin_calificar:
                db.session.delete(nota)
        else:
            nota.grado = estudiante.grado

    materias_existentes = {
        n.materia for n in Nota.query.filter_by(
            estudiante_id=estudiante.id,
            anio_escolar=anio_escolar
        ).all()
    }
    for mat in materias_correctas:
        if mat not in materias_existentes:
            db.session.add(Nota(
                estudiante_id=estudiante.id,
                materia=mat,
                grado=estudiante.grado,
                anio_escolar=anio_escolar,
                bimestre_1=0.0,
                bimestre_2=0.0,
                bimestre_3=0.0,
                bimestre_4=0.0,
                promedio_final=0.0,
                estado_aprobacion='Pendiente'
            ))

with app.app_context():
    db.create_all()
    migrar_esquema_existente()

    if not ConfiguracionSistema.query.first():
        db.session.add(ConfiguracionSistema(anio_escolar_actual=obtener_anio_escolar_actual()))
        db.session.commit()

    default_admin_user = (os.environ.get('ADMIN_DEFAULT_USER') or 'admin').strip()
    default_admin_pass = os.environ.get('ADMIN_DEFAULT_PASSWORD') or '1234'

    if not Usuario.query.filter_by(username=default_admin_user).first():
        db.session.add(Usuario(
            username=default_admin_user,
            password=generate_password_hash(default_admin_pass),
            rol='admin'
        ))
        db.session.commit()

def calcular_estado_asignatura(b1, b2, b3, b4):
    bimestres = [float(b1 or 0.0), float(b2 or 0.0), float(b3 or 0.0), float(b4 or 0.0)]
    promedio = sum(bimestres) / 4.0
    if all(v > 0.0 for v in bimestres):
        estado = 'Aprobado' if promedio >= 60.0 else 'Reprobado'
    else:
        estado = 'Pendiente'
    return promedio, estado

def asegurar_notas_estudiante(estudiante, anio_escolar=None, commit=True):
    # Nunca crear notas para alumnos inactivos ni con grado fuera de la lista (p. ej. graduados)
    if estudiante.estado_academico != 'Activo' or estudiante.grado not in GRADOS:
        return
    if anio_escolar is None:
        anio_escolar = obtener_anio_escolar_actual()  # se lee en cada llamada, no al definir la función
    existentes = {
        nota.materia for nota in Nota.query.filter_by(
            estudiante_id=estudiante.id,
            anio_escolar=anio_escolar
        ).all()
    }
    for materia in obtener_materias_por_grado(estudiante.grado):
        if materia not in existentes:
            db.session.add(Nota(
                materia=materia,
                estudiante_id=estudiante.id,
                anio_escolar=anio_escolar,
                grado=estudiante.grado
            ))
    if commit:
        db.session.commit()
    else:
        db.session.flush()

def parsear_fecha_nacimiento(valor):
    valor = (valor or '').strip()
    if not valor:
        return None
    try:
        fecha = datetime.strptime(valor, '%Y-%m-%d').date()
    except ValueError:
        return 'INVALIDA'
    if fecha > date.today():
        return 'INVALIDA'
    return fecha

def procesar_y_guardar_imagen(file_storage, cui_o_sufijo):
    if not file_storage or file_storage.filename == '':
        return None

    filename_seguro = secure_filename(file_storage.filename)
    if '.' not in filename_seguro:
        return None

    ext = filename_seguro.rsplit('.', 1)[1].lower()
    if ext not in {'png', 'jpg', 'jpeg'}:
        return None

    sufijo_limpio = secure_filename(str(cui_o_sufijo or '')).strip('._-')
    if not sufijo_limpio:
        sufijo_limpio = datetime.now().strftime('%Y%m%d%H%M%S')

    # Sufijo aleatorio: evita que dos alumnos (o un CUI vacío/repetido) se pisen la foto
    nombre_archivo_foto = f"alumno_{sufijo_limpio}_{secrets.token_hex(4)}.jpg"
    upload_folder = os.path.abspath(os.path.join(app.root_path, 'static', 'uploads'))
    os.makedirs(upload_folder, exist_ok=True)

    ruta_completa = os.path.abspath(os.path.join(upload_folder, nombre_archivo_foto))
    if os.path.commonpath([upload_folder, ruta_completa]) != upload_folder:
        return None

    try:
        img = PilImage.open(file_storage)

        if img.mode in ('RGBA', 'LA'):
            fondo = PilImage.new('RGB', img.size, (255, 255, 255))
            fondo.paste(img, mask=img.split()[3])
            img = fondo
        elif img.mode != 'RGB':
            img = img.convert('RGB')

        max_ancho = 800
        if img.width > max_ancho:
            nuevo_alto = int((max_ancho / img.width) * img.height)
            img = img.resize((max_ancho, nuevo_alto), PilImage.Resampling.LANCZOS)

        img.save(ruta_completa, 'JPEG', quality=82, optimize=True)
        return nombre_archivo_foto
    except Exception as e:
        print(f"Error al comprimir la imagen: {e}")
        file_storage.seek(0)
        file_storage.save(ruta_completa)
        return nombre_archivo_foto

def usuario_actual_es_admin():
    return session.get('user_id') is not None and session.get('rol') == 'admin'
def usuario_puede_secretaria():
    return session.get('user_id') is not None and session.get('rol') in ('admin', 'secretaria')


def maestro_puede_ver(estudiante):
    """Admin ve a todos (incluidos inactivos). El maestro solo ve alumnos ACTIVOS de su grado."""
    rol = session.get('rol')
    if rol in ('admin', 'secretaria'):
        return True
    return (
        rol == 'maestro'
        and estudiante.estado_academico == 'Activo'
        and estudiante.grado == session.get('grado_asignado')
    )


def validar_nota(valor):
    try:
        numero = float(valor)
    except (TypeError, ValueError):
        raise ValueError('Todas las calificaciones deben ser números.')
    if not 0 <= numero <= 100:
        raise ValueError('Las calificaciones deben estar entre 0 y 100.')
    return numero

def validar_monto(valor):
    """Devuelve un monto float > 0 y finito, o lanza ValueError (rechaza inf/nan)."""
    numero = float(valor)
    if not math.isfinite(numero) or numero <= 0:
        raise ValueError('Monto inválido')
    return round(numero, 2)

# Conceptos que solo pueden tener UN pago vigente por alumno y ciclo
MESES_UNICOS = set(MESES_COLEGIATURA) | {'Inscripción'}

def pago_vigente_duplicado(estudiante_id, anio, mes, excluir_id=None):
    consulta = Pago.query.filter(
        Pago.estudiante_id == estudiante_id,
        Pago.anio_escolar == anio,
        Pago.mes_aplicado == mes,
        db.or_(Pago.estado.is_(None), Pago.estado != 'Anulado')
    )
    if excluir_id:
        consulta = consulta.filter(Pago.id != excluir_id)
    return consulta.first()

def ruta_logo():
    return os.path.join(app.root_path, 'static', 'logo.png')

MESES_CUOTA_CICLO = [
    'Inscripción', 'Enero', 'Febrero', 'Marzo', 'Abril',
    'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre'
]

MESES_ES_A_NUM = {
    'Enero': 1, 'Febrero': 2, 'Marzo': 3, 'Abril': 4,
    'Mayo': 5, 'Junio': 6, 'Julio': 7, 'Agosto': 8,
    'Septiembre': 9, 'Octubre': 10
}

def calcular_estado_pago_estudiante(estudiante_id, anio=None, fecha_referencia=None):
    anio_ciclo = anio or obtener_anio_escolar_actual()
    hoy = fecha_referencia or date.today()

    # Meses exigibles hasta la fecha de referencia si estamos en el año calendario actual
    if hoy.year == anio_ciclo:
        mes_limite = hoy.month
    elif hoy.year > anio_ciclo:
        mes_limite = 12
    else:
        mes_limite = 0

    meses_exigibles = []
    for m in MESES_CUOTA_CICLO:
        if m == 'Inscripción':
            meses_exigibles.append(m)
        else:
            num_mes = MESES_ES_A_NUM.get(m)
            if num_mes and num_mes <= mes_limite:
                meses_exigibles.append(m)

    if not meses_exigibles:
        return 'Al día'

    pagos_validos = Pago.query.filter(
        Pago.estudiante_id == estudiante_id,
        Pago.anio_escolar == anio_ciclo,
        Pago.estado != 'Anulado'
    ).all()

    meses_pagados = {(p.mes_aplicado or '').strip() for p in pagos_validos}

    for m in meses_exigibles:
        if m not in meses_pagados:
            return 'Pendiente'
    return 'Al día'


def sincronizar_estado_pago_estudiante(estudiante_id, anio=None, commit=False):
    est = Estudiante.query.get(estudiante_id)
    if not est:
        return None
    est.estado_pago = calcular_estado_pago_estudiante(estudiante_id, anio=anio)
    if commit:
        db.session.commit()
    return est.estado_pago

# -----------------------------------------------------------------------------
# AUTENTICACIÓN
# -----------------------------------------------------------------------------
@app.route('/')
def index():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    return redirect(url_for('dashboard'))


@app.route('/login', methods=['GET', 'POST'])
def login():
    error = None
    if request.method == 'POST':
        username = (request.form.get('username') or '').strip()
        password = request.form.get('password') or ''
        user = Usuario.query.filter_by(username=username).first()

        valido = False
        if user:
            try:
                valido = check_password_hash(user.password, password)
            except (ValueError, TypeError):
                valido = False

            if not valido and user.password == password:
                valido = True
                user.password = generate_password_hash(password)
                db.session.commit()

        if valido:
            session.clear()
            session['user_id'] = user.id
            session['username'] = user.username
            session['rol'] = user.rol
            session['grado_asignado'] = user.grado_asignado
            return redirect(url_for('dashboard'))

        error = 'Usuario o contraseña incorrectos'

    return render_template('login.html', error=error)


@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))


# -----------------------------------------------------------------------------
# DASHBOARD Y ESTUDIANTES
# -----------------------------------------------------------------------------
@app.route('/dashboard')
def dashboard():
    anio_actual = obtener_anio_escolar_actual()
    if 'user_id' not in session:
        return redirect(url_for('login'))

    rol = session.get('rol')
    grado_asignado = session.get('grado_asignado')

    if rol == 'secretaria':
        estudiantes_activos = Estudiante.query.filter_by(estado_academico='Activo').all()
        total_activos = len(estudiantes_activos)
        
        # Últimos pagos registrados en caja para consulta rápida
        ultimos_pagos = Pago.query.order_by(Pago.id.desc()).limit(8).all()
        
        # Cálculo de ingresos del mes actual
        mes_en_curso = datetime.now().strftime('%Y-%m')
        pagos_mes = Pago.query.filter(
        Pago.fecha.like(f'{mes_en_curso}%'),
        Pago.estado == 'Activo'
        ).all()
        total_recaudado_mes = sum(p.monto for p in pagos_mes)

        return render_template(
            'dashboard.html',
            rol=rol,
            total_activos=total_activos,
            ultimos_pagos=ultimos_pagos,
            total_recaudado_mes=total_recaudado_mes,
            anio_escolar_actual=anio_actual
        )

    if rol == 'admin':
        estudiantes = Estudiante.query.filter_by(estado_academico='Activo').order_by(Estudiante.nombre).all()

        # 📊 Métricas generales
        total_alumnos = len(estudiantes)
        total_hombres = sum(1 for e in estudiantes if e.genero == 'Masculino')
        total_mujeres = sum(1 for e in estudiantes if e.genero == 'Femenino')
        
        # 📊 Conteo dinámico por grado
        grados_lista = list(GRADOS)
        estadisticas_grados = {}
        for g in grados_lista:
            alumnos_g = [e for e in estudiantes if e.grado == g]
            estadisticas_grados[g] = {
                'total': len(alumnos_g),
                'hombres': sum(1 for e in alumnos_g if e.genero == 'Masculino'),
                'mujeres': sum(1 for e in alumnos_g if e.genero == 'Femenino')
            }
            
        # 👩‍🏫 Listado de docentes por grado
        docentes = Usuario.query.filter_by(rol='maestro').order_by(Usuario.grado_asignado).all()

        return render_template(
            'dashboard.html',
            rol=rol,
            estudiantes=estudiantes,
            total_alumnos=total_alumnos,
            total_hombres=total_hombres,
            total_mujeres=total_mujeres,
            estadisticas_grados=estadisticas_grados,
            docentes=docentes,
            anio_escolar_actual=anio_actual
        )
    else:
        estudiantes = Estudiante.query.filter_by(
            grado=grado_asignado, estado_academico='Activo'
        ).order_by(Estudiante.nombre).all()

        total_hombres = sum(1 for e in estudiantes if e.genero == 'Masculino')
        total_mujeres = sum(1 for e in estudiantes if e.genero == 'Femenino')

        estudiantes_ids = [e.id for e in estudiantes]
        notas_ciclo = []
        if estudiantes_ids:
            notas_ciclo = Nota.query.filter(
                Nota.estudiante_id.in_(estudiantes_ids),
                Nota.anio_escolar == anio_actual,
                Nota.materia != 'Evaluación General'
            ).all()

        notas_por_alumno = {e.id: [] for e in estudiantes}
        for n in notas_ciclo:
            notas_por_alumno[n.estudiante_id].append(n)

        destacados_por_bimestre = {}
        pendientes_por_bimestre = {}

        for b in (1, 2, 3, 4):
            campo = f'bimestre_{b}'
            ranking = []
            pendientes_count = 0

            for e in estudiantes:
                lista_notas = notas_por_alumno.get(e.id, [])
                valores = [getattr(n, campo) or 0.0 for n in lista_notas]
                con_nota = [v for v in valores if v > 0]

                if not lista_notas or len(con_nota) < len(lista_notas):
                    pendientes_count += 1

                promedio_b = (sum(con_nota) / len(con_nota)) if con_nota else 0.0
                ranking.append({
                    'id': e.id,
                    'nombre': e.nombre,
                    'promedio': round(promedio_b, 1),
                    'materias_calificadas': len(con_nota),
                    'total_materias': len(lista_notas),
                })

            ranking.sort(key=lambda item: (-item['promedio'], item['nombre'].lower()))
            destacados_por_bimestre[b] = [r for r in ranking if r['promedio'] > 0][:5]
            pendientes_por_bimestre[b] = pendientes_count

        return render_template(
            'dashboard.html',
            rol=rol,
            estudiantes=estudiantes,
            grado_asignado=grado_asignado,
            anio_escolar_actual=anio_actual,
            total_hombres=total_hombres,
            total_mujeres=total_mujeres,
            destacados_por_bimestre=destacados_por_bimestre,
            pendientes_por_bimestre=pendientes_por_bimestre
        )
        
@app.route('/agregar', methods=['POST'])
def agregar_estudiante():
    anio_actual = obtener_anio_escolar_actual()
    # Volver a la pantalla desde la que se envió el formulario (Alumnos o Dashboard)
    destino = 'listar_alumnos' if '/alumnos' in (request.referrer or '') else 'dashboard'

    if not usuario_puede_secretaria():
        return redirect(url_for('dashboard'))

    nombre = (request.form.get('nombre') or '').strip()
    grado = (request.form.get('grado') or '').strip()
    cui = (request.form.get('cui') or '').strip() or None
    genero = (request.form.get('genero') or '').strip() or None

    fecha_nacimiento = parsear_fecha_nacimiento(request.form.get('fecha_nacimiento'))
    if fecha_nacimiento == 'INVALIDA':
        flash('La fecha de nacimiento no tiene un formato válido (AAAA-MM-DD) o es futura.', 'error')
        return redirect(url_for(destino))

    padre = (request.form.get('padre') or '').strip() or None
    madre = (request.form.get('madre') or '').strip() or None
    tutor = ((request.form.get('nombre_tutor') or request.form.get('tutor') or '').strip()) or None
    telefono = ((request.form.get('contacto_tutor') or request.form.get('telefono') or '').strip()) or None
    direccion = (request.form.get('direccion') or '').strip() or None

    tipo_sangre = (request.form.get('tipo_sangre') or '').strip() or None
    alergias_enfermedades = (request.form.get('alergias_enfermedades') or '').strip() or None

    if not nombre or not grado:
        flash('Debes indicar el nombre y el grado del estudiante.', 'error')
        return redirect(url_for(destino))

    if grado not in GRADOS:
        flash('El grado seleccionado no es válido.', 'error')
        return redirect(url_for(destino))

    if cui and Estudiante.query.filter(Estudiante.cui == cui).first():
        flash(f'Ya existe un estudiante registrado con el CUI {cui}.', 'error')
        return redirect(url_for(destino))

    nombre_archivo_foto = None
    if 'foto' in request.files:
        file = request.files['foto']
        nombre_archivo_foto = procesar_y_guardar_imagen(file, cui)

    nuevo = Estudiante(
        nombre=nombre,
        grado=grado,
        cui=cui,
        fecha_nacimiento=fecha_nacimiento,
        genero=genero,
        padre=padre,
        madre=madre,
        tutor=tutor,
        telefono=telefono,
        direccion=direccion,
        tipo_sangre=tipo_sangre,
        alergias_enfermedades=alergias_enfermedades,
        foto=nombre_archivo_foto,
        estado_pago='Al día',
        estado_academico='Activo'
    )
    db.session.add(nuevo)
    db.session.flush()

    for materia in obtener_materias_por_grado(grado):
        db.session.add(Nota(
            materia=materia,
            estudiante_id=nuevo.id,
            anio_escolar=anio_actual,
            grado=grado
        ))

    db.session.commit()
    flash('¡Estudiante inscrito con éxito y asignaturas cargadas!', 'success')
    return redirect(url_for(destino))

# -----------------------------------------------------------------------------
# USUARIOS Y DOCENTES (CON VALIDACIÓN DE GRADO ÚNICO)
# -----------------------------------------------------------------------------
@app.route('/usuarios', methods=['GET', 'POST'])
def gestionar_usuarios():
    if not usuario_actual_es_admin():
        return redirect(url_for('dashboard'))

    if request.method == 'POST':
        return agregar_usuario()

    usuarios = Usuario.query.order_by(Usuario.username).all()
    docentes = Usuario.query.filter_by(rol='maestro').order_by(Usuario.username).all()
    return render_template('usuarios.html', usuarios=usuarios, docentes=docentes)

SIGUIENTE_GRADO_VALIDO = {
    'Pre-kinder': 'Kínder',
    'Kínder': 'Preparatoria',
    'Preparatoria': '1ro Primaria',
    '1ro Primaria': '2do Primaria',
    '2do Primaria': '3ro Primaria',
    '3ro Primaria': '4to Primaria',
    '4to Primaria': '5to Primaria',
    '5to Primaria': '6to Primaria',
    '6to Primaria': 'Graduado / Primaria Concluida',
}

@app.route('/admin/promocion-masiva', methods=['POST'])
def promocion_masiva():
    anio_actual = obtener_anio_escolar_actual()
    if not usuario_actual_es_admin():
        flash('No tienes permisos para realizar esta acción.', 'error')
        return redirect(url_for('login'))

    grado_actual = (request.form.get('grado_origen') or '').strip()
    nuevo_grado = (request.form.get('grado_destino') or '').strip()

    if not grado_actual or not nuevo_grado:
        flash('Debe seleccionar el grado de origen y el grado de destino.', 'error')
        return redirect(url_for('dashboard'))

    if SIGUIENTE_GRADO_VALIDO.get(grado_actual) != nuevo_grado:
        flash('La transición de grado seleccionada no es válida.', 'error')
        return redirect(url_for('dashboard'))

    # Guardia 1: no permitir promover si existen ciclos anteriores con notas sin cerrar
    notas_previas_abiertas = Nota.query.filter(
        Nota.anio_escolar < anio_actual,
        Nota.cerrado.is_(False)
    ).count()
    if notas_previas_abiertas > 0:
        flash(
            'Existen calificaciones de ciclos anteriores sin cerrar. Concluye el ciclo pendiente antes de promover.',
            'error'
        )
        return redirect(url_for('dashboard'))

    # Guardia 2: verificar que el ciclo inmediato anterior (anio_actual - 1) haya sido cerrado
    anio_anterior = anio_actual - 1
    hay_notas_anio_anterior = Nota.query.filter_by(anio_escolar=anio_anterior).count() > 0
    hay_notas_cerradas_anio_anterior = Nota.query.filter_by(
        anio_escolar=anio_anterior, cerrado=True
    ).count() > 0
    if hay_notas_anio_anterior and not hay_notas_cerradas_anio_anterior:
        flash(
            f'Debes concluir el ciclo escolar {anio_anterior} antes de ejecutar la promoción masiva.',
            'error'
        )
        return redirect(url_for('dashboard'))

    # Guardia 3: verificar que los grados superiores ya no tengan alumnos activos pendientes de promover
    idx_actual = GRADOS.index(grado_actual)
    grados_superiores = GRADOS[idx_actual + 1:]
    if grados_superiores:
        superiores_activos = Estudiante.query.filter(
            Estudiante.grado.in_(grados_superiores),
            Estudiante.estado_academico == 'Activo'
        ).count()
        if superiores_activos > 0:
            flash(
                f'Promueve primero los grados superiores antes de mover {grado_actual} (aún hay alumnos activos en grados superiores).',
                'error'
            )
            return redirect(url_for('dashboard'))

    try:
        alumnos = Estudiante.query.filter_by(grado=grado_actual, estado_academico='Activo').all()
        es_graduacion = (nuevo_grado == 'Graduado / Primaria Concluida')

        promovidos_count = 0
        for alumno in alumnos:
            if es_graduacion:
                alumno.grado = nuevo_grado
                alumno.estado_academico = 'Inactivo'
                promovidos_count += 1
            else:
                alumno.grado = nuevo_grado
                alumno.estado_academico = 'Activo'
                sincronizar_materias_grado_estudiante(
                    alumno, anio_escolar=anio_actual, borrar_sin_nota=True
                )
                promovidos_count += 1

        db.session.commit()
    except Exception as error:
        db.session.rollback()
        flash(f'No se pudo completar la promoción masiva: {error}', 'error')
        return redirect(url_for('dashboard'))

    if es_graduacion:
        flash(f'¡Se registró la conclusión de primaria de {promovidos_count} alumnos de {grado_actual}!', 'success')
    else:
        flash(f'¡Se promovió a {promovidos_count} alumnos de {grado_actual} a {nuevo_grado} con éxito!', 'success')
    return redirect(url_for('dashboard'))

@app.route('/agregar_usuario', methods=['POST'])
def agregar_usuario():
    if not usuario_actual_es_admin():
        return redirect(url_for('dashboard'))

    username = (request.form.get('username') or '').strip()
    password = request.form.get('password') or ''
    rol = (request.form.get('rol') or 'maestro').strip()
    grado_asignado = (request.form.get('grado_asignado') or '').strip() if rol == 'maestro' else None

    if not username or not password or rol not in ['admin', 'maestro', 'secretaria']:
        flash('Completa los datos del usuario y selecciona un rol válido.', 'error')
        return redirect(url_for('gestionar_usuarios'))
    if rol == 'maestro' and not grado_asignado:
        flash('Debes asignar un grado al maestro.', 'error')
        return redirect(url_for('gestionar_usuarios'))

    # Validación: No permitir repetir docentes en el mismo grado
    if rol == 'maestro' and grado_asignado:
        docente_existente = Usuario.query.filter_by(rol='maestro', grado_asignado=grado_asignado).first()
        if docente_existente:
            flash(f'El grado "{grado_asignado}" ya tiene un docente asignado ({docente_existente.username}). No se puede repetir.', 'error')
            return redirect(url_for('gestionar_usuarios'))

    if Usuario.query.filter_by(username=username).first():
        flash('Ese nombre de usuario ya existe.', 'error')
        return redirect(url_for('gestionar_usuarios'))

    db.session.add(Usuario(
        username=username,
        password=generate_password_hash(password),
        rol=rol,
        grado_asignado=grado_asignado
    ))
    db.session.commit()
    flash('¡Usuario creado correctamente!', 'success')
    return redirect(url_for('gestionar_usuarios'))


@app.route('/editar_usuario/<int:id>', methods=['POST'])
def editar_usuario(id):
    if not usuario_actual_es_admin():
        return redirect(url_for('dashboard'))

    usuario = Usuario.query.get_or_404(id)
    username = request.form.get('username', '').strip()
    rol = request.form.get('rol', '').strip()
    grado_asignado = request.form.get('grado_asignado', '').strip() if rol == 'maestro' else None
    password = request.form.get('password', '').strip()

    if not username:
        flash('El nombre de usuario es obligatorio.', 'error')
        return redirect(url_for('gestionar_usuarios'))

    usuario_existente = Usuario.query.filter(
        Usuario.username == username,
        Usuario.id != usuario.id
    ).first()

    if usuario_existente:
        flash('Ese nombre de usuario ya está registrado.', 'error')
        return redirect(url_for('gestionar_usuarios'))

    if rol not in ['admin', 'maestro', 'secretaria']:
        flash('El rol seleccionado no es válido.', 'error')
        return redirect(url_for('gestionar_usuarios'))

    # Protección: evitar quitarse su propio rol de administrador
    if usuario.id == session.get('user_id') and rol != 'admin':
        flash('No puedes quitarte tu propio rol de administrador.', 'error')
        return redirect(url_for('gestionar_usuarios'))

    # Protección: evitar eliminar el último administrador del sistema
    if usuario.rol == 'admin' and rol != 'admin':
        cantidad_admins = Usuario.query.filter_by(rol='admin').count()

        if cantidad_admins <= 1:
            flash('Debe existir al menos un administrador en el sistema.', 'error')
            return redirect(url_for('gestionar_usuarios'))

    if rol == 'maestro':
        if not grado_asignado:
            flash('Debes asignar un grado al docente.', 'error')
            return redirect(url_for('gestionar_usuarios'))

        # Validación al editar: comprobar que otro maestro no tenga ese grado
        otro_docente = Usuario.query.filter(
            Usuario.rol == 'maestro',
            Usuario.grado_asignado == grado_asignado,
            Usuario.id != usuario.id
        ).first()

        if otro_docente:
            flash(
                f'El grado "{grado_asignado}" ya está asignado a otro docente ({otro_docente.username}).',
                'error'
            )
            return redirect(url_for('gestionar_usuarios'))

        usuario.grado_asignado = grado_asignado
    else:
        usuario.grado_asignado = None

    usuario.username = username
    usuario.rol = rol

    if password:
        usuario.password = generate_password_hash(password)

    db.session.commit()
    flash('Usuario actualizado correctamente.', 'success')
    return redirect(url_for('gestionar_usuarios'))


@app.route('/eliminar_usuario/<int:id>', methods=['POST'])
def eliminar_usuario(id):
    if not usuario_actual_es_admin():
        return redirect(url_for('dashboard'))

    usuario = Usuario.query.get_or_404(id)
    if usuario.id == session.get('user_id'):
        flash('No puedes eliminar el usuario con el que has iniciado sesión.', 'error')
        return redirect(url_for('gestionar_usuarios'))

    db.session.delete(usuario)
    db.session.commit()
    flash('Usuario eliminado con éxito.', 'success')
    return redirect(url_for('gestionar_usuarios'))


# -----------------------------------------------------------------------------
# CALIFICACIONES POR ASIGNATURA
# -----------------------------------------------------------------------------
@app.route('/estudiante/<int:estudiante_id>/notas', methods=['GET', 'POST'])
def gestionar_notas(estudiante_id):
    anio_actual = obtener_anio_escolar_actual()
    if 'user_id' not in session:
        return redirect(url_for('login'))

    if session.get('rol') == 'secretaria':
        return redirect(url_for('dashboard'))

    estudiante = Estudiante.query.get_or_404(estudiante_id)
    if not maestro_puede_ver(estudiante):
        return redirect(url_for('dashboard'))

    asegurar_notas_estudiante(estudiante)
    notas = Nota.query.filter(
        Nota.estudiante_id == estudiante.id,
        Nota.anio_escolar == anio_actual,
        Nota.materia != 'Evaluación General'
    ).order_by(Nota.id).all()

    rol = session.get('rol')
    es_admin = rol == 'admin'

    if request.method == 'POST':
        try:
            for nota in notas:
                b1_enviado = validar_nota(request.form.get(f'b1_{nota.id}') or '0')
                b2_enviado = validar_nota(request.form.get(f'b2_{nota.id}') or '0')
                b3_enviado = validar_nota(request.form.get(f'b3_{nota.id}') or '0')
                b4_enviado = validar_nota(request.form.get(f'b4_{nota.id}') or '0')

                if es_admin:
                    nota.bimestre_1 = b1_enviado
                    nota.bimestre_2 = b2_enviado
                    nota.bimestre_3 = b3_enviado
                    nota.bimestre_4 = b4_enviado
                else:
                    nota.bimestre_1 = nota.bimestre_1 if (nota.bimestre_1 > 0) else b1_enviado
                    nota.bimestre_2 = nota.bimestre_2 if (nota.bimestre_2 > 0) else b2_enviado
                    nota.bimestre_3 = nota.bimestre_3 if (nota.bimestre_3 > 0) else b3_enviado
                    nota.bimestre_4 = nota.bimestre_4 if (nota.bimestre_4 > 0) else b4_enviado

                promedio, estado = calcular_estado_asignatura(
                    nota.bimestre_1,
                    nota.bimestre_2,
                    nota.bimestre_3,
                    nota.bimestre_4
                )
                nota.promedio_final = promedio
                nota.estado_aprobacion = estado

            db.session.commit()
            flash('Calificaciones actualizadas correctamente.', 'success')
            return redirect(url_for('gestionar_notas', estudiante_id=estudiante.id))
        except ValueError as error:
            db.session.rollback()
            flash(str(error), 'error')

    nota = notas[0] if notas else None
    return render_template(
        'notas.html',
        estudiante=estudiante,
        notas=notas,
        nota=nota,
        rol=rol,
        es_admin=es_admin,
        anio_escolar_actual=anio_actual
    )
# -----------------------------------------------------------------------------
# MÓDULO FINANCIERO Y TESORERÍA (VISTA ÚNICA GENERAL)
# -----------------------------------------------------------------------------
@app.route('/alumnos')
def listar_alumnos():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    rol = session.get('rol')
    grado_asignado = session.get('grado_asignado')

    # El administrador puede consultar alumnos activos e inactivos.
    # Los maestros únicamente pueden consultar alumnos activos de su grado.
    grado_filtro = request.args.get('grado', 'todos')
    busqueda = request.args.get('busqueda', '').strip()

    if rol in ('admin', 'secretaria'):
        estado_filtro = request.args.get('estado', 'todos')
        consulta = Estudiante.query

        if estado_filtro and estado_filtro != 'todos':
            consulta = consulta.filter(
                Estudiante.estado_academico == estado_filtro
            )

        if grado_filtro and grado_filtro != 'todos':
            consulta = consulta.filter(
                Estudiante.grado == grado_filtro
            )

    elif rol == 'maestro':
        # Restricciones aplicadas en el servidor
        estado_filtro = 'Activo'

        consulta = Estudiante.query.filter_by(
            estado_academico='Activo',
            grado=grado_asignado
        )

        # El maestro solo puede consultar su grado asignado
        if grado_filtro != 'todos' and grado_filtro != grado_asignado:
            consulta = consulta.filter(Estudiante.id == -1)

    else:
        return redirect(url_for('dashboard'))

    if busqueda:
        consulta = consulta.filter(
            Estudiante.nombre.ilike(f'%{busqueda}%')
        )

    estudiantes = consulta.order_by(
        Estudiante.nombre.asc()
    ).all()

    # Sincronizar estado de pago de los alumnos activos listados
    for estudiante in estudiantes:
        if estudiante.estado_academico == 'Activo':
            sincronizar_estado_pago_estudiante(estudiante.id, commit=False)

    # Guardar cambios de sincronización en un solo commit
    db.session.commit()

    grados_disponibles = list(GRADOS)

    # Los maestros reciben únicamente su grado en las opciones del filtro
    if rol == 'maestro':
        grados_disponibles = [grado_asignado] if grado_asignado else []

    return render_template(
        'alumnos.html',
        estudiantes=estudiantes,
        grados=grados_disponibles,
        grado_seleccionado=grado_filtro,
        estado_seleccionado=estado_filtro,
        busqueda_actual=busqueda,
        rol=rol
    )
    
@app.route('/pagos', methods=['GET'])
def gestionar_pagos():
    if not usuario_puede_secretaria():
        return redirect(url_for('dashboard'))

    grado_filtro = request.args.get('grado', 'todos')
    busqueda = request.args.get('busqueda', '').strip()
    mes_filtro = request.args.get('mes', '').strip()

    # Estudiantes filtrados para el formulario de registrar pagos
    consulta_estudiantes = Estudiante.query.filter_by(
        estado_academico='Activo'
    )

    if busqueda:
        consulta_estudiantes = consulta_estudiantes.filter(
            Estudiante.nombre.ilike(f'%{busqueda}%')
        )

    if grado_filtro and grado_filtro != 'todos':
        consulta_estudiantes = consulta_estudiantes.filter(
            Estudiante.grado == grado_filtro
        )

    estudiantes = consulta_estudiantes.order_by(
        Estudiante.nombre.asc()
    ).all()

    # Lista completa de estudiantes activos para el modal de editar pagos
    todos_estudiantes = Estudiante.query.filter_by(
        estado_academico='Activo'
    ).order_by(Estudiante.nombre.asc()).all()

    # Consulta de historial financiero
    consulta_pagos = Pago.query.join(Estudiante)

    if busqueda:
        consulta_pagos = consulta_pagos.filter(
            Estudiante.nombre.ilike(f'%{busqueda}%')
        )

    if grado_filtro and grado_filtro != 'todos':
        consulta_pagos = consulta_pagos.filter(
            Estudiante.grado == grado_filtro
        )

    if mes_filtro:
        consulta_pagos = consulta_pagos.filter(
            Pago.fecha.like(f'{mes_filtro}%')
        )

    pagos_totales = consulta_pagos.order_by(Pago.id.desc()).all()

    grados_disponibles = list(GRADOS)

    return render_template(
        'pagos.html',
        estudiantes=estudiantes,
        todos_estudiantes=todos_estudiantes,
        pagos=pagos_totales,
        grados=grados_disponibles,
        grado_seleccionado=grado_filtro,
        busqueda_actual=busqueda,
        mes_actual=mes_filtro
    )
    
# Si hacen clic en el botón de "Pago" de un alumno específico en las tablas:
@app.route('/estudiante/<int:estudiante_id>/pagos')
def gestionar_pagos_estudiante(estudiante_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))
    if not usuario_puede_secretaria():
        flash('No tienes permisos para acceder a gestión de pagos.', 'error')
        return redirect(url_for('dashboard'))

    estudiante = Estudiante.query.get_or_404(estudiante_id)
    return redirect(url_for('gestionar_pagos', busqueda=estudiante.nombre))

@app.route('/estudiante/<int:estudiante_id>/registrar-pago', methods=['POST'])
def registrar_pago_estudiante(estudiante_id):
    anio_actual = obtener_anio_escolar_actual()

    if not usuario_puede_secretaria():
        return redirect(url_for('dashboard'))

    estudiante = Estudiante.query.get_or_404(estudiante_id)
    concepto = (request.form.get('concepto') or '').strip()
    fecha = (request.form.get('fecha') or '').strip()
    mes_aplicado = (request.form.get('mes_correspondiente') or 'General').strip()
    persona_que_pago = (request.form.get('persona_que_pago') or '').strip()

    try:
        monto_total = validar_monto(request.form.get('monto', 0))
    except (ValueError, TypeError):
        flash('El monto ingresado no es válido.', 'error')
        return redirect(url_for('gestionar_pagos'))

    if not concepto or not fecha or not mes_aplicado:
        flash('Completa el mes correspondiente, el concepto y la fecha del pago.', 'error')
        return redirect(url_for('gestionar_pagos'))

    # Evitar pagos duplicados vigentes en meses de colegiatura del mismo ciclo
    if mes_aplicado in MESES_UNICOS:
        pago_existente = pago_vigente_duplicado(estudiante.id, anio_actual, mes_aplicado)
        if pago_existente:
            flash(
                f'"{mes_aplicado}" ya tiene un pago registrado y vigente para el ciclo {anio_actual}. '
                f'Si necesitas corregirlo, edita o anula el recibo existente.',
                'error'
            )
            return redirect(url_for('gestionar_pagos'))

    nuevo_pago = Pago(
        concepto=concepto,
        monto=monto_total,
        mes_aplicado=mes_aplicado,
        fecha=fecha,
        persona_que_pago=persona_que_pago or None,
        anio_escolar=anio_actual,
        estudiante_id=estudiante.id
    )

    db.session.add(nuevo_pago)

    sincronizar_estado_pago_estudiante(
        estudiante.id,
        anio=anio_actual,
        commit=False
    )

    db.session.commit()

    flash(f'¡Ingreso registrado con éxito para el mes de {mes_aplicado}!', 'success')
    return redirect(url_for('gestionar_pagos'))

@app.route('/pago/<int:pago_id>/editar', methods=['POST'])
def editar_pago(pago_id):
    if not usuario_puede_secretaria():
        return redirect(url_for('dashboard'))

    pago = Pago.query.get_or_404(pago_id)

    if pago.estado == 'Anulado':
        flash('No se puede editar un recibo que ya está anulado.', 'error')
        return redirect(url_for('gestionar_pagos'))

    anio_recibo = pago.anio_escolar or (str(pago.fecha)[:4] if pago.fecha else None)

    if anio_recibo and ciclo_esta_cerrado(anio_recibo):
        flash(f'No se puede editar un recibo del ciclo escolar {anio_recibo} porque ya está cerrado.', 'error')
        return redirect(url_for('gestionar_pagos'))

    # Guardar los datos originales antes de modificar el pago
    estudiante_id_anterior = pago.estudiante_id
    anio_anterior = pago.anio_escolar or (str(pago.fecha)[:4] if pago.fecha else None)

    try:
        estudiante_id = int(request.form.get('estudiante_id') or 0)
        estudiante = Estudiante.query.get(estudiante_id)

        if not estudiante:
            flash('Debes seleccionar un alumno válido.', 'error')
            return redirect(url_for('gestionar_pagos'))

        monto_nuevo = validar_monto(request.form.get('monto', 0))

    except (ValueError, TypeError):
        flash('Verifica que el alumno y el monto sean válidos.', 'error')
        return redirect(url_for('gestionar_pagos'))

    concepto = (request.form.get('concepto') or '').strip()
    mes_aplicado = (request.form.get('mes_correspondiente') or '').strip()
    fecha = (request.form.get('fecha') or '').strip()
    persona_que_pago = (request.form.get('persona_que_pago') or '').strip()

    if not concepto or not mes_aplicado or not fecha:
        flash('Completa el mes correspondiente, el concepto y la fecha.', 'error')
        return redirect(url_for('gestionar_pagos'))

    # Conservar el ciclo escolar del recibo; solo se deriva de la fecha si el recibo no tenía uno asignado
    try:
        if pago.anio_escolar:
            nuevo_anio = int(pago.anio_escolar)
        else:
            nuevo_anio = int(fecha[:4])
    except (ValueError, TypeError):
        nuevo_anio = None

    if nuevo_anio and ciclo_esta_cerrado(str(nuevo_anio)):
        flash(f'La nueva fecha pertenece al ciclo {nuevo_anio}, que ya está cerrado.', 'error')
        return redirect(url_for('gestionar_pagos'))

    # No permitir que la edición cree un segundo pago vigente del mismo mes/concepto
    if mes_aplicado in MESES_UNICOS and nuevo_anio:
        if pago_vigente_duplicado(estudiante.id, nuevo_anio, mes_aplicado, excluir_id=pago.id):
            flash(
                f'"{mes_aplicado}" ya tiene otro pago vigente para este alumno en el ciclo {nuevo_anio}. '
                f'Anula o edita ese recibo primero.',
                'error'
            )
            return redirect(url_for('gestionar_pagos'))

    # Actualizar los datos del recibo
    pago.estudiante_id = estudiante.id
    pago.mes_aplicado = mes_aplicado
    pago.concepto = concepto
    pago.monto = monto_nuevo
    pago.fecha = fecha

    if nuevo_anio:
        pago.anio_escolar = int(nuevo_anio)

    pago.persona_que_pago = persona_que_pago or pago.persona_que_pago or estudiante.padre or estudiante.tutor or 'No especificada'

    pago.editado_por = session.get('username') or 'Sistema'
    pago.editado_en = datetime.now().strftime('%d/%m/%Y %H:%M')

    # Sincronizar el estado del alumno y año anteriores
    if estudiante_id_anterior and anio_anterior:
        sincronizar_estado_pago_estudiante(
            estudiante_id_anterior,
            anio=int(anio_anterior),
            commit=False
        )

    # Sincronizar el estado del alumno y año nuevos
    if estudiante.id and nuevo_anio:
        sincronizar_estado_pago_estudiante(
            estudiante.id,
            anio=nuevo_anio,
            commit=False
        )

    # Guardar todos los cambios
    db.session.commit()

    flash(f'¡Recibo #000{pago.id} actualizado correctamente!', 'success')
    return redirect(url_for('gestionar_pagos'))

@app.route('/pago/<int:pago_id>/anular', methods=['POST'])
def anular_pago(pago_id):
    if not usuario_puede_secretaria():
        return redirect(url_for('dashboard'))

    pago = Pago.query.get_or_404(pago_id)

    if pago.estado == 'Anulado':
        flash('Este recibo ya se encontraba anulado.', 'error')
        return redirect(url_for('gestionar_pagos'))

    anio_recibo_anular = pago.anio_escolar or (str(pago.fecha)[:4] if pago.fecha else None)
    if anio_recibo_anular and ciclo_esta_cerrado(anio_recibo_anular):
        flash(f'No se puede anular un recibo del ciclo escolar {anio_recibo_anular} porque ya está cerrado.', 'error')
        return redirect(url_for('gestionar_pagos'))

    motivo = (request.form.get('motivo_anulacion') or '').strip()

    if not motivo:
        flash('Debes indicar el motivo de la anulación.', 'error')
        return redirect(url_for('gestionar_pagos'))

    pago.estado = 'Anulado'

    # Sincronizar el estado de pago del estudiante
    sincronizar_estado_pago_estudiante(
        pago.estudiante_id,
        anio=int(anio_recibo_anular) if anio_recibo_anular else None,
        commit=False
    )

    pago.motivo_anulacion = motivo
    pago.anulado_por = session.get('username') or 'Sistema'
    pago.anulado_en = datetime.now().strftime('%d/%m/%Y %H:%M')

    db.session.commit()

    flash(f'Recibo #000{pago.id} marcado como ANULADO.', 'success')
    return redirect(url_for('gestionar_pagos'))

@app.route('/admin/historial/grado/<string:grado_nombre>/<int:anio>/planilla-pdf')
def descargar_planilla_historica_grado_pdf(grado_nombre, anio):
    if 'user_id' not in session or session.get('rol') not in ('admin', 'secretaria'):
        flash('No tienes permiso para descargar planillas históricas.', 'error')
        return redirect(url_for('dashboard'))

    if grado_nombre not in GRADOS:
        flash('El grado seleccionado no es válido.', 'error')
        return redirect(url_for('historial_academico'))

    # CORRECCIÓN: Buscar alumnos mediante las notas del año y grado histórico
    estudiantes = Estudiante.query.join(Nota).filter(
        Nota.anio_escolar == anio,
        Nota.grado == grado_nombre
    ).distinct().order_by(Estudiante.nombre.asc()).all()

    if not estudiantes:
        flash('No hay registros de estudiantes para este grado en el ciclo seleccionado.', 'error')
        return redirect(url_for('historial_academico'))

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer, pagesize=landscape(letter),
        rightMargin=30, leftMargin=30, topMargin=30, bottomMargin=30
    )
    elements = []
    styles = getSampleStyleSheet()

    title_style = ParagraphStyle(
        'TitleStyle', parent=styles['Heading1'], fontSize=16,
        textColor=colors.HexColor('#065F46'), alignment=1, spaceAfter=2
    )
    subtitle_style = ParagraphStyle(
        'SubTitleStyle', parent=styles['Normal'], fontSize=10,
        textColor=colors.HexColor('#4B5563'), alignment=1, spaceAfter=4
    )

    header_cell_style = ParagraphStyle(
        'HeaderCellStyle', parent=styles['Normal'], fontSize=7.5, leading=9,
        textColor=colors.whitesmoke, alignment=1, fontName='Helvetica-Bold'
    )
    row_cell_style = ParagraphStyle(
        'RowCellStyle', parent=styles['Normal'], fontSize=8,
        textColor=colors.HexColor('#1F2937'), alignment=1, fontName='Helvetica'
    )
    name_cell_style = ParagraphStyle(
        'NameCellStyle', parent=styles['Normal'], fontSize=8.5,
        textColor=colors.HexColor('#1F2937'), alignment=0, fontName='Helvetica-Bold'
    )

    try:
        logo_path = os.path.join(app.root_path, 'static', 'logo.png')
        logo = Image(logo_path, width=45, height=45)
        logo.hAlign = 'CENTER'
        elements.append(logo)
        elements.append(Spacer(1, 4))
    except Exception:
        pass

    elements.append(Paragraph("CENTRO EDUCATIVO ESPERANZA PARA GUATEMALA", title_style))
    elements.append(Paragraph(
        "Lote 65, calle principal asentamiento Ebenezer, Palín, Escuintla.<br/>"
        "Teléfonos: 3572-4900 / 5815-0743 / 4703-2344 | Correo: centroeducativohope4guatemala@gmail.com",
        subtitle_style
    ))
    elements.append(Paragraph(
        f"Histórico Académico y Consolidado de Promedios — Grado: {escape(str(grado_nombre or ''))} | Ciclo Escolar {anio}",
        subtitle_style
    ))

    materias_grado = obtener_materias_por_grado(grado_nombre)

    encabezados = [Paragraph("Estudiante", header_cell_style)]
    for m in materias_grado:
        encabezados.append(Paragraph(escape(str(m or '')), header_cell_style))
    encabezados.append(Paragraph("Prom. Gral.", header_cell_style))

    data_tabla = [encabezados]
    prom_cell_style = ParagraphStyle(
        'PromStyle', parent=row_cell_style,
        fontName='Helvetica-Bold', textColor=colors.HexColor('#065F46')
    )

    for e in estudiantes:
        fila = [Paragraph(escape(str(e.nombre or '')), name_cell_style)]
        suma = 0.0
        conteo = 0
        for mat in materias_grado:
            nota = Nota.query.filter_by(
                estudiante_id=e.id, materia=mat, anio_escolar=anio
            ).first()
            prom = float(nota.promedio_final or 0.0) if nota else 0.0
            texto_nota = f"{prom:.1f}" if prom > 0 else "-"
            fila.append(Paragraph(texto_nota, row_cell_style))
            if prom > 0:
                suma += prom
                conteo += 1
        prom_general = (suma / conteo) if conteo > 0 else 0.0
        fila.append(Paragraph(f"{prom_general:.1f}", prom_cell_style))
        data_tabla.append(fila)

    num_materias = len(materias_grado)
    ancho_materia = (520 / num_materias) if num_materias > 0 else 520
    col_widths = [140] + [ancho_materia] * num_materias + [60]

    t = Table(data_tabla, colWidths=col_widths)
    t.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#065F46')),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CBD5E1')),
        ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#F8FAFC')),
        ('BACKGROUND', (-1, 1), (-1, -1), colors.HexColor('#E6FFFA')),
        ('TOPPADDING', (0, 0), (-1, -1), 6),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
    ]))

    elements.append(t)
    elements.append(Spacer(1, 30))

    firma_data = [
        ['___________________________________', '___________________________________'],
        ['Firma del Docente de Grado', 'Firma y Sello de Dirección']
    ]
    t_firmas = Table(firma_data, colWidths=[250, 250])
    t_firmas.setStyle(TableStyle([
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('TEXTCOLOR', (0, 0), (-1, -1), colors.HexColor('#4B5563')),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
    ]))
    elements.append(t_firmas)

    doc.build(elements)
    buffer.seek(0)
    filename = f"Historico_{grado_nombre.replace(' ', '_')}_{anio}.pdf"
    return send_file(buffer, as_attachment=True, download_name=filename, mimetype='application/pdf')

## -------------------
## POR GRADO INDIVIDUALES EN ARCHIVO ZIP 
## ----------------
@app.route('/grado/<string:grado_nombre>/descargar-boletas-zip')
def descargar_boletas_grado_zip(grado_nombre):
    anio_actual = obtener_anio_escolar_actual()
    if 'user_id' not in session:
        return redirect(url_for('login'))
        
    rol = session.get('rol')
    if rol == 'maestro' and grado_nombre != session.get('grado_asignado'):
        return redirect(url_for('dashboard'))

    estudiantes = Estudiante.query.filter_by(
        grado=grado_nombre, estado_academico='Activo'
    ).order_by(Estudiante.nombre.asc()).all()

    if not estudiantes:
        flash('No hay estudiantes activos en este grado para generar el paquete de boletas.', 'error')
        return redirect(url_for('gestionar_calificaciones'))

    # Crear el archivo ZIP en memoria
    zip_buffer = io.BytesIO()
    nombres_usados = set()
    # Una sola transacción para asegurar las notas de todo el grado
    try:
        for _est in estudiantes:
            asegurar_notas_estudiante(_est, commit=False)
        db.session.commit()
    except Exception:
        db.session.rollback()
        flash('No se pudieron preparar las notas del grado para generar las boletas.', 'error')
        return redirect(url_for('gestionar_calificaciones'))

    with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
        for estudiante in estudiantes:
            notas = Nota.query.filter(
                Nota.estudiante_id == estudiante.id,
                Nota.anio_escolar == anio_actual,
                Nota.materia != 'Evaluación General'
            ).order_by(Nota.materia).all()

            # Generar el PDF individual de la boleta en memoria
            pdf_buffer = io.BytesIO()
            doc = SimpleDocTemplate(
                pdf_buffer, pagesize=letter, rightMargin=35, leftMargin=35,
                topMargin=30, bottomMargin=35
            )
            elements = []
            agregar_encabezado_pdf(elements, f'Boleta de Calificaciones - Ciclo Escolar {anio_actual}', 55)
            _, _, cuerpo = estilos_pdf()
            elements.extend([
                Paragraph(f'<b>Nombre del Alumno(a):</b> {escape(str(estudiante.nombre or ""))}', cuerpo),
                Paragraph(f'<b>Nivel / Grado:</b> {escape(str(estudiante.grado or ""))}', cuerpo),
                Paragraph(f'<b>Estado Académico:</b> {escape(str(estudiante.estado_academico or ""))}', cuerpo),
                Paragraph(f'<b>Estado Financiero:</b> {escape(str(estudiante.estado_pago or ""))}', cuerpo),
                Spacer(1, 8),
            ])

            data = [['Asignatura', 'B1', 'B2', 'B3', 'B4', 'Promedio', 'Estado']]
            for nota in notas:
                estado = 'Aprobado' if nota.promedio_final >= 60 else 'Reprobado'
                data.append([
                    Paragraph(escape(str(nota.materia or "")), cuerpo),
                    f'{nota.bimestre_1:.1f}', f'{nota.bimestre_2:.1f}',
                    f'{nota.bimestre_3:.1f}', f'{nota.bimestre_4:.1f}',
                    f'{nota.promedio_final:.1f}', estado
                ])

            tabla = Table(data, colWidths=[220, 42, 42, 42, 42, 60, 65], repeatRows=1)
            tabla.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#065F46')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                ('ALIGN', (0, 1), (0, -1), 'LEFT'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, -1), 7.5),
                ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CBD5E1')),
                ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#F8FAFC')),
                ('TOPPADDING', (0, 0), (-1, -1), 5),
                ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
            ]))
            elements.extend([tabla, Spacer(1, 28)])

            firmas = Table([
                ['___________________________________', '___________________________________'],
                ['Firma del Docente de Grado', 'Firma y Sello de Dirección']
            ], colWidths=[250, 250])
            firmas.setStyle(TableStyle([
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                ('TEXTCOLOR', (0, 0), (-1, -1), colors.HexColor('#4B5563')),
                ('FONTSIZE', (0, 0), (-1, -1), 8),
            ]))
            elements.append(firmas)

            doc.build(elements)
            pdf_buffer.seek(0)

            # Nombre seguro para el PDF dentro del ZIP
            nombre_archivo_pdf = f"Boleta_{secure_filename(estudiante.nombre.replace(' ', '_')) or 'Alumno'}.pdf"
            if nombre_archivo_pdf in nombres_usados:  # homónimos: no sobrescribir dentro del ZIP
                nombre_archivo_pdf = f"Boleta_{secure_filename(estudiante.nombre.replace(' ', '_')) or 'Alumno'}_{estudiante.id}.pdf"
            nombres_usados.add(nombre_archivo_pdf)
            zip_file.writestr(nombre_archivo_pdf, pdf_buffer.read())

    zip_buffer.seek(0)
    nombre_zip = f"Boletas_{grado_nombre.replace(' ', '_')}_{anio_actual}.zip"
    return send_file(zip_buffer, as_attachment=True, download_name=nombre_zip, mimetype='application/zip')

## -------------------
## POR BIMESTRE A AÑOS PASADOS
## ----------------
@app.route('/admin/historial/grado/<string:grado_nombre>/<int:anio>/planilla-bimestre-pdf')
def descargar_planilla_bimestre_historica_grado_pdf(grado_nombre, anio):
    if 'user_id' not in session or session.get('rol') not in ('admin', 'secretaria'):
        flash('No tienes permiso para descargar planillas históricas.', 'error')
        return redirect(url_for('dashboard'))

    bimestre = request.args.get('bimestre', 1, type=int)
    if bimestre not in (1, 2, 3, 4):
        bimestre = 1

    if grado_nombre not in GRADOS:
        flash('El grado seleccionado no es válido.', 'error')
        return redirect(url_for('historial_academico'))

    # CORRECCIÓN: Buscar alumnos mediante las notas del año y grado histórico
    estudiantes = Estudiante.query.join(Nota).filter(
        Nota.anio_escolar == anio,
        Nota.grado == grado_nombre
    ).distinct().order_by(Estudiante.nombre.asc()).all()

    if not estudiantes:
        flash('No hay registros de estudiantes para este grado en el ciclo seleccionado.', 'error')
        return redirect(url_for('historial_academico'))

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer, pagesize=landscape(letter),
        rightMargin=30, leftMargin=30, topMargin=30, bottomMargin=30
    )
    elements = []
    styles = getSampleStyleSheet()

    title_style = ParagraphStyle(
        'TitleStyle', parent=styles['Heading1'], fontSize=16,
        textColor=colors.HexColor('#065F46'), alignment=1, spaceAfter=2
    )
    subtitle_style = ParagraphStyle(
        'SubTitleStyle', parent=styles['Normal'], fontSize=10,
        textColor=colors.HexColor('#4B5563'), alignment=1, spaceAfter=4
    )

    header_cell_style = ParagraphStyle(
        'HeaderCellStyle', parent=styles['Normal'], fontSize=7.5, leading=9,
        textColor=colors.whitesmoke, alignment=1, fontName='Helvetica-Bold'
    )
    row_cell_style = ParagraphStyle(
        'RowCellStyle', parent=styles['Normal'], fontSize=8,
        textColor=colors.HexColor('#1F2937'), alignment=1, fontName='Helvetica'
    )
    name_cell_style = ParagraphStyle(
        'NameCellStyle', parent=styles['Normal'], fontSize=8.5,
        textColor=colors.HexColor('#1F2937'), alignment=0, fontName='Helvetica-Bold'
    )

    try:
        logo_path = os.path.join(app.root_path, 'static', 'logo.png')
        logo = Image(logo_path, width=45, height=45)
        logo.hAlign = 'CENTER'
        elements.append(logo)
        elements.append(Spacer(1, 4))
    except Exception:
        pass

    elements.append(Paragraph("CENTRO EDUCATIVO ESPERANZA PARA GUATEMALA", title_style))
    elements.append(Paragraph(
        "Lote 65, calle principal asentamiento Ebenezer, Palín, Escuintla.<br/>"
        "Teléfonos: 3572-4900 / 5815-0743 / 4703-2344 | Correo: centroeducativohope4guatemala@gmail.com",
        subtitle_style
    ))
    elements.append(Paragraph(
        f"Histórico Académico - Consolidado del Bimestre {bimestre} — Grado: {escape(str(grado_nombre or ''))} | Ciclo Escolar {anio}",
        subtitle_style
    ))

    materias_grado = obtener_materias_por_grado(grado_nombre)

    encabezados = [Paragraph("Estudiante", header_cell_style)]
    for m in materias_grado:
        encabezados.append(Paragraph(escape(str(m or '')), header_cell_style))
    encabezados.append(Paragraph(f"Prom. B{bimestre}", header_cell_style))

    data_tabla = [encabezados]
    prom_cell_style = ParagraphStyle(
        'PromStyle', parent=row_cell_style,
        fontName='Helvetica-Bold', textColor=colors.HexColor('#065F46')
    )

    for e in estudiantes:
        fila = [Paragraph(escape(str(e.nombre or '')), name_cell_style)]
        suma = 0.0
        conteo = 0
        for mat in materias_grado:
            nota = Nota.query.filter_by(
                estudiante_id=e.id, materia=mat, anio_escolar=anio
            ).first()
            valor_bim = float(getattr(nota, f'bimestre_{bimestre}', 0.0) or 0.0) if nota else 0.0
            texto_nota = f"{valor_bim:.1f}" if valor_bim > 0 else "-"
            fila.append(Paragraph(texto_nota, row_cell_style))
            if valor_bim > 0:
                suma += valor_bim
                conteo += 1
        prom_bimestre = (suma / conteo) if conteo > 0 else 0.0
        fila.append(Paragraph(f"{prom_bimestre:.1f}", prom_cell_style))
        data_tabla.append(fila)

    num_materias = len(materias_grado)
    ancho_materia = (520 / num_materias) if num_materias > 0 else 520
    col_widths = [140] + [ancho_materia] * num_materias + [60]

    t = Table(data_tabla, colWidths=col_widths)
    t.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#065F46')),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CBD5E1')),
        ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#F8FAFC')),
        ('BACKGROUND', (-1, 1), (-1, -1), colors.HexColor('#E6FFFA')),
        ('TOPPADDING', (0, 0), (-1, -1), 6),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
    ]))

    elements.append(t)
    elements.append(Spacer(1, 30))

    firma_data = [
        ['___________________________________', '___________________________________'],
        ['Firma del Docente de Grado', 'Firma y Sello de Dirección']
    ]
    t_firmas = Table(firma_data, colWidths=[250, 250])
    t_firmas.setStyle(TableStyle([
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('TEXTCOLOR', (0, 0), (-1, -1), colors.HexColor('#4B5563')),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
    ]))
    elements.append(t_firmas)

    doc.build(elements)
    buffer.seek(0)
    filename = f"Historico_Bimestre_{bimestre}_{grado_nombre.replace(' ', '_')}_{anio}.pdf"
    return send_file(buffer, as_attachment=True, download_name=filename, mimetype='application/pdf')

#----------------------------------------------
# Corte de caja pa que sea más fácil :)
#----------------------------------------------
MESES_ES = {
    1: 'Enero', 2: 'Febrero', 3: 'Marzo', 4: 'Abril',
    5: 'Mayo', 6: 'Junio', 7: 'Julio', 8: 'Agosto',
    9: 'Septiembre', 10: 'Octubre', 11: 'Noviembre', 12: 'Diciembre'
}


@app.route('/admin/corte-caja-mensual-pdf', methods=['GET'])
def descargar_corte_caja_mensual_pdf():
    if not usuario_puede_secretaria():
        return redirect(url_for('login'))

    mes_default = datetime.now().strftime('%Y-%m')
    mes_raw = (request.args.get('mes') or '').strip()

    try:
        partes_fecha = datetime.strptime(mes_raw, '%Y-%m') if mes_raw else datetime.strptime(mes_default, '%Y-%m')
        mes_seleccionado = partes_fecha.strftime('%Y-%m')
        mes_nombre_str = f"{MESES_ES[partes_fecha.month]} {partes_fecha.year}"
    except ValueError:
        partes_fecha = datetime.strptime(mes_default, '%Y-%m')
        mes_seleccionado = mes_default
        mes_nombre_str = f"{MESES_ES[partes_fecha.month]} {partes_fecha.year}"

    # Obtener todos los movimientos del mes, incluidos los anulados
    pagos_mes = Pago.query.filter(
        Pago.fecha.like(f'{mes_seleccionado}%')
    ).order_by(Pago.id.desc()).all()

    buffer = io.BytesIO()

    doc = SimpleDocTemplate(
        buffer, pagesize=letter, rightMargin=35, leftMargin=35,
        topMargin=30, bottomMargin=35
    )

    elements = []

    mes_escapado = escape(str(mes_nombre_str or ''))

    agregar_encabezado_pdf(
        elements, f'Corte de Caja y Cierre Mensual — {mes_escapado}', 55
    )

    _, _, cuerpo = estilos_pdf()

    # Separar pagos activos para calcular correctamente el total
    pagos_activos = [
        p for p in pagos_mes
        if (p.estado or 'Activo') == 'Activo'
    ]

    total_recaudado = sum(
        float(p.monto or 0.0) for p in pagos_activos
    )

    elements.extend([
        Paragraph(f'<b>Período del Reporte:</b> {mes_escapado}', cuerpo),
        Paragraph(f'<b>Total de Movimientos en Caja:</b> {len(pagos_mes)} transacciones', cuerpo),
        Paragraph(f'<b>Movimientos Activos:</b> {len(pagos_activos)} transacciones', cuerpo),
        Paragraph(f'<b>Movimientos Anulados:</b> {len(pagos_mes) - len(pagos_activos)} transacciones', cuerpo),
        Spacer(1, 8),
    ])

    data = [['No.', 'Alumno(a)', 'Concepto', 'Mes Aplicado', 'Fecha', 'Monto (Q.)']]

    for idx, p in enumerate(pagos_mes, start=1):
        nombre_est = p.estudiante.nombre if p.estudiante else 'Desconocido'
        monto_val = float(p.monto or 0.0)

        es_anulado = (p.estado == 'Anulado')

        concepto_txt = (
            f"{p.concepto or ''} [ANULADO: {p.motivo_anulacion or 'Sin motivo'}]"
            if es_anulado
            else (p.concepto or '')
        )

        monto_txt = (
            f'Q. {monto_val:.2f} (Anulado)'
            if es_anulado
            else f'Q. {monto_val:.2f}'
        )

        data.append([
            str(idx),
            Paragraph(escape(str(nombre_est or '')), cuerpo),
            Paragraph(escape(str(concepto_txt)), cuerpo),
            Paragraph(escape(str(p.mes_aplicado or 'General')), cuerpo),
            Paragraph(escape(str(p.fecha or '')), cuerpo),
            monto_txt
        ])

    tabla = Table(
        data,
        colWidths=[30, 140, 110, 80, 70, 90],
        repeatRows=1
    )

    tabla.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#065F46')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('ALIGN', (1, 1), (2, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 7.5),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CBD5E1')),
        ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#F8FAFC')),
        ('TOPPADDING', (0, 0), (-1, -1), 5),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
    ]))

    # Marcar visualmente las filas anuladas
    for fila, pago in enumerate(pagos_mes, start=1):
        if pago.estado == 'Anulado':
            tabla.setStyle(TableStyle([
                ('TEXTCOLOR', (0, fila), (-1, fila), colors.HexColor('#DC2626')),
                ('BACKGROUND', (0, fila), (-1, fila), colors.HexColor('#FEF2F2')),
            ]))

    elements.extend([tabla, Spacer(1, 15)])

    # Total recaudado: únicamente pagos activos
    elements.append(Paragraph(
        f'<b>TOTAL RECAUDADO EN EL MES: Q. {total_recaudado:.2f}</b>',
        ParagraphStyle(
            'TotalCaja',
            parent=cuerpo,
            fontName='Helvetica-Bold',
            fontSize=12,
            textColor=colors.HexColor('#065F46'),
            alignment=2
        )
    ))

    elements.append(Spacer(1, 35))

    # Firmas de control
    firmas = Table([
        ['____________________________________', '____________________________________'],
        ['Firma de Elaborado (Secretaría)', 'Firma y Sello de Dirección']
    ], colWidths=[250, 250])

    firmas.setStyle(TableStyle([
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('TEXTCOLOR', (0, 0), (-1, -1), colors.HexColor('#4B5563')),
        ('FONTSIZE', (0, 0), (-1, -1), 8),
    ]))

    elements.append(firmas)

    doc.build(elements)

    buffer.seek(0)

    filename = f"Corte_Caja_{mes_seleccionado}.pdf"

    return send_file(
        buffer,
        as_attachment=True,
        download_name=filename,
        mimetype='application/pdf'
    )


@app.route('/admin/corte-caja-rango-pdf', methods=['GET'])
def descargar_corte_caja_rango_pdf():
    if not usuario_puede_secretaria():
        return redirect(url_for('login'))

    hoy = datetime.now().date()
    hoy_str = hoy.strftime('%Y-%m-%d')

    desde_raw = (request.args.get('desde') or '').strip()
    hasta_raw = (request.args.get('hasta') or '').strip()

    try:
        fecha_hasta = datetime.strptime(hasta_raw, '%Y-%m-%d').date() if hasta_raw else hoy
    except ValueError:
        fecha_hasta = hoy

    # No permitir días futuros
    if fecha_hasta > hoy:
        fecha_hasta = hoy

    try:
        fecha_desde = datetime.strptime(desde_raw, '%Y-%m-%d').date() if desde_raw else fecha_hasta
    except ValueError:
        fecha_desde = fecha_hasta

    if fecha_desde > hoy:
        fecha_desde = hoy

    # Si eligen "desde" posterior a "hasta", intercambiar para no devolver vacío por error de orden
    if fecha_desde > fecha_hasta:
        fecha_desde, fecha_hasta = fecha_hasta, fecha_desde

    desde_str = fecha_desde.strftime('%Y-%m-%d')
    hasta_str = fecha_hasta.strftime('%Y-%m-%d')

    if desde_str == hasta_str:
        rango_label = f"{fecha_desde.strftime('%d/%m/%Y')}"
        rango_archivo = desde_str
    else:
        rango_label = f"{fecha_desde.strftime('%d/%m/%Y')} al {fecha_hasta.strftime('%d/%m/%Y')}"
        rango_archivo = f"{desde_str}_a_{hasta_str}"

    pagos_rango = Pago.query.filter(
        Pago.fecha >= desde_str,
        Pago.fecha <= hasta_str
    ).order_by(Pago.id.desc()).all()

    buffer = io.BytesIO()

    doc = SimpleDocTemplate(
        buffer, pagesize=letter, rightMargin=35, leftMargin=35,
        topMargin=30, bottomMargin=35
    )

    elements = []
    rango_escapado = escape(rango_label)

    agregar_encabezado_pdf(
        elements, f'Corte de Caja por Rango — {rango_escapado}', 55
    )

    _, _, cuerpo = estilos_pdf()

    pagos_activos = [
        p for p in pagos_rango
        if (p.estado or 'Activo') == 'Activo'
    ]

    total_recaudado = sum(
        float(p.monto or 0.0) for p in pagos_activos
    )

    elements.extend([
        Paragraph(f'<b>Período del Reporte:</b> {rango_escapado}', cuerpo),
        Paragraph(f'<b>Total de Movimientos en Caja:</b> {len(pagos_rango)} transacciones', cuerpo),
        Paragraph(f'<b>Movimientos Activos:</b> {len(pagos_activos)} transacciones', cuerpo),
        Paragraph(f'<b>Movimientos Anulados:</b> {len(pagos_rango) - len(pagos_activos)} transacciones', cuerpo),
        Spacer(1, 8),
    ])

    data = [['No.', 'Alumno(a)', 'Concepto', 'Mes Aplicado', 'Fecha', 'Monto (Q.)']]

    for idx, p in enumerate(pagos_rango, start=1):
        nombre_est = p.estudiante.nombre if p.estudiante else 'Desconocido'
        monto_val = float(p.monto or 0.0)
        es_anulado = (p.estado == 'Anulado')

        concepto_txt = (
            f"{p.concepto or ''} [ANULADO: {p.motivo_anulacion or 'Sin motivo'}]"
            if es_anulado
            else (p.concepto or '')
        )

        monto_txt = (
            f'Q. {monto_val:.2f} (Anulado)'
            if es_anulado
            else f'Q. {monto_val:.2f}'
        )

        data.append([
            str(idx),
            Paragraph(escape(str(nombre_est or '')), cuerpo),
            Paragraph(escape(str(concepto_txt)), cuerpo),
            Paragraph(escape(str(p.mes_aplicado or 'General')), cuerpo),
            Paragraph(escape(str(p.fecha or '')), cuerpo),
            monto_txt
        ])

    tabla = Table(
        data,
        colWidths=[30, 140, 110, 80, 70, 90],
        repeatRows=1
    )

    tabla.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#065F46')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('ALIGN', (1, 1), (2, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 7.5),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CBD5E1')),
        ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#F8FAFC')),
        ('TOPPADDING', (0, 0), (-1, -1), 5),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
    ]))

    for fila, pago in enumerate(pagos_rango, start=1):
        if pago.estado == 'Anulado':
            tabla.setStyle(TableStyle([
                ('TEXTCOLOR', (0, fila), (-1, fila), colors.HexColor('#DC2626')),
                ('BACKGROUND', (0, fila), (-1, fila), colors.HexColor('#FEF2F2')),
            ]))

    elements.extend([tabla, Spacer(1, 15)])

    elements.append(Paragraph(
        f'<b>TOTAL RECAUDADO EN EL PERÍODO: Q. {total_recaudado:.2f}</b>',
        ParagraphStyle(
            'TotalCajaRango',
            parent=cuerpo,
            fontName='Helvetica-Bold',
            fontSize=12,
            textColor=colors.HexColor('#065F46'),
            alignment=2
        )
    ))

    elements.append(Spacer(1, 35))

    firmas = Table([
        ['____________________________________', '____________________________________'],
        ['Firma de Elaborado (Secretaría)', 'Firma y Sello de Dirección']
    ], colWidths=[250, 250])

    firmas.setStyle(TableStyle([
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('TEXTCOLOR', (0, 0), (-1, -1), colors.HexColor('#4B5563')),
        ('FONTSIZE', (0, 0), (-1, -1), 8),
    ]))

    elements.append(firmas)

    doc.build(elements)
    buffer.seek(0)

    filename = f"Corte_Caja_{rango_archivo}.pdf"

    return send_file(
        buffer,
        as_attachment=True,
        download_name=filename,
        mimetype='application/pdf'
    )

# -----------------------------------------------------------------------------
# PDF: RECIBO MEMBRETADO INDIVIDUAL
# -----------------------------------------------------------------------------
@app.route('/pago/<int:pago_id>/recibo-pdf')
def descargar_recibo_pago_pdf(pago_id):
    if not usuario_puede_secretaria():
        return redirect(url_for('login'))

    pago = Pago.query.get_or_404(pago_id)
    estudiante = pago.estudiante

    buffer = io.BytesIO()

    doc = SimpleDocTemplate(
        buffer, pagesize=letter, rightMargin=35, leftMargin=35,
        topMargin=20, bottomMargin=20
    )

    elements = []

    styles = getSampleStyleSheet()

    titulo_recibo = ParagraphStyle(
        'TituloRecibo', parent=styles['Heading1'], fontSize=11,
        textColor=colors.HexColor('#5C8001'), alignment=1, spaceAfter=1
    )

    subtitulo_recibo = ParagraphStyle(
        'SubtituloRecibo', parent=styles['Normal'], fontSize=7.5,
        textColor=colors.HexColor('#4B5563'), alignment=1, spaceAfter=6
    )

    cuerpo_recibo = ParagraphStyle(
        'CuerpoRecibo', parent=styles['Normal'], fontSize=8,
        textColor=colors.HexColor('#1F2937'), leading=10
    )

    etiqueta_copia = ParagraphStyle(
        'EtiquetaCopia', parent=styles['Normal'], fontSize=7.5,
        textColor=colors.HexColor('#FF5E00'), alignment=2,
        fontName='Helvetica-Bold'
    )

    nombre_alumno_esc = escape(str(estudiante.nombre or '')) if estudiante else 'Desconocido'
    grado_alumno_esc = escape(str(estudiante.grado or '')) if estudiante else ''
    pagado_por_esc = escape(str(pago.persona_que_pago or ''))
    mes_aplicado_esc = escape(str(pago.mes_aplicado or 'General'))
    concepto_esc = escape(str(pago.concepto or ''))

    def construir_bloque_recibo(tipo_copia):
        bloque = []

        bloque.append(
            Paragraph(escape(str(tipo_copia or '')), etiqueta_copia)
        )

        # AVISO DE ANULACIÓN DEL RECIBO
        if pago.estado == 'Anulado':
            bloque.append(Paragraph(
                f"*** RECIBO ANULADO ({escape(str(pago.anulado_en or ''))}) — Motivo: {escape(str(pago.motivo_anulacion or 'N/D'))} ***",
                ParagraphStyle(
                    'AnuladoBanner',
                    parent=cuerpo_recibo,
                    textColor=colors.red,
                    fontName='Helvetica-Bold',
                    alignment=1,
                    spaceAfter=4
                )
            ))

        try:
            logo = Image(ruta_logo(), width=32, height=32)
            logo.hAlign = 'CENTER'
            bloque.append(logo)
        except Exception:
            pass

        bloque.append(
            Paragraph(
                'CENTRO EDUCATIVO ESPERANZA PARA GUATEMALA',
                titulo_recibo
            )
        )

        bloque.append(Paragraph(
            'Lote 65, calle principal asentamiento Ebenezer, Palín, Escuintla.<br/>'
            'Teléfonos: 3572-4900 / 5815-0743 / 4703-2344 | Correo: centroeducativohope4guatemala@gmail.com',
            subtitulo_recibo
        ))

        recibo_info = [
            [
                Paragraph(f"<b>No. Comprobante:</b> #000{pago.id}", cuerpo_recibo),
                Paragraph(f"<b>Fecha:</b> {escape(str(pago.fecha or ''))}", cuerpo_recibo)
            ],
            [
                Paragraph(f"<b>Alumno(a):</b> {nombre_alumno_esc}", cuerpo_recibo),
                Paragraph(f"<b>Grado:</b> {grado_alumno_esc}", cuerpo_recibo)
            ],
            [
                Paragraph(f"<b>Pagado por:</b> {pagado_por_esc}", cuerpo_recibo),
                Paragraph(f"<b>Mes Aplicado:</b> {mes_aplicado_esc}", cuerpo_recibo),
            ]
        ]

        tabla_info = Table(recibo_info, colWidths=[280, 240])

        tabla_info.setStyle(TableStyle([
            ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
            ('BACKGROUND', (0, 0), (-1, -1), colors.HexColor('#F8FAFC')),
            ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CBD5E1')),
            ('TOPPADDING', (0, 0), (-1, -1), 4),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
            ('LEFTPADDING', (0, 0), (-1, -1), 8),
        ]))

        bloque.extend([tabla_info, Spacer(1, 6)])

        detalle_data = [
            [
                Paragraph(
                    "<b>Concepto del Pago / Cuota</b>",
                    ParagraphStyle(
                        'H',
                        parent=cuerpo_recibo,
                        textColor=colors.whitesmoke
                    )
                ),
                Paragraph(
                    "<b>Monto (Q.)</b>",
                    ParagraphStyle(
                        'H',
                        parent=cuerpo_recibo,
                        textColor=colors.whitesmoke
                    )
                )
            ],
            [
                Paragraph(concepto_esc, cuerpo_recibo),
                Paragraph(f"<b>Q. {float(pago.monto or 0):.2f}</b>", cuerpo_recibo)
            ]
        ]

        tabla_detalle = Table(detalle_data, colWidths=[380, 140])

        tabla_detalle.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#5C8001')),
            ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CBD5E1')),
            ('TOPPADDING', (0, 0), (-1, -1), 5),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
            ('LEFTPADDING', (0, 0), (-1, -1), 8),
        ]))

        bloque.extend([tabla_detalle, Spacer(1, 22)])

        firmas = Table([
            ['____________________________________', '____________________________________'],
            ['Firma de Recibido', 'Firma y Sello de Dirección']
        ], colWidths=[260, 260])

        firmas.setStyle(TableStyle([
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('TEXTCOLOR', (0, 0), (-1, -1), colors.HexColor('#4B5563')),
            ('FONTSIZE', (0, 0), (-1, -1), 8),
        ]))

        bloque.append(firmas)

        return bloque

    # Mitad superior: ORIGINAL
    elements.extend(
        construir_bloque_recibo("ORIGINAL — ALUMNO / PADRE DE FAMILIA")
    )

    # Línea divisoria de corte en el centro de la hoja
    elements.append(Spacer(1, 14))

    elements.append(Paragraph(
        "- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - ✂ CORTE AQUÍ ✂ - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -",
        ParagraphStyle(
            'Corte',
            parent=styles['Normal'],
            fontSize=7.5,
            textColor=colors.gray,
            alignment=1
        )
    ))

    elements.append(Spacer(1, 14))

    # Mitad inferior: COPIA
    elements.extend(
        construir_bloque_recibo("COPIA — CONTROL DE ADMINISTRACIÓN")
    )

    doc.build(elements)

    buffer.seek(0)

    nombre_archivo_est = (
        estudiante.nombre if estudiante else 'Alumno'
    ).replace(' ', '_')

    filename = f"Recibo_Pago_{pago.id}_{nombre_archivo_est}.pdf"

    return send_file(
        buffer,
        as_attachment=True,
        download_name=filename,
        mimetype='application/pdf'
    )


# -----------------------------------------------------------------------------
# PERFIL ESTUDIANTIL (SOLO ADMIN): datos completos + historial de notas por año
# -----------------------------------------------------------------------------
@app.route('/admin/estudiante/<int:estudiante_id>/perfil')
def perfil_estudiante(estudiante_id):
    anio_actual = obtener_anio_escolar_actual()
    if 'user_id' not in session or session.get('rol') not in ['admin', 'secretaria']:
        flash('No tienes permisos para acceder a este expediente.', 'error')
        return redirect(url_for('dashboard'))

    estudiante = Estudiante.query.get_or_404(estudiante_id)
    notas = Nota.query.filter(
        Nota.estudiante_id == estudiante.id,
        Nota.materia != 'Evaluación General'
    ).order_by(Nota.anio_escolar.desc(), Nota.id).all()

    historial = {}  # {2026: {'grado': ..., 'notas': [...], 'promedio': ...}}
    for n in notas:
        bloque = historial.setdefault(n.anio_escolar, {'grado': n.grado or 'N/D', 'notas': []})
        bloque['notas'].append(n)
    for b in historial.values():
        proms = [n.promedio_final for n in b['notas'] if n.promedio_final > 0]
        b['promedio'] = sum(proms) / len(proms) if proms else 0.0

    pagos = Pago.query.filter_by(estudiante_id=estudiante.id).order_by(Pago.anio_escolar.desc(), Pago.id.desc()).all()

    return render_template(
        'perfil_est.html',
        estudiante=estudiante,
        historial=historial,
        pagos=pagos,
        anio_activo=anio_actual,
        rol=session.get('rol')
    )

# -----------------------------------------------------------------------------
# Estudiante estado posterior a cerrar el ciclo escolar por parte del administrador
# -----------------------------------------------------------------------------
@app.route('/admin/estudiante/<int:estudiante_id>/actualizar-estado', methods=['POST'])
def actualizar_estado_estudiante(estudiante_id):
    anio_actual = obtener_anio_escolar_actual()
    if not usuario_actual_es_admin():
        flash('Acceso no autorizado.', 'error')
        return redirect(url_for('login'))

    estudiante = Estudiante.query.get_or_404(estudiante_id)

    nuevo_grado = (request.form.get('nuevo_grado') or '').strip()
    nuevo_estado = (request.form.get('estado_academico') or '').strip()  # 'Activo' o 'Inactivo'

    if nuevo_grado and nuevo_grado not in GRADOS:
        flash('El grado seleccionado no es válido.', 'error')
        return redirect(url_for('perfil_estudiante', estudiante_id=estudiante.id))

    if nuevo_estado and nuevo_estado not in ('Activo', 'Inactivo'):
        flash('El estado seleccionado no es válido.', 'error')
        return redirect(url_for('perfil_estudiante', estudiante_id=estudiante.id))

    try:
        if nuevo_grado:
            estudiante.grado = nuevo_grado
        if nuevo_estado:
            estudiante.estado_academico = nuevo_estado

        # Si queda activo, sincronizamos las materias del ciclo escolar actual según su grado
        if estudiante.estado_academico == 'Activo':
            sincronizar_materias_grado_estudiante(
                estudiante, anio_escolar=anio_actual, borrar_sin_nota=True
            )

        db.session.commit()
        flash(f'Se actualizó correctamente el registro de {estudiante.nombre}.', 'success')
    except Exception as error:
        db.session.rollback()
        flash(f'Error al actualizar el estado del estudiante: {error}', 'error')

    return redirect(url_for('perfil_estudiante', estudiante_id=estudiante.id))
# -----------------------------------------------------------------------------
# EDITAR ESTUDIANTE / FICHA
# -----------------------------------------------------------------------------
@app.route('/estudiante/<int:estudiante_id>/editar', methods=['GET', 'POST'])
def editar_estudiante(estudiante_id):
    if 'user_id' not in session or session.get('rol') not in ['admin', 'secretaria']:
        flash('No tienes permisos para editar esta ficha.', 'error')
        return redirect(url_for('login'))

    estudiante = Estudiante.query.get_or_404(estudiante_id)
    anio_actual = obtener_anio_escolar_actual()

    if request.method == 'POST':
        grado_nuevo = (request.form.get('grado') or '').strip()
        if grado_nuevo and grado_nuevo not in GRADOS:
            flash('El grado seleccionado no es válido.', 'error')
            return render_template('editar_estudiante.html', estudiante=estudiante)

        cambio_de_grado = bool(grado_nuevo and grado_nuevo != estudiante.grado)

        if cambio_de_grado and estudiante.estado_academico == 'Activo':
            tiene_notas_ciclo = Nota.query.filter(
                Nota.estudiante_id == estudiante.id,
                Nota.anio_escolar == anio_actual,
                or_(
                    Nota.bimestre_1 > 0,
                    Nota.bimestre_2 > 0,
                    Nota.bimestre_3 > 0,
                    Nota.bimestre_4 > 0,
                    Nota.promedio_final > 0,
                )
            ).count() > 0

            if tiene_notas_ciclo:
                flash(
                    f'No se puede cambiar de "{estudiante.grado}" a "{grado_nuevo}" porque el alumno ya tiene calificaciones cargadas en el ciclo {anio_actual}.',
                    'error'
                )
                return redirect(url_for('editar_estudiante', estudiante_id=estudiante.id))

        fecha_nac_str = (request.form.get('fecha_nacimiento') or '').strip()
        fecha_nacimiento = parsear_fecha_nacimiento(fecha_nac_str)
        if fecha_nac_str and fecha_nacimiento == 'INVALIDA':
            flash('La fecha de nacimiento no tiene un formato válido (AAAA-MM-DD).', 'error')
            return redirect(url_for('editar_estudiante', estudiante_id=estudiante.id))

        nombre_nuevo = (request.form.get('nombre') or '').strip()
        if not nombre_nuevo:
            flash('El nombre del estudiante no puede quedar vacío.', 'error')
            return redirect(url_for('editar_estudiante', estudiante_id=estudiante.id))

        cui_nuevo = (request.form.get('cui') or '').strip() or None
        if cui_nuevo and Estudiante.query.filter(
            Estudiante.cui == cui_nuevo, Estudiante.id != estudiante.id
        ).first():
            flash(f'Ya existe otro estudiante con el CUI {cui_nuevo}.', 'error')
            return redirect(url_for('editar_estudiante', estudiante_id=estudiante.id))

        estudiante.nombre = nombre_nuevo
        if grado_nuevo:
            estudiante.grado = grado_nuevo
        estudiante.cui = cui_nuevo
        estudiante.genero = request.form.get('genero')

        if fecha_nacimiento:
            estudiante.fecha_nacimiento = fecha_nacimiento

        estudiante.padre = request.form.get('padre')
        estudiante.madre = request.form.get('madre')
        estudiante.tutor = request.form.get('tutor')
        estudiante.telefono = request.form.get('telefono')
        estudiante.direccion = request.form.get('direccion')
        estudiante.tipo_sangre = request.form.get('tipo_sangre')
        estudiante.alergias_enfermedades = request.form.get('alergias_enfermedades')

        if 'foto' in request.files:
            file = request.files['foto']
            nueva_foto = procesar_y_guardar_imagen(file, estudiante.cui)
            if nueva_foto:
                if estudiante.foto and estudiante.foto != nueva_foto:
                    ruta_vieja = os.path.join(app.root_path, 'static', 'uploads', estudiante.foto)
                    if os.path.exists(ruta_vieja):
                        try:
                            os.remove(ruta_vieja)
                        except Exception:
                            pass
                estudiante.foto = nueva_foto

        if cambio_de_grado and estudiante.estado_academico == 'Activo':
            sincronizar_materias_grado_estudiante(
                estudiante, anio_escolar=anio_actual, borrar_sin_nota=True
            )

        db.session.commit()
        flash('¡Ficha del estudiante actualizada con éxito!', 'success')
        return redirect(url_for('listar_alumnos'))

    return render_template('editar_estudiante.html', estudiante=estudiante)
# -----------------------------------------------------------------------------
# ELIMINAR ESTUDIANTE
# -----------------------------------------------------------------------------
@app.route('/estudiante/<int:estudiante_id>/eliminar', methods=['POST'])
def eliminar_estudiante(estudiante_id):
    if not usuario_actual_es_admin():
        return redirect(url_for('dashboard'))

    estudiante = Estudiante.query.get_or_404(estudiante_id)

    tiene_pagos = Pago.query.filter_by(estudiante_id=estudiante.id).count() > 0
    if tiene_pagos:
        flash(
            f'No se puede eliminar a "{estudiante.nombre}" porque tiene historial de pagos registrado. Cambia su estado a "Inactivo" para conservar la trazabilidad financiera.',
            'error'
        )
        return redirect(url_for('listar_alumnos'))

    tiene_notas_cargadas = Nota.query.filter(
        Nota.estudiante_id == estudiante.id,
        or_(
            Nota.bimestre_1 > 0,
            Nota.bimestre_2 > 0,
            Nota.bimestre_3 > 0,
            Nota.bimestre_4 > 0,
            Nota.promedio_final > 0,
            Nota.cerrado.is_(True)
        )
    ).count() > 0

    if tiene_notas_cargadas:
        flash(
            f'No se puede eliminar a "{estudiante.nombre}" porque ya tiene calificaciones cargadas. Cambia su estado a "Inactivo" para conservar el historial académico.',
            'error'
        )
        return redirect(url_for('listar_alumnos'))

    if estudiante.foto:
        try:
            ruta_foto = os.path.join(app.root_path, 'static', 'uploads', estudiante.foto)
            if os.path.exists(ruta_foto):
                os.remove(ruta_foto)
        except Exception:
            pass

    nombre_eliminado = estudiante.nombre
    db.session.delete(estudiante)
    db.session.commit()
    flash(f'Estudiante "{nombre_eliminado}" eliminado correctamente.', 'success')
    return redirect(url_for('listar_alumnos'))

@app.route('/docente/descargar-lista-excel')
def descargar_lista_docente_excel():
    anio_actual = obtener_anio_escolar_actual()
    if 'user_id' not in session:
        return redirect(url_for('login'))
        
    rol = session.get('rol')
    grado_asignado = session.get('grado_asignado')
    grado_consultar = grado_asignado if rol == 'maestro' else request.args.get('grado', 'Pre-kinder')

    # Alumnos ACTIVOS ordenados alfabéticamente
    estudiantes = Estudiante.query.filter_by(
        grado=grado_consultar, estado_academico='Activo'
    ).order_by(Estudiante.nombre.asc()).all()

   
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Lista de Control"

    ws.views.sheetView[0].showGridLines = True

    HEADER_BG = "065F46" 
    ZEBRA_BG = "F0FDF4"  
    BORDER_COLOR = "CBD5E1"

    font_title = Font(name="Calibri", size=14, bold=True, color="065F46")
    font_subtitle = Font(name="Calibri", size=10, italic=True, color="4B5563")
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_data = Font(name="Calibri", size=11)

    fill_header = PatternFill(start_color=HEADER_BG, end_color=HEADER_BG, fill_type="solid")
    fill_zebra = PatternFill(start_color=ZEBRA_BG, end_color=ZEBRA_BG, fill_type="solid")

    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")

    thin_side = Side(border_style="thin", color=BORDER_COLOR)
    thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    # Títulos del documento
    ws.merge_cells("A1:H1")
    ws["A1"] = f"Hope4Guatemala — Listado y Control de Alumnos"
    ws["A1"].font = font_title
    ws["A1"].alignment = align_left

    ws.merge_cells("A2:H2")
    ws["A2"] = f"Grado: {grado_consultar} | Total Activos: {len(estudiantes)} | Ciclo Escolar: {anio_actual}"
    ws["A2"].font = font_subtitle
    ws["A2"].alignment = align_left

    # Encabezados de tabla
    headers = ["No.", "Nombre del Estudiante", " ", " ", " ", " ", " ", "Observaciones"]
    ws.row_dimensions[4].height = 26

    for col_idx, header_text in enumerate(headers, start=1):
        cell = ws.cell(row=4, column=col_idx, value=header_text)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = align_center
        cell.border = thin_border

    # Poblar alumnos y dejar filas editables
    for idx, est in enumerate(estudiantes, start=1):
        row_num = idx + 4
        ws.row_dimensions[row_num].height = 22

        c_num = ws.cell(row=row_num, column=1, value=idx)
        c_nom = ws.cell(row=row_num, column=2, value=est.nombre)

        c_num.alignment = align_center
        c_nom.alignment = align_left
        

        for cell in (c_num, c_nom):
            cell.font = font_data
            cell.border = thin_border

        for col_idx in range(3, 9):
            c_edit = ws.cell(row=row_num, column=col_idx, value="")
            c_edit.font = font_data
            c_edit.alignment = align_center if col_idx < 8 else align_left
            c_edit.border = thin_border

            if row_num % 2 == 0:
                c_num.fill = fill_zebra
                c_nom.fill = fill_zebra
                c_edit.fill = fill_zebra

    col_widths = {"A": 6, "B": 36, "C": 18, "D": 18, "E": 18, "F": 18, "G": 18, "H": 25}
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width


    ws.freeze_panes = "A5"


    stream = io.BytesIO()
    wb.save(stream)
    stream.seek(0)

    filename = f"Lista_{grado_consultar.replace(' ', '_')}.xlsx"
    return send_file(
        stream,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )
@app.route('/calificaciones/por-materia', methods=['GET', 'POST'])
def calificar_por_materia():
    anio_actual = obtener_anio_escolar_actual()
    if 'user_id' not in session:
        return redirect(url_for('login'))
    if session.get('rol') == 'secretaria':
        return redirect(url_for('dashboard'))

    rol = session.get('rol')
    grado_asignado = session.get('grado_asignado')

    if rol == 'maestro':
        grado = grado_asignado
    else:
        grado = (request.values.get('grado') or request.args.get('grado') or 'Pre-kinder').strip()
        if grado not in GRADOS:
            grado = 'Pre-kinder'

    materias_disponibles = obtener_materias_por_grado(grado)

    materia_seleccionada = (request.args.get('materia') or '').strip()
    if materia_seleccionada not in materias_disponibles:
        materia_seleccionada = materias_disponibles[0]

    try:
        bimestre_seleccionado = int(request.args.get('bimestre', 1))
        if bimestre_seleccionado not in (1, 2, 3, 4):
            bimestre_seleccionado = 1
    except (TypeError, ValueError):
        bimestre_seleccionado = 1

    estudiantes = Estudiante.query.filter_by(
        grado=grado, estado_academico='Activo'
    ).order_by(Estudiante.nombre.asc()).all()

    if request.method == 'POST':
        materia_form = (request.form.get('materia') or '').strip()
        if materia_form not in materias_disponibles:
            flash('La asignatura seleccionada no corresponde al grado.', 'error')
            return redirect(url_for('calificar_por_materia', grado=grado, materia=materia_seleccionada, bimestre=bimestre_seleccionado))

        try:
            bimestre_form = int(request.form.get('bimestre', bimestre_seleccionado))
            if bimestre_form not in (1, 2, 3, 4):
                raise ValueError
        except (TypeError, ValueError):
            flash('El bimestre seleccionado no es válido.', 'error')
            return redirect(url_for('calificar_por_materia', grado=grado, materia=materia_form, bimestre=bimestre_seleccionado))

        campo_bimestre = f"bimestre_{bimestre_form}"

        try:
            for est in estudiantes:
                if est.estado_academico != 'Activo' or est.grado not in GRADOS:
                    continue
                nota_obj = Nota.query.filter_by(
                    estudiante_id=est.id,
                    materia=materia_form,
                    anio_escolar=anio_actual
                ).first()

                if not nota_obj:
                    nota_obj = Nota(
                        estudiante_id=est.id,
                        materia=materia_form,
                        grado=est.grado,
                        anio_escolar=anio_actual,
                        bimestre_1=0.0, bimestre_2=0.0, bimestre_3=0.0, bimestre_4=0.0,
                        promedio_final=0.0,
                        estado_aprobacion='Pendiente'
                    )
                    db.session.add(nota_obj)

                valor_actual = float(getattr(nota_obj, campo_bimestre, 0.0) or 0.0)
                if rol != 'admin' and valor_actual > 0:
                    continue

                input_name = f"nota_{est.id}"
                valor_str = (request.form.get(input_name) or '').strip()

                if valor_str:
                    nuevo_valor = validar_nota(valor_str)
                    setattr(nota_obj, campo_bimestre, nuevo_valor)
                else:
                    setattr(nota_obj, campo_bimestre, 0.0)

                promedio, estado = calcular_estado_asignatura(
                    nota_obj.bimestre_1,
                    nota_obj.bimestre_2,
                    nota_obj.bimestre_3,
                    nota_obj.bimestre_4
                )
                nota_obj.promedio_final = promedio
                nota_obj.estado_aprobacion = estado

            db.session.commit()
            flash('Calificaciones de la asignatura guardadas correctamente.', 'success')
        except ValueError as error:
            db.session.rollback()
            flash(str(error), 'error')

        return redirect(url_for('calificar_por_materia', grado=grado, materia=materia_form, bimestre=bimestre_form))

    notas_dict = {}
    estados_bimestre = {}
    campo_actual = f"bimestre_{bimestre_seleccionado}"

    for est in estudiantes:
        n = Nota.query.filter_by(
            estudiante_id=est.id,
            materia=materia_seleccionada,
            anio_escolar=anio_actual
        ).first()
        notas_dict[est.id] = n

        nota_b = float(getattr(n, campo_actual, 0.0) or 0.0) if n else 0.0
        if nota_b <= 0.0:
            estados_bimestre[est.id] = 'Pendiente'
        elif nota_b >= 60.0:
            estados_bimestre[est.id] = 'Aprobado'
        else:
            estados_bimestre[est.id] = 'Reprobado'

    grados_disponibles = list(GRADOS) if 'GRADOS' in globals() else []

    return render_template(
        'calificar_por_materia.html',
        estudiantes=estudiantes,
        materias=materias_disponibles,
        materia_seleccionada=materia_seleccionada,
        bimestre_seleccionado=bimestre_seleccionado,
        notas_dict=notas_dict,
        estados_bimestre=estados_bimestre,
        grado_seleccionado=grado,
        grados=grados_disponibles,
        rol=rol,
        es_admin=(rol == 'admin'),
        enumerate=enumerate
    )
# -----------------------------------------------------------------------------
# PDF: HISTORIAL FINANCIERO / ESTADO DE CUENTA DEL ALUMNO
# -----------------------------------------------------------------------------

@app.route('/estudiante/<int:estudiante_id>/historial-financiero-pdf')
def descargar_historial_financiero_pdf(estudiante_id):
    anio_actual = obtener_anio_escolar_actual()

    if not usuario_puede_secretaria():
        return redirect(url_for('login'))

    estudiante = Estudiante.query.get_or_404(estudiante_id)

    pagos = Pago.query.filter_by(estudiante_id=estudiante.id).order_by(
        Pago.anio_escolar.desc(), Pago.id.desc()
    ).all()

    buffer = io.BytesIO()

    doc = SimpleDocTemplate(
        buffer, pagesize=letter, rightMargin=35, leftMargin=35,
        topMargin=30, bottomMargin=35
    )

    elements = []

    agregar_encabezado_pdf(
        elements, 'Estado de Cuenta e Historial Financiero', 55
    )

    _, _, cuerpo = estilos_pdf()

    nombre_esc = escape(str(estudiante.nombre or ''))
    grado_esc = escape(str(estudiante.grado or ''))
    estado_pago_esc = escape(str(estudiante.estado_pago or ''))

    elements.extend([
        Paragraph(f'<b>Nombre del Alumno(a):</b> {nombre_esc}', cuerpo),
        Paragraph(f'<b>Nivel / Grado:</b> {grado_esc}', cuerpo),
        Paragraph(f'<b>Estado de Pago Actual:</b> {estado_pago_esc}', cuerpo),
        Spacer(1, 10),
    ])

    pagos_por_anio = {}

    for p in pagos:
        anio_pago = p.anio_escolar if p.anio_escolar else anio_actual
        pagos_por_anio.setdefault(anio_pago, []).append(p)

    estilo_ciclo = ParagraphStyle(
        'TituloCicloFinanciero',
        parent=cuerpo,
        fontName='Helvetica-Bold',
        fontSize=10.5,
        textColor=colors.HexColor('#065F46'),
        spaceBefore=6,
        spaceAfter=4
    )

    estilo_subtotal = ParagraphStyle(
        'SubtotalCicloFinanciero',
        parent=cuerpo,
        fontName='Helvetica-Bold',
        fontSize=9.5,
        textColor=colors.HexColor('#1F2937'),
        alignment=2,
        spaceAfter=10
    )

    total_general = 0.0

    if pagos_por_anio:

        for anio_p in sorted(pagos_por_anio.keys(), reverse=True):

            lista_pagos = pagos_por_anio[anio_p]

            elements.append(
                Paragraph(
                    f'Ciclo Escolar {escape(str(anio_p))}',
                    estilo_ciclo
                )
            )

            data = [['Concepto', 'Mes Aplicado', 'Fecha', 'Monto (Q.)']]

            subtotal_anio = 0.0

            for p in lista_pagos:

                monto_val = float(p.monto or 0.0)

                es_anulado = (p.estado == 'Anulado')

                # Identificar pagos anulados sin eliminarlos del historial
                concepto_txt = (
                    f"{p.concepto or ''} [ANULADO: {p.motivo_anulacion or 'Sin motivo'}]"
                    if es_anulado
                    else (p.concepto or '')
                )

                monto_txt = (
                    f'Q. {monto_val:.2f} (Anulado)'
                    if es_anulado
                    else f'Q. {monto_val:.2f}'
                )

                # Solo sumar pagos activos
                if not es_anulado:
                    subtotal_anio += monto_val

                mes_esc = escape(str(p.mes_aplicado or 'General'))
                fecha_esc = escape(str(p.fecha or ''))

                data.append([
                    Paragraph(escape(str(concepto_txt)), cuerpo),
                    mes_esc,
                    fecha_esc,
                    monto_txt
                ])

            # El total general solo recibe los subtotales activos
            total_general += subtotal_anio

            tabla = Table(
                data,
                colWidths=[210, 100, 90, 100],
                repeatRows=1
            )

            tabla.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#065F46')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                ('ALIGN', (0, 1), (0, -1), 'LEFT'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, -1), 8),
                ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CBD5E1')),
                ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#F8FAFC')),
                ('TOPPADDING', (0, 0), (-1, -1), 5),
                ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
            ]))

            # Marcar visualmente las filas de pagos anulados
            for fila, pago in enumerate(lista_pagos, start=1):
                if pago.estado == 'Anulado':
                    tabla.setStyle(TableStyle([
                        ('TEXTCOLOR', (0, fila), (-1, fila), colors.HexColor('#DC2626')),
                        ('BACKGROUND', (0, fila), (-1, fila), colors.HexColor('#FEF2F2')),
                    ]))

            elements.extend([
                tabla,
                Spacer(1, 6),
                Paragraph(
                    f'Total Ciclo {escape(str(anio_p))}: Q. {subtotal_anio:.2f}',
                    estilo_subtotal
                )
            ])

    else:
        elements.append(
            Paragraph(
                '<i>No hay pagos registrados para este estudiante.</i>',
                cuerpo
            )
        )

    elements.append(Spacer(1, 8))

    elements.append(Paragraph(
        f'<b>Total General Pagado:</b> Q. {total_general:.2f}',
        ParagraphStyle(
            'Total',
            parent=cuerpo,
            fontName='Helvetica-Bold',
            fontSize=10.5,
            textColor=colors.HexColor('#065F46'),
            alignment=2
        )
    ))

    doc.build(elements)

    buffer.seek(0)

    nombre_archivo = (estudiante.nombre or 'Estudiante').replace(' ', '_')
    filename = f"Historial_Financiero_{nombre_archivo}.pdf"

    return send_file(
        buffer,
        as_attachment=True,
        download_name=filename,
        mimetype='application/pdf'
    )

#-------------------------------------------------------------------------------
#                             VISTA DE CALIFICACIONES
#-------------------------------------------------------------------------------
@app.route('/calificaciones')
def gestionar_calificaciones():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    if session.get('rol') == 'secretaria':
        return redirect(url_for('dashboard'))

    rol = session.get('rol')
    grado_asignado = session.get('grado_asignado')

    if rol == 'maestro':
        grado_filtro = grado_asignado
        # El maestro solo ve alumnos ACTIVOS de su grado
        estudiantes = Estudiante.query.filter_by(
            grado=grado_filtro, estado_academico='Activo'
        ).order_by(Estudiante.nombre).all() if grado_filtro else []
    else:
        # El admin también ve únicamente los alumnos ACTIVOS del grado seleccionado en calificaciones
        grado_filtro = (request.args.get('grado') or 'Pre-kinder').strip()
        if grado_filtro not in GRADOS:
            grado_filtro = 'Pre-kinder'
        estudiantes = Estudiante.query.filter_by(
            grado=grado_filtro, estado_academico='Activo'
        ).order_by(Estudiante.nombre).all()

    grados_disponibles = list(GRADOS)

    return render_template(
        'calificaciones.html',
        estudiantes=estudiantes,
        grados=grados_disponibles,
        grado_seleccionado=grado_filtro,
        grado_asignado=grado_asignado,
        rol=rol
    )
# -----------------------------------------------------------------------------
# PDF: FICHA DE INSCRIPCIÓN OFICIAL
# -----------------------------------------------------------------------------
@app.route('/estudiante/<int:estudiante_id>/ficha-inscripcion-pdf')
def descargar_ficha_inscripcion_pdf(estudiante_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    estudiante = Estudiante.query.get_or_404(estudiante_id)
    if not maestro_puede_ver(estudiante):
        return redirect(url_for('dashboard'))

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer, pagesize=letter, rightMargin=40, leftMargin=40,
        topMargin=30, bottomMargin=35
    )
    elements = []
    _, _, cuerpo = estilos_pdf()
    
    agregar_encabezado_pdf(elements, 'FICHA DE INSCRIPCIÓN OFICIAL', 55)
    elements.append(Spacer(1, 10))

    foto_flowable = Paragraph("<b>[Sin Fotografía]</b>", cuerpo)
    if estudiante.foto:
        ruta_foto = os.path.join(app.root_path, 'static', 'uploads', estudiante.foto)
        if os.path.exists(ruta_foto):
            try:
                foto_flowable = Image(ruta_foto, width=80, height=100)
            except:
                pass

    nombre_esc = escape(str(estudiante.nombre or ''))
    cui_esc = escape(str(estudiante.cui or 'N/D'))
    grado_esc = escape(str(estudiante.grado or ''))
    genero_esc = escape(str(estudiante.genero or 'N/D'))
    padre_esc = escape(str(estudiante.padre or 'No registrado'))
    madre_esc = escape(str(estudiante.madre or 'No registrado'))
    tutor_esc = escape(str(estudiante.tutor or 'No registrado'))
    telefono_esc = escape(str(estudiante.telefono or 'No registrado'))
    direccion_esc = escape(str(estudiante.direccion or 'No registrado'))

    info_basica_data = [
        [
            Paragraph(f"<b>Nombre del Alumno(a):</b><br/>{nombre_esc}", cuerpo),
            Paragraph(f"<b>CUI / Documento:</b><br/>{cui_esc}", cuerpo),
            foto_flowable
        ],
        [
            Paragraph(f"<b>Fecha de Nacimiento:</b><br/>{estudiante.fecha_nacimiento.strftime('%d/%m/%Y') if estudiante.fecha_nacimiento else 'N/D'}", cuerpo),
            Paragraph(f"<b>Edad Actual:</b><br/>{estudiante.edad} años", cuerpo),
            "" 
        ],
        [
            Paragraph(f"<b>Nivel / Grado:</b><br/>{grado_esc}", cuerpo),
            Paragraph(f"<b>Género:</b><br/>{genero_esc}", cuerpo),
            ""
        ]
    ]

    tabla_basica = Table(info_basica_data, colWidths=[200, 190, 110])
    tabla_basica.setStyle(TableStyle([
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('SPAN', (2, 0), (2, 2)), 
        ('BACKGROUND', (0, 0), (-1, -1), colors.HexColor('#F8FAFC')),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CBD5E1')),
        ('TOPPADDING', (0, 0), (-1, -1), 6),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
        ('LEFTPADDING', (0, 0), (-1, -1), 8),
        ('RIGHTPADDING', (0, 0), (-1, -1), 8),
    ]))
    
    elements.extend([tabla_basica, Spacer(1, 15)])
    elements.append(Paragraph("<b>INFORMACIÓN FAMILIAR Y DE CONTACTO</b>", ParagraphStyle('SubSec', parent=cuerpo, fontName='Helvetica-Bold', textColor=colors.HexColor('#065F46'), spaceAfter=6)))

    familia_data = [
        [Paragraph(f"<b>Padre:</b> {padre_esc}", cuerpo)],
        [Paragraph(f"<b>Madre:</b> {madre_esc}", cuerpo)],
        [Paragraph(f"<b>Tutor o Encargado:</b> {tutor_esc}", cuerpo)],
        [Paragraph(f"<b>Teléfono de Contacto:</b> {telefono_esc}", cuerpo)],
        [Paragraph(f"<b>Dirección domiciliar:</b> {direccion_esc}", cuerpo)],
    ]

    tabla_familia = Table(familia_data, colWidths=[500])
    tabla_familia.setStyle(TableStyle([
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('BACKGROUND', (0, 0), (-1, -1), colors.HexColor('#FFFFFF')),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CBD5E1')),
        ('TOPPADDING', (0, 0), (-1, -1), 6),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
        ('LEFTPADDING', (0, 0), (-1, -1), 8),
    ]))

    elements.extend([tabla_familia, Spacer(1, 40)])

    firmas = Table([
        ['___________________________________', '___________________________________'],
        ['Firma del Padre, Madre o Tutor', 'Firma y Sello de Dirección']
    ], colWidths=[250, 250])
    firmas.setStyle(TableStyle([
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('TEXTCOLOR', (0, 0), (-1, -1), colors.HexColor('#4B5563')),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
    ]))
    elements.append(firmas)

    doc.build(elements)
    buffer.seek(0)
    filename = f"Ficha_Inscripcion_{estudiante.nombre.replace(' ', '_')}.pdf"
    return send_file(buffer, as_attachment=True, download_name=filename, mimetype='application/pdf')


# -----------------------------------------------------------------------------
# PDF: BOLETA INDIVIDUAL Y BOLETA HISTÓRICA
# -----------------------------------------------------------------------------
def estilos_pdf():
    styles = getSampleStyleSheet()
    titulo = ParagraphStyle(
        'TituloColegio', parent=styles['Heading1'], fontSize=15,
        textColor=colors.HexColor('#065F46'), alignment=1, spaceAfter=4
    )
    subtitulo = ParagraphStyle(
        'SubtituloColegio', parent=styles['Normal'], fontSize=9,
        textColor=colors.HexColor('#4B5563'), alignment=1, spaceAfter=12
    )
    cuerpo = ParagraphStyle(
        'CuerpoColegio', parent=styles['Normal'], fontSize=9,
        textColor=colors.HexColor('#1F2937'), spaceAfter=4
    )
    return titulo, subtitulo, cuerpo


def agregar_encabezado_pdf(elements, subtitulo_texto, logo_size=50):
    styles = getSampleStyleSheet()
    titulo = ParagraphStyle(
        'TituloColegio', parent=styles['Heading1'], fontSize=15,
        textColor=colors.HexColor('#5C8001'), alignment=1, spaceAfter=2
    )
    datos_contacto = ParagraphStyle(
        'DatosContacto', parent=styles['Normal'], fontSize=8,
        textColor=colors.HexColor('#4B5563'), alignment=1, spaceAfter=6, leading=10
    )
    subtitulo = ParagraphStyle(
        'SubtituloColegio', parent=styles['Normal'], fontSize=9.5,
        textColor=colors.HexColor('#1F2937'), fontName='Helvetica-Bold',
        alignment=1, spaceAfter=12
    )
    try:
        logo = Image(ruta_logo(), width=logo_size, height=logo_size)
        logo.hAlign = 'CENTER'
        elements.extend([logo, Spacer(1, 4)])
    except Exception:
        pass

    elements.append(Paragraph('CENTRO EDUCATIVO ESPERANZA PARA GUATEMALA', titulo))
    elements.append(Paragraph(
        'Lote 65, calle principal asentamiento Ebenezer, Palín, Escuintla.<br/>'
        'Teléfonos: 3572-4900 / 5815-0743 / 4703-2344 | Correo: centroeducativohope4guatemala@gmail.com',
        datos_contacto
    ))
    elements.append(Paragraph(subtitulo_texto, subtitulo))
    
@app.route('/estudiante/<int:estudiante_id>/boleta-pdf')
def descargar_boleta_pdf(estudiante_id):
    anio_actual = obtener_anio_escolar_actual()
    if 'user_id' not in session:
        return redirect(url_for('login'))

    estudiante = Estudiante.query.get_or_404(estudiante_id)
    if not maestro_puede_ver(estudiante):
        return redirect(url_for('dashboard'))

    notas = Nota.query.filter(
        Nota.estudiante_id == estudiante.id,
        Nota.anio_escolar == anio_actual,
        Nota.materia != 'Evaluación General'
    ).order_by(Nota.id).all()

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer, pagesize=letter, rightMargin=35, leftMargin=35,
        topMargin=30, bottomMargin=35
    )
    elements = []
    _, _, cuerpo = estilos_pdf()

    agregar_encabezado_pdf(
        elements, f'BOLETA DE CALIFICACIONES — CICLO {escape(str(anio_actual))}', 55
    )

    nombre_esc = escape(str(estudiante.nombre or ''))
    grado_esc = escape(str(estudiante.grado or ''))

    elements.extend([
        Paragraph(f'<b>Alumno(a):</b> {nombre_esc}', cuerpo),
        Paragraph(f'<b>Nivel / Grado:</b> {grado_esc} &nbsp;&nbsp;|&nbsp;&nbsp; <b>Ciclo Escolar:</b> {escape(str(anio_actual))}', cuerpo),
        Spacer(1, 10),
    ])

    data = [['Asignatura', 'B1', 'B2', 'B3', 'B4', 'Promedio', 'Estado']]
    promedios_validos = []

    for n in notas:
        b1 = float(n.bimestre_1 or 0.0)
        b2 = float(n.bimestre_2 or 0.0)
        b3 = float(n.bimestre_3 or 0.0)
        b4 = float(n.bimestre_4 or 0.0)
        prom, estado = calcular_estado_asignatura(b1, b2, b3, b4)

        if any(v > 0.0 for v in (b1, b2, b3, b4)):
            promedios_validos.append(prom)

        data.append([
            Paragraph(escape(str(n.materia or '')), cuerpo),
            f'{b1:.1f}',
            f'{b2:.1f}',
            f'{b3:.1f}',
            f'{b4:.1f}',
            f'{prom:.1f}',
            Paragraph(escape(estado), cuerpo),
        ])

    tabla = Table(data, colWidths=[185, 45, 45, 45, 45, 65, 80], repeatRows=1)
    tabla.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#065F46')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('ALIGN', (0, 1), (0, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 8),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CBD5E1')),
        ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#F8FAFC')),
        ('TOPPADDING', (0, 0), (-1, -1), 5),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
    ]))

    promedio_general = (sum(promedios_validos) / len(promedios_validos)) if promedios_validos else 0.0
    elements.extend([
        tabla,
        Spacer(1, 12),
        Paragraph(f'<b>Promedio General:</b> {promedio_general:.1f}', cuerpo),
    ])

    doc.build(elements)
    buffer.seek(0)
    filename = f"Boleta_{estudiante.nombre.replace(' ', '_')}_{anio_actual}.pdf"
    return send_file(buffer, as_attachment=True, download_name=filename, mimetype='application/pdf')

@app.route('/calificaciones/boletas-grado-pdf')
def descargar_boletas_grado_pdf():
    anio_actual = obtener_anio_escolar_actual()
    if 'user_id' not in session:
        return redirect(url_for('login'))
    if session.get('rol') == 'secretaria':
        return redirect(url_for('dashboard'))

    rol = session.get('rol')
    if rol == 'maestro':
        grado = session.get('grado_asignado')
    else:
        grado = (request.args.get('grado') or 'Pre-kinder').strip()
        if grado not in GRADOS:
            grado = 'Pre-kinder'

    estudiantes = Estudiante.query.filter_by(
        grado=grado, estado_academico='Activo'
    ).order_by(Estudiante.nombre.asc()).all()

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer, pagesize=letter, rightMargin=35, leftMargin=35,
        topMargin=30, bottomMargin=35
    )
    elements = []
    _, _, cuerpo = estilos_pdf()
    grado_esc = escape(str(grado or ''))

    for idx_est, est in enumerate(estudiantes):
        if idx_est > 0:
            elements.append(PageBreak())

        agregar_encabezado_pdf(
            elements, f'BOLETA DE CALIFICACIONES — {grado_esc} ({escape(str(anio_actual))})', 50
        )
        elements.extend([
            Paragraph(f'<b>Alumno(a):</b> {escape(str(est.nombre or ""))}', cuerpo),
            Paragraph(f'<b>Grado:</b> {grado_esc} &nbsp;&nbsp;|&nbsp;&nbsp; <b>Ciclo Escolar:</b> {escape(str(anio_actual))}', cuerpo),
            Spacer(1, 8),
        ])

        notas_est = Nota.query.filter(
            Nota.estudiante_id == est.id,
            Nota.anio_escolar == anio_actual,
            Nota.materia != 'Evaluación General'
        ).order_by(Nota.id).all()

        data = [['Asignatura', 'B1', 'B2', 'B3', 'B4', 'Promedio', 'Estado']]
        proms_est = []

        for n in notas_est:
            b1 = float(n.bimestre_1 or 0.0)
            b2 = float(n.bimestre_2 or 0.0)
            b3 = float(n.bimestre_3 or 0.0)
            b4 = float(n.bimestre_4 or 0.0)
            prom, estado = calcular_estado_asignatura(b1, b2, b3, b4)

            if any(v > 0.0 for v in (b1, b2, b3, b4)):
                proms_est.append(prom)

            data.append([
                Paragraph(escape(str(n.materia or '')), cuerpo),
                f'{b1:.1f}',
                f'{b2:.1f}',
                f'{b3:.1f}',
                f'{b4:.1f}',
                f'{prom:.1f}',
                Paragraph(escape(estado), cuerpo),
            ])

        tabla = Table(data, colWidths=[185, 45, 45, 45, 45, 65, 80], repeatRows=1)
        tabla.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#065F46')),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('ALIGN', (0, 1), (0, -1), 'LEFT'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, -1), 8),
            ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CBD5E1')),
            ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#F8FAFC')),
            ('TOPPADDING', (0, 0), (-1, -1), 5),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
        ]))

        prom_gral = (sum(proms_est) / len(proms_est)) if proms_est else 0.0
        elements.extend([
            tabla,
            Spacer(1, 10),
            Paragraph(f'<b>Promedio General:</b> {prom_gral:.1f}', cuerpo),
        ])

    doc.build(elements)
    buffer.seek(0)
    filename = f"Boletas_{grado.replace(' ', '_')}_{anio_actual}.pdf"
    return send_file(buffer, as_attachment=True, download_name=filename, mimetype='application/pdf')

@app.route('/estudiante/<int:estudiante_id>/boleta-historico-pdf/<int:anio>')
def descargar_boleta_historica_pdf(estudiante_id, anio):
    if 'user_id' not in session or session.get('rol') not in ('admin', 'secretaria'):
        flash('No tienes permiso para descargar boletas históricas.', 'error')
        return redirect(url_for('dashboard'))

    estudiante = Estudiante.query.get_or_404(estudiante_id)
    notas = Nota.query.filter(
        Nota.estudiante_id == estudiante.id,
        Nota.anio_escolar == anio,
        Nota.materia != 'Evaluación General'
    ).order_by(Nota.id).all()

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer, pagesize=letter, rightMargin=35, leftMargin=35,
        topMargin=30, bottomMargin=35
    )
    elements = []
    _, _, cuerpo = estilos_pdf()

    agregar_encabezado_pdf(
        elements, f'BOLETA HISTÓRICA DE CALIFICACIONES — CICLO {escape(str(anio))}', 55
    )

    grado_ciclo = notas[0].grado if (notas and notas[0].grado) else estudiante.grado

    elements.extend([
        Paragraph(f'<b>Alumno(a):</b> {escape(str(estudiante.nombre or ""))}', cuerpo),
        Paragraph(f'<b>Grado del Ciclo:</b> {escape(str(grado_ciclo or ""))} &nbsp;&nbsp;|&nbsp;&nbsp; <b>Ciclo Escolar:</b> {escape(str(anio))}', cuerpo),
        Spacer(1, 10),
    ])

    data = [['Asignatura', 'B1', 'B2', 'B3', 'B4', 'Promedio', 'Estado']]
    promedios_validos = []

    for n in notas:
        b1 = float(n.bimestre_1 or 0.0)
        b2 = float(n.bimestre_2 or 0.0)
        b3 = float(n.bimestre_3 or 0.0)
        b4 = float(n.bimestre_4 or 0.0)
        prom, estado = calcular_estado_asignatura(b1, b2, b3, b4)

        if any(v > 0.0 for v in (b1, b2, b3, b4)):
            promedios_validos.append(prom)

        data.append([
            Paragraph(escape(str(n.materia or '')), cuerpo),
            f'{b1:.1f}',
            f'{b2:.1f}',
            f'{b3:.1f}',
            f'{b4:.1f}',
            f'{prom:.1f}',
            Paragraph(escape(estado), cuerpo),
        ])

    tabla = Table(data, colWidths=[185, 45, 45, 45, 45, 65, 80], repeatRows=1)
    tabla.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#065F46')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('ALIGN', (0, 1), (0, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 8),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CBD5E1')),
        ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#F8FAFC')),
        ('TOPPADDING', (0, 0), (-1, -1), 5),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
    ]))

    promedio_general = (sum(promedios_validos) / len(promedios_validos)) if promedios_validos else 0.0
    elements.extend([
        tabla,
        Spacer(1, 12),
        Paragraph(f'<b>Promedio General del Ciclo:</b> {promedio_general:.1f}', cuerpo),
    ])

    doc.build(elements)
    buffer.seek(0)
    filename = f"Boleta_Historica_{estudiante.nombre.replace(' ', '_')}_{anio}.pdf"
    return send_file(buffer, as_attachment=True, download_name=filename, mimetype='application/pdf')

@app.route('/grado/<string:grado_nombre>/planilla-bimestre-pdf')
def descargar_planilla_bimestre_grado_pdf(grado_nombre):
    anio_actual = obtener_anio_escolar_actual()
    if 'user_id' not in session:
        return redirect(url_for('login'))
        
    # El maestro solo puede descargar la planilla de su propio grado
    if session.get('rol') == 'maestro' and grado_nombre != session.get('grado_asignado'):
        return redirect(url_for('dashboard'))

    bimestre = request.args.get('bimestre', 1, type=int)
    if bimestre not in (1, 2, 3, 4):
        flash('El bimestre seleccionado no es válido.', 'error')
        return redirect(request.referrer or url_for('gestionar_calificaciones'))
    if grado_nombre not in GRADOS:
        flash('El grado seleccionado no es válido.', 'error')
        return redirect(request.referrer or url_for('gestionar_calificaciones'))

    estudiantes = Estudiante.query.filter_by(
        grado=grado_nombre, estado_academico='Activo'
    ).order_by(Estudiante.nombre).all()
    
    if not estudiantes:
        flash('No hay estudiantes activos en este grado.', 'error')
        return redirect(request.referrer or url_for('gestionar_calificaciones'))
        
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=landscape(letter), rightMargin=30, leftMargin=30, topMargin=30, bottomMargin=30)
    elements = []
    styles = getSampleStyleSheet()
    
    title_style = ParagraphStyle('TitleStyle', parent=styles['Heading1'], fontSize=16, textColor=colors.HexColor('#065F46'), alignment=1, spaceAfter=2)
    subtitle_style = ParagraphStyle('SubTitleStyle', parent=styles['Normal'], fontSize=10, textColor=colors.HexColor('#4B5563'), alignment=1, spaceAfter=4)
    
    header_cell_style = ParagraphStyle('HeaderCellStyle', parent=styles['Normal'], fontSize=7.5, leading=9, textColor=colors.whitesmoke, alignment=1, fontName='Helvetica-Bold')
    row_cell_style = ParagraphStyle('RowCellStyle', parent=styles['Normal'], fontSize=8, textColor=colors.HexColor('#1F2937'), alignment=1, fontName='Helvetica')
    name_cell_style = ParagraphStyle('NameCellStyle', parent=styles['Normal'], fontSize=8.5, textColor=colors.HexColor('#1F2937'), alignment=0, fontName='Helvetica-Bold')

    try:
        logo = Image(ruta_logo(), width=45, height=45)
        logo.hAlign = 'CENTER'
        elements.append(logo)
        elements.append(Spacer(1, 4))
    except:
        pass

    elements.append(Paragraph("CENTRO EDUCATIVO ESPERANZA PARA GUATEMALA", title_style))
    elements.append(Paragraph(
        "Lote 65, calle principal asentamiento Ebenezer, Palín, Escuintla.<br/>"
        "Teléfonos: 3572-4900 / 5815-0743 / 4703-2344 | Correo: centroeducativohope4guatemala@gmail.com",
        subtitle_style
    ))
    elements.append(Paragraph(
        f"Consolidado del Bimestre {bimestre} - Grado: {escape(str(grado_nombre or ''))} | Ciclo Escolar {anio_actual}",
        subtitle_style
    ))
    materias_grado = obtener_materias_por_grado(grado_nombre)
    
    encabezados = [Paragraph("Estudiante", header_cell_style)]
    for m in materias_grado:
        encabezados.append(Paragraph(escape(str(m or '')), header_cell_style))
    encabezados.append(Paragraph(f"Prom. B{bimestre}", header_cell_style))
    
    data_tabla = [encabezados]
    
    for e in estudiantes:
        fila = [Paragraph(escape(str(e.nombre or '')), name_cell_style)]
        suma = 0
        conteo = 0
        for mat in materias_grado:
            nota = Nota.query.filter_by(estudiante_id=e.id, materia=mat, anio_escolar=anio_actual).first()
            valor_bim = getattr(nota, f'bimestre_{bimestre}', 0.0) if nota else 0.0
            texto_nota = f"{valor_bim:.1f}" if valor_bim > 0 else "-"
            fila.append(Paragraph(texto_nota, row_cell_style))
            if valor_bim > 0:
                suma += valor_bim
                conteo += 1
        prom_bimestre = (suma / conteo) if conteo > 0 else 0.0
        
        prom_cell_style = ParagraphStyle('PromStyle', parent=row_cell_style, fontName='Helvetica-Bold', textColor=colors.HexColor('#065F46'))
        fila.append(Paragraph(f"{prom_bimestre:.1f}", prom_cell_style))
        data_tabla.append(fila)
        
    num_materias = len(materias_grado)
    ancho_materia = (520 / num_materias) if num_materias > 0 else 520
    col_widths = [140] + [ancho_materia] * num_materias + [60]
    
    t = Table(data_tabla, colWidths=col_widths)
    t.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#065F46')),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CBD5E1')),
        ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#F8FAFC')),
        ('BACKGROUND', (-1, 1), (-1, -1), colors.HexColor('#E6FFFA')),
        ('TOPPADDING', (0, 0), (-1, -1), 6),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
    ]))
    
    elements.append(t)
    elements.append(Spacer(1, 30))
    
    firma_data = [
        ['___________________________________', '___________________________________'],
        ['Firma del Docente de Grado', 'Firma y Sello de Dirección']
    ]
    t_firmas = Table(firma_data, colWidths=[250, 250])
    t_firmas.setStyle(TableStyle([
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('TEXTCOLOR', (0, 0), (-1, -1), colors.HexColor('#4B5563')),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
    ]))
    elements.append(t_firmas)
    
    doc.build(elements)
    buffer.seek(0)
    filename = f"Consolidado_Bimestre_{bimestre}_{grado_nombre.replace(' ', '_')}.pdf"
    return send_file(buffer, as_attachment=True, download_name=filename, mimetype='application/pdf')
# -----------------------------------------------------------------------------
# PDF: PLANILLA CONSOLIDADA POR GRADO
# -----------------------------------------------------------------------------
@app.route('/grado/<string:grado_nombre>/planilla-pdf')
def descargar_planilla_grado_pdf(grado_nombre):
    anio_actual = obtener_anio_escolar_actual()
    if 'user_id' not in session:
        return redirect(url_for('login'))
        
    # El maestro solo puede descargar la planilla de su propio grado
    if session.get('rol') == 'maestro' and grado_nombre != session.get('grado_asignado'):
        return redirect(url_for('dashboard'))

    if grado_nombre not in GRADOS:
        flash('El grado seleccionado no es válido.', 'error')
        return redirect(request.referrer or url_for('gestionar_calificaciones'))

    estudiantes = Estudiante.query.filter_by(
        grado=grado_nombre, estado_academico='Activo'
    ).order_by(Estudiante.nombre).all()
    if not estudiantes:
        flash('No hay estudiantes activos en este grado.', 'error')
        return redirect(request.referrer or url_for('gestionar_calificaciones'))
        
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=landscape(letter), rightMargin=30, leftMargin=30, topMargin=30, bottomMargin=30)
    elements = []
    styles = getSampleStyleSheet()
    
    title_style = ParagraphStyle('TitleStyle', parent=styles['Heading1'], fontSize=16, textColor=colors.HexColor('#065F46'), alignment=1, spaceAfter=2)
    subtitle_style = ParagraphStyle('SubTitleStyle', parent=styles['Normal'], fontSize=10, textColor=colors.HexColor('#4B5563'), alignment=1, spaceAfter=4)
    
    header_cell_style = ParagraphStyle(
        'HeaderCellStyle', parent=styles['Normal'], fontSize=7.5, leading=9,
        textColor=colors.whitesmoke, alignment=1, fontName='Helvetica-Bold'
    )
    row_cell_style = ParagraphStyle(
        'RowCellStyle', parent=styles['Normal'], fontSize=8,
        textColor=colors.HexColor('#1F2937'), alignment=1, fontName='Helvetica'
    )
    name_cell_style = ParagraphStyle(
        'NameCellStyle', parent=styles['Normal'], fontSize=8.5,
        textColor=colors.HexColor('#1F2937'), alignment=0, fontName='Helvetica-Bold'
    )

    try:
        logo = Image(ruta_logo(), width=45, height=45)
        logo.hAlign = 'CENTER'
        elements.append(logo)
        elements.append(Spacer(1, 4))
    except:
        pass

    elements.append(Paragraph("CENTRO EDUCATIVO ESPERANZA PARA GUATEMALA", title_style))
    elements.append(Paragraph(
        "Lote 65, calle principal asentamiento Ebenezer, Palín, Escuintla.<br/>"
        "Teléfonos: 3572-4900 / 5815-0743 / 4703-2344 | Correo: centroeducativohope4guatemala@gmail.com",
        subtitle_style
    ))
    elements.append(Paragraph(
        f"Consolidado Oficial de Promedios - Grado: {escape(str(grado_nombre or ''))} - Ciclo Escolar {anio_actual}",
        subtitle_style
    ))
    
    materias_grado = obtener_materias_por_grado(grado_nombre)
    
    encabezados = [Paragraph("Estudiante", header_cell_style)]
    for m in materias_grado:
        encabezados.append(Paragraph(escape(str(m or '')), header_cell_style))
    encabezados.append(Paragraph("Prom. Gral.", header_cell_style))
    
    data_tabla = [encabezados]
    
    for e in estudiantes:
        fila = [Paragraph(escape(str(e.nombre or '')), name_cell_style)]
        suma = 0
        conteo = 0
        for mat in materias_grado:
            nota = Nota.query.filter_by(estudiante_id=e.id, materia=mat, anio_escolar=anio_actual).first()
            prom = nota.promedio_final if nota else 0.0
            texto_nota = f"{prom:.1f}" if prom > 0 else "-"
            fila.append(Paragraph(texto_nota, row_cell_style))
            if prom > 0:
                suma += prom
                conteo += 1
        prom_general = (suma / conteo) if conteo > 0 else 0.0
        
        prom_cell_style = ParagraphStyle('PromStyle', parent=row_cell_style, fontName='Helvetica-Bold', textColor=colors.HexColor('#065F46'))
        fila.append(Paragraph(f"{prom_general:.1f}", prom_cell_style))
        data_tabla.append(fila)
        
    num_materias = len(materias_grado)
    ancho_materia = (520 / num_materias) if num_materias > 0 else 520
    col_widths = [140] + [ancho_materia] * num_materias + [60]
    
    t = Table(data_tabla, colWidths=col_widths)
    t.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#065F46')),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CBD5E1')),
        ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#F8FAFC')),
        ('BACKGROUND', (-1, 1), (-1, -1), colors.HexColor('#E6FFFA')),
        ('TOPPADDING', (0, 0), (-1, -1), 6),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
    ]))
    
    elements.append(t)
    elements.append(Spacer(1, 30))
    
    firma_data = [
        ['___________________________________', '___________________________________'],
        ['Firma del Docente de Grado', 'Firma y Sello de Dirección']
    ]
    t_firmas = Table(firma_data, colWidths=[250, 250])
    t_firmas.setStyle(TableStyle([
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('TEXTCOLOR', (0, 0), (-1, -1), colors.HexColor('#4B5563')),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
    ]))
    elements.append(t_firmas)
    
    doc.build(elements)
    buffer.seek(0)
    filename = f"Consolidado_{grado_nombre.replace(' ', '_')}.pdf"
    return send_file(buffer, as_attachment=True, download_name=filename, mimetype='application/pdf')

@app.route('/estudiante/<int:estudiante_id>/boleta-bimestre-pdf')
def descargar_boleta_bimestre_pdf(estudiante_id):
    anio_actual = obtener_anio_escolar_actual()
    if 'user_id' not in session:
        return redirect(url_for('login'))
        
    estudiante = Estudiante.query.get_or_404(estudiante_id)
    bimestre = request.args.get('bimestre', 1, type=int)
    if bimestre not in (1, 2, 3, 4):
        flash('El bimestre seleccionado no es válido.', 'error')
        return redirect(request.referrer or url_for('listar_alumnos'))
    
    # Validar permisos si es maestro
    if session.get('rol') == 'maestro' and estudiante.grado != session.get('grado_asignado'):
        return redirect(url_for('dashboard'))

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer, pagesize=letter, rightMargin=35, leftMargin=35,
        topMargin=30, bottomMargin=35
    )
    elements = []
    
    # Encabezado estándar del colegio
    agregar_encabezado_pdf(elements, f'Boleta de Calificaciones — Bimestre {bimestre}', 55)
    _, _, cuerpo = estilos_pdf()

    nombre_esc = escape(str(estudiante.nombre or ''))
    grado_esc = escape(str(estudiante.grado or ''))
    
    elements.extend([
        Paragraph(f'<b>Estudiante:</b> {nombre_esc}', cuerpo),
        Paragraph(f'<b>Grado:</b> {grado_esc} | <b>Ciclo Escolar:</b> {anio_actual}', cuerpo),
        Spacer(1, 10),
    ])

    # Consultar las notas del año actual
    notas = Nota.query.filter_by(
        estudiante_id=estudiante.id,
        anio_escolar=anio_actual
    ).order_by(Nota.materia).all()

    if notas:
        data = [['Asignatura', f'Nota Bimestre {bimestre}', 'Estado']]
        for nota in notas:
            # Seleccionar la nota correspondiente al bimestre solicitado
            valor_bimestre = getattr(nota, f'bimestre_{bimestre}', 0.0) or 0.0
            texto_nota = f"{valor_bimestre:.1f}" if valor_bimestre > 0 else "-"
            estado_mat = 'Aprobado' if valor_bimestre >= 60 else ('Reprobado' if valor_bimestre > 0 else 'Sin registrar')
            
            data.append([
                Paragraph(escape(str(nota.materia or '')), cuerpo),
                texto_nota,
                estado_mat
            ])

        tabla = Table(data, colWidths=[280, 120, 140], repeatRows=1)
        tabla.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#065F46')),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('ALIGN', (0, 1), (0, -1), 'LEFT'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, -1), 8.5),
            ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CBD5E1')),
            ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#F8FAFC')),
            ('TOPPADDING', (0, 0), (-1, -1), 6),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
        ]))
        elements.append(tabla)
    else:
        elements.append(Paragraph('<i>No hay calificaciones registradas para este periodo.</i>', cuerpo))

    doc.build(elements)
    buffer.seek(0)
    
    filename = f"Boleta_Bimestre_{bimestre}_{estudiante.nombre.replace(' ', '_')}.pdf"
    return send_file(buffer, as_attachment=True, download_name=filename, mimetype='application/pdf')

@app.route('/admin/concluir-anio', methods=['POST'])
def concluir_anio():
    if not usuario_actual_es_admin():
        flash('Acceso no autorizado.', 'error')
        return redirect(url_for('login'))

    try:
        anio_a_cerrar = obtener_anio_escolar_actual()

        total_notas_ciclo = Nota.query.filter_by(anio_escolar=anio_a_cerrar).count()
        notas_abiertas = Nota.query.filter_by(anio_escolar=anio_a_cerrar, cerrado=False).count()

        if total_notas_ciclo == 0:
            flash(
                f'El ciclo escolar {anio_a_cerrar} no tiene calificaciones registradas. No se puede cerrar un ciclo vacío.',
                'error'
            )
            return redirect(url_for('dashboard'))

        if notas_abiertas == 0:
            flash(
                f'El ciclo escolar {anio_a_cerrar} ya fue cerrado anteriormente. No se puede ejecutar el cierre nuevamente.',
                'error'
            )
            return redirect(url_for('dashboard'))

        # 1. Marcar todas las notas del ciclo actual como cerradas
        Nota.query.filter_by(anio_escolar=anio_a_cerrar).update({Nota.cerrado: True})

        # 2. Incrementar el año escolar oficial del sistema en la BD
        nuevo_anio = anio_a_cerrar + 1
        config = ConfiguracionSistema.query.first()
        if config:
            config.anio_escolar_actual = nuevo_anio
        else:
            db.session.add(ConfiguracionSistema(anio_escolar_actual=nuevo_anio))

        db.session.commit()
        flash(
            f'¡Ciclo Escolar {anio_a_cerrar} concluido con éxito! Apertura al ciclo escolar {nuevo_anio}. Ahora puedes ejecutar la promoción masiva.',
            'success'
        )
    except Exception as error:
        db.session.rollback()
        flash(f'No se pudo concluir el año escolar: {error}', 'error')

    return redirect(url_for('dashboard'))
@app.route('/admin/listar-anio', methods=['GET'])
def listar_anio():
    if not usuario_actual_es_admin():
        return redirect(url_for('login'))
    return redirect(url_for('dashboard'))

# -----------------------------------------------------------------------------
# HISTORIAL ACADÉMICO (VISTA OFICIAL DE ANTES / HISTORIAL)
# -----------------------------------------------------------------------------
@app.route('/admin/historial-academico', methods=['GET'])
def historial_academico():
    anio_actual = obtener_anio_escolar_actual()
    if 'user_id' not in session or session.get('rol') not in ['admin', 'secretaria']:
        flash('No tienes permisos para acceder a esta sección.', 'error')
        return redirect(url_for('login'))

    anio_activo = anio_actual
    anio_seleccionado = request.args.get('anio', type=int) or anio_activo
    grado_seleccionado = (request.args.get('grado') or '').strip()
    busqueda_actual = (request.args.get('busqueda') or '').strip()

    anios_disponibles = [fila[0] for fila in db.session.query(
        Nota.anio_escolar
    ).distinct().order_by(Nota.anio_escolar.desc()).all()]

    if anio_activo not in anios_disponibles:
        anios_disponibles.insert(0, anio_activo)

    grados_disponibles = list(GRADOS)

    consulta = (
        Estudiante.query
        .join(Nota, Nota.estudiante_id == Estudiante.id)
        .filter(Nota.anio_escolar == anio_seleccionado)
    )

    if grado_seleccionado and grado_seleccionado != 'todos':
        consulta = consulta.filter(Nota.grado == grado_seleccionado)

    if busqueda_actual:
        consulta = consulta.filter(Estudiante.nombre.ilike(f'%{busqueda_actual}%'))

    estudiantes_historicos = consulta.distinct().order_by(Estudiante.nombre.asc()).all()

    grados_por_alumno = {}
    if estudiantes_historicos:
        ids_estudiantes = [e.id for e in estudiantes_historicos]
        notas_ciclo = Nota.query.filter(
            Nota.anio_escolar == anio_seleccionado,
            Nota.estudiante_id.in_(ids_estudiantes)
        ).order_by(Nota.id.asc()).all()

        for n in notas_ciclo:
            if n.estudiante_id not in grados_por_alumno and n.grado:
                grados_por_alumno[n.estudiante_id] = n.grado

    return render_template(
        'admin_historial.html',
        estudiantes=estudiantes_historicos,
        grados_por_alumno=grados_por_alumno,
        anios=anios_disponibles,
        anio_actual=anio_seleccionado,
        anio_activo=anio_activo,
        grado_actual=grado_seleccionado,
        busqueda_actual=busqueda_actual,
        grados=grados_disponibles
    )

if __name__ == '__main__':
    app.run(debug=debug_activo)