# -*- coding: utf-8 -*-
"""
Plataforma pastoral — Iglesia Bautista Bethel Echegaray
Personas, asistencia, actividades pastorales por copastor,
importación de Excel, reportes con gráficas y roles.
"""
import io
import os
from datetime import date, datetime, timedelta
from functools import wraps

from flask import (Flask, render_template, request, redirect, url_for,
                   flash, send_file, abort)
from flask_sqlalchemy import SQLAlchemy
from flask_login import (LoginManager, UserMixin, login_user, logout_user,
                         login_required, current_user)
from werkzeug.security import generate_password_hash, check_password_hash
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, Reference

# ────────────────────────── Configuración ──────────────────────────
app = Flask(__name__)
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "cambia-esta-clave-en-produccion")

_db_url = os.environ.get("DATABASE_URL", "sqlite:///bethel.db")
if _db_url.startswith("postgres://"):
    _db_url = _db_url.replace("postgres://", "postgresql://", 1)
app.config["SQLALCHEMY_DATABASE_URI"] = _db_url
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
app.config["MAX_CONTENT_LENGTH"] = 10 * 1024 * 1024

db = SQLAlchemy(app)
login_manager = LoginManager(app)
login_manager.login_view = "login"
login_manager.login_message = "Inicia sesión para continuar."

ESTADOS = ["Miembro", "Asistente", "Visitante"]
TIPOS_SERVICIO = ["Culto dominical", "Estudio bíblico", "Reunión de oración",
                  "Célula", "Evento especial"]
ROLES = {"admin": "Administrador", "pastor": "Pastor principal", "copastor": "Copastor"}
CATEGORIAS_ACTIVIDAD = ["Visitas", "Llamadas y seguimiento", "Discipulado",
                        "Enseñanza / Predicación", "Consejería", "Evangelismo",
                        "Oración", "Alabanza y música", "Administración", "Otro"]
MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio",
         "agosto", "septiembre", "octubre", "noviembre", "diciembre"]

# ────────────────────────── Modelos ──────────────────────────
class Usuario(UserMixin, db.Model):
    id = db.Column(db.Integer, primary_key=True)
    nombre = db.Column(db.String(120), nullable=False)
    usuario = db.Column(db.String(60), unique=True, nullable=False)
    password_hash = db.Column(db.String(256), nullable=False)
    rol = db.Column(db.String(20), default="copastor")  # admin | pastor | copastor
    actividades = db.relationship("Actividad", backref="autor",
                                  cascade="all, delete-orphan")

    def set_password(self, p):
        self.password_hash = generate_password_hash(p)

    def check_password(self, p):
        return check_password_hash(self.password_hash, p)

    @property
    def es_admin(self):
        return self.rol == "admin"

    @property
    def supervisa(self):
        """Admin y pastor principal ven el panorama completo."""
        return self.rol in ("admin", "pastor")

    @property
    def rol_nombre(self):
        return ROLES.get(self.rol, "Copastor")


class Persona(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    nombre = db.Column(db.String(150), nullable=False)
    telefono = db.Column(db.String(30))
    email = db.Column(db.String(120))
    estado = db.Column(db.String(20), default="Miembro")
    ministerio = db.Column(db.String(80))
    fecha_nacimiento = db.Column(db.Date)
    fecha_registro = db.Column(db.Date, default=date.today)
    notas = db.Column(db.Text)
    asistencias = db.relationship("Asistencia", backref="persona",
                                  cascade="all, delete-orphan")


class Servicio(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    fecha = db.Column(db.Date, nullable=False, default=date.today)
    tipo = db.Column(db.String(60), default="Culto dominical")
    notas = db.Column(db.String(200))
    asistencias = db.relationship("Asistencia", backref="servicio",
                                  cascade="all, delete-orphan")

    @property
    def total(self):
        return len(self.asistencias)


class Asistencia(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    servicio_id = db.Column(db.Integer, db.ForeignKey("servicio.id"), nullable=False)
    persona_id = db.Column(db.Integer, db.ForeignKey("persona.id"), nullable=False)
    __table_args__ = (db.UniqueConstraint("servicio_id", "persona_id"),)


actividad_personas = db.Table(
    "actividad_personas",
    db.Column("actividad_id", db.Integer, db.ForeignKey("actividad.id"), primary_key=True),
    db.Column("persona_id", db.Integer, db.ForeignKey("persona.id"), primary_key=True))


class Actividad(db.Model):
    """Reporte diario de actividad pastoral de cada copastor/pastor."""
    id = db.Column(db.Integer, primary_key=True)
    usuario_id = db.Column(db.Integer, db.ForeignKey("usuario.id"), nullable=False)
    fecha = db.Column(db.Date, nullable=False, default=date.today)
    categoria = db.Column(db.String(40), nullable=False)
    descripcion = db.Column(db.Text, nullable=False)
    personas_alcanzadas = db.Column(db.Integer, default=0)
    nombres_externos = db.Column(db.Text)  # personas atendidas que no están en la base
    personas = db.relationship("Persona", secondary=actividad_personas,
                               backref="atenciones")

    @property
    def lista_externos(self):
        if not self.nombres_externos:
            return []
        return [n.strip() for n in self.nombres_externos.split(",") if n.strip()]


@login_manager.user_loader
def cargar_usuario(uid):
    return db.session.get(Usuario, int(uid))


def init_db():
    db.create_all()
    # Migración ligera: columnas nuevas sobre tablas ya existentes
    try:
        insp = db.inspect(db.engine)
        if "actividad" in insp.get_table_names():
            cols = [c["name"] for c in insp.get_columns("actividad")]
            if "nombres_externos" not in cols:
                db.session.execute(db.text(
                    "ALTER TABLE actividad ADD COLUMN nombres_externos TEXT"))
                db.session.commit()
    except Exception:
        db.session.rollback()
    # Migración: rol antiguo "lider" pasa a "copastor"
    Usuario.query.filter_by(rol="lider").update({"rol": "copastor"})
    db.session.commit()
    if not Usuario.query.first():
        admin = Usuario(nombre="Administrador", usuario="admin", rol="admin")
        admin.set_password(os.environ.get("ADMIN_PASSWORD", "bethel2026"))
        db.session.add(admin)
        db.session.commit()


with app.app_context():
    init_db()

# ────────────────────────── Utilidades ──────────────────────────
def requiere(*roles):
    """Restringe una ruta a ciertos roles."""
    def decorador(f):
        @wraps(f)
        def envoltura(*a, **kw):
            if current_user.rol not in roles:
                abort(403)
            return f(*a, **kw)
        return envoltura
    return decorador


def _parse_fecha(valor):
    if valor is None or valor == "":
        return None
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    texto = str(valor).strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y"):
        try:
            return datetime.strptime(texto, fmt).date()
        except ValueError:
            continue
    return None


def _norm(texto):
    t = str(texto or "").strip().lower()
    for a, b in (("á", "a"), ("é", "e"), ("í", "i"), ("ó", "o"), ("ú", "u"), ("ñ", "n")):
        t = t.replace(a, b)
    return t


def _hoja_estilizada(ws, encabezados):
    azul = PatternFill("solid", fgColor="21386B")
    for col, titulo in enumerate(encabezados, 1):
        c = ws.cell(row=1, column=col, value=titulo)
        c.font = Font(color="FFFFFF", bold=True, size=11)
        c.fill = azul
        c.alignment = Alignment(vertical="center")
        ws.column_dimensions[c.column_letter].width = max(16, len(titulo) + 4)
    ws.freeze_panes = "A2"


def _enviar_xlsx(wb, nombre):
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name=nombre,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def _rango_mes(mes_txt):
    try:
        anio, mes = map(int, mes_txt.split("-"))
        inicio = date(anio, mes, 1)
    except Exception:
        inicio = date.today().replace(day=1)
        anio, mes = inicio.year, inicio.month
    fin = (inicio.replace(year=anio + 1, month=1) if mes == 12
           else inicio.replace(month=mes + 1)) - timedelta(days=1)
    return inicio, fin


def _usuario_objetivo():
    """Para estadísticas/reportes de actividades: el copastor solo se ve a sí mismo;
    pastor y admin pueden elegir a cualquiera."""
    if current_user.supervisa:
        uid = request.args.get("usuario_id", type=int)
        if uid:
            return db.session.get(Usuario, uid) or abort(404)
        return None  # None = todos
    return current_user

# ────────────────────────── Autenticación ──────────────────────────
@app.route("/login", methods=["GET", "POST"])
def login():
    if current_user.is_authenticated:
        return redirect(url_for("dashboard"))
    if request.method == "POST":
        u = Usuario.query.filter_by(usuario=request.form.get("usuario", "").strip().lower()).first()
        if u and u.check_password(request.form.get("password", "")):
            login_user(u)
            return redirect(url_for("dashboard"))
        flash("Usuario o contraseña incorrectos.", "error")
    return render_template("login.html")


@app.route("/logout")
@login_required
def logout():
    logout_user()
    return redirect(url_for("login"))


@app.route("/cambiar-password", methods=["GET", "POST"])
@login_required
def cambiar_password():
    if request.method == "POST":
        if not current_user.check_password(request.form.get("actual", "")):
            flash("La contraseña actual no es correcta.", "error")
        elif len(request.form.get("nueva", "")) < 8:
            flash("La nueva contraseña debe tener al menos 8 caracteres.", "error")
        else:
            current_user.set_password(request.form["nueva"])
            db.session.commit()
            flash("Contraseña actualizada.", "ok")
            return redirect(url_for("dashboard"))
    return render_template("cambiar_password.html")

# ────────────────────────── Panel principal ──────────────────────────
@app.route("/")
@login_required
def dashboard():
    hoy = date.today()
    if not current_user.supervisa:
        # Panel del copastor: solo su propia semana y mes
        lunes = hoy - timedelta(days=hoy.weekday())
        inicio_mes = hoy.replace(day=1)
        mias_semana = (Actividad.query.filter_by(usuario_id=current_user.id)
                       .filter(Actividad.fecha >= lunes).all())
        mias_mes = (Actividad.query.filter_by(usuario_id=current_user.id)
                    .filter(Actividad.fecha >= inicio_mes).all())
        por_cat = {}
        for a in mias_mes:
            por_cat[a.categoria] = por_cat.get(a.categoria, 0) + 1
        recientes = (Actividad.query.filter_by(usuario_id=current_user.id)
                     .order_by(Actividad.fecha.desc(), Actividad.id.desc())
                     .limit(6).all())
        return render_template("dashboard_copastor.html", hoy=hoy,
                               n_semana=len(mias_semana), n_mes=len(mias_mes),
                               alcanzadas_mes=sum(a.personas_alcanzadas or 0 for a in mias_mes),
                               por_cat=sorted(por_cat.items(), key=lambda x: -x[1]),
                               max_cat=max(por_cat.values(), default=0),
                               recientes=recientes)

    hace30 = hoy - timedelta(days=30)
    total_miembros = Persona.query.filter(Persona.estado != "Visitante").count()
    visitantes_recientes = (Persona.query.filter_by(estado="Visitante")
                            .filter(Persona.fecha_registro >= hace30)
                            .order_by(Persona.fecha_registro.desc()).all())
    ultimos_servicios = (Servicio.query.order_by(Servicio.fecha.desc())
                         .limit(8).all())[::-1]
    max_asistencia = max([s.total for s in ultimos_servicios], default=0)
    cumple_mes = sorted([p for p in Persona.query.filter(Persona.fecha_nacimiento.isnot(None)).all()
                         if p.fecha_nacimiento.month == hoy.month],
                        key=lambda p: p.fecha_nacimiento.day)
    inicio_mes = hoy.replace(day=1)
    actividad_equipo = (db.session.query(Usuario, db.func.count(Actividad.id))
                        .outerjoin(Actividad, db.and_(Actividad.usuario_id == Usuario.id,
                                                      Actividad.fecha >= inicio_mes))
                        .group_by(Usuario.id).order_by(Usuario.nombre).all())
    return render_template("dashboard.html", total_miembros=total_miembros,
                           visitantes=visitantes_recientes,
                           servicios=ultimos_servicios,
                           max_asistencia=max_asistencia,
                           cumple_mes=cumple_mes, hoy=hoy,
                           actividad_equipo=actividad_equipo)

# ────────────────────────── Personas (admin y pastor) ──────────────────────────
@app.route("/personas")
@login_required
@requiere("admin", "pastor")
def personas():
    q = request.args.get("q", "").strip()
    estado = request.args.get("estado", "")
    consulta = Persona.query
    if q:
        consulta = consulta.filter(Persona.nombre.ilike(f"%{q}%"))
    if estado in ESTADOS:
        consulta = consulta.filter_by(estado=estado)
    lista = consulta.order_by(Persona.nombre).all()
    return render_template("personas.html", personas=lista, q=q,
                           estado=estado, estados=ESTADOS)


@app.route("/personas/nueva", methods=["GET", "POST"])
@app.route("/personas/<int:pid>/editar", methods=["GET", "POST"])
@login_required
@requiere("admin", "pastor")
def persona_form(pid=None):
    p = db.session.get(Persona, pid) if pid else None
    if pid and not p:
        abort(404)
    if request.method == "POST":
        nombre = request.form.get("nombre", "").strip()
        if not nombre:
            flash("El nombre es obligatorio.", "error")
        else:
            if not p:
                p = Persona()
                db.session.add(p)
            p.nombre = nombre
            p.telefono = request.form.get("telefono", "").strip()
            p.email = request.form.get("email", "").strip()
            p.estado = request.form.get("estado", "Miembro")
            p.ministerio = request.form.get("ministerio", "").strip()
            p.fecha_nacimiento = _parse_fecha(request.form.get("fecha_nacimiento"))
            p.notas = request.form.get("notas", "").strip()
            db.session.commit()
            flash("Guardado.", "ok")
            return redirect(url_for("personas"))
    return render_template("persona_form.html", p=p, estados=ESTADOS)


@app.route("/personas/<int:pid>/eliminar", methods=["POST"])
@login_required
@requiere("admin", "pastor")
def persona_eliminar(pid):
    p = db.session.get(Persona, pid) or abort(404)
    db.session.delete(p)
    db.session.commit()
    flash("Persona eliminada.", "ok")
    return redirect(url_for("personas"))

# ────────────────────────── Importar Excel ──────────────────────────
COLUMNAS_PLANTILLA = ["Nombre", "Teléfono", "Email", "Estado",
                      "Ministerio", "Fecha de nacimiento (DD/MM/AAAA)", "Notas"]


@app.route("/importar", methods=["GET", "POST"])
@login_required
@requiere("admin", "pastor")
def importar():
    resultado = None
    if request.method == "POST":
        archivo = request.files.get("archivo")
        if not archivo or not archivo.filename.lower().endswith((".xlsx", ".xlsm")):
            flash("Sube un archivo de Excel (.xlsx).", "error")
            return redirect(url_for("importar"))
        try:
            wb = load_workbook(archivo, data_only=True)
            ws = wb.active
        except Exception:
            flash("No pude leer el archivo. Verifica que sea un Excel válido.", "error")
            return redirect(url_for("importar"))

        filas = list(ws.iter_rows(values_only=True))
        if not filas:
            flash("El archivo está vacío.", "error")
            return redirect(url_for("importar"))

        encabezados = [_norm(c) for c in filas[0]]

        def col(*nombres):
            for n in nombres:
                if n in encabezados:
                    return encabezados.index(n)
            return None

        i_nombre = col("nombre", "nombre completo")
        if i_nombre is None:
            flash('El archivo necesita una columna llamada "Nombre".', "error")
            return redirect(url_for("importar"))
        i_tel = col("telefono", "tel", "celular", "whatsapp")
        i_mail = col("email", "correo", "correo electronico")
        i_estado = col("estado", "tipo")
        i_min = col("ministerio", "grupo")
        i_nac = col("fecha de nacimiento (dd/mm/aaaa)", "fecha de nacimiento",
                    "nacimiento", "cumpleanos")
        i_notas = col("notas", "observaciones")

        creados, actualizados, errores = 0, 0, []
        for n_fila, fila in enumerate(filas[1:], start=2):
            nombre = str(fila[i_nombre] or "").strip() if i_nombre < len(fila) else ""
            if not nombre:
                continue

            def val(i):
                return str(fila[i]).strip() if i is not None and i < len(fila) and fila[i] is not None else ""

            telefono = val(i_tel)
            p = None
            if telefono:
                p = Persona.query.filter_by(telefono=telefono).first()
            if not p:
                p = Persona.query.filter(db.func.lower(Persona.nombre) == nombre.lower()).first()

            es_nuevo = p is None
            if es_nuevo:
                p = Persona(nombre=nombre)
                db.session.add(p)
            else:
                p.nombre = nombre

            if telefono:
                p.telefono = telefono
            if val(i_mail):
                p.email = val(i_mail)
            estado = val(i_estado).capitalize()
            if estado in ESTADOS:
                p.estado = estado
            elif estado:
                errores.append(f'Fila {n_fila}: estado "{estado}" no válido; se dejó el anterior.')
            if val(i_min):
                p.ministerio = val(i_min)
            if i_nac is not None and i_nac < len(fila) and fila[i_nac] not in (None, ""):
                f = _parse_fecha(fila[i_nac])
                if f:
                    p.fecha_nacimiento = f
                else:
                    errores.append(f"Fila {n_fila}: fecha de nacimiento no válida (usa DD/MM/AAAA).")
            if val(i_notas):
                p.notas = val(i_notas)

            creados += es_nuevo
            actualizados += not es_nuevo

        db.session.commit()
        resultado = {"creados": creados, "actualizados": actualizados, "errores": errores}
    return render_template("importar.html", resultado=resultado)


@app.route("/importar/plantilla")
@login_required
@requiere("admin", "pastor")
def plantilla():
    wb = Workbook()
    ws = wb.active
    ws.title = "Personas"
    _hoja_estilizada(ws, COLUMNAS_PLANTILLA)
    ws.append(["Juan Pérez García", "5512345678", "juan@correo.com",
               "Miembro", "Varones", "15/03/1985", "Ejemplo — borra esta fila"])
    return _enviar_xlsx(wb, "plantilla_personas_bethel.xlsx")

# ────────────────────────── Asistencia (todos los roles) ──────────────────────────
@app.route("/asistencia", methods=["GET", "POST"])
@login_required
def asistencia():
    if request.method == "POST":
        s = Servicio(fecha=_parse_fecha(request.form.get("fecha")) or date.today(),
                     tipo=request.form.get("tipo", "Culto dominical"),
                     notas=request.form.get("notas", "").strip())
        db.session.add(s)
        db.session.commit()
        return redirect(url_for("asistencia_tomar", sid=s.id))
    servicios = Servicio.query.order_by(Servicio.fecha.desc()).limit(30).all()
    return render_template("asistencia.html", servicios=servicios,
                           tipos=TIPOS_SERVICIO, hoy=date.today())


@app.route("/asistencia/<int:sid>", methods=["GET", "POST"])
@login_required
def asistencia_tomar(sid):
    s = db.session.get(Servicio, sid) or abort(404)
    if request.method == "POST":
        ids = set(map(int, request.form.getlist("presente")))
        Asistencia.query.filter_by(servicio_id=s.id).delete()
        for pid in ids:
            db.session.add(Asistencia(servicio_id=s.id, persona_id=pid))
        db.session.commit()
        flash(f"Asistencia guardada: {len(ids)} presentes.", "ok")
        return redirect(url_for("asistencia"))
    todas = Persona.query.order_by(Persona.nombre).all()
    presentes = {a.persona_id for a in s.asistencias}
    return render_template("asistencia_tomar.html", s=s, personas=todas,
                           presentes=presentes)


@app.route("/asistencia/<int:sid>/eliminar", methods=["POST"])
@login_required
@requiere("admin", "pastor")
def asistencia_eliminar(sid):
    s = db.session.get(Servicio, sid) or abort(404)
    db.session.delete(s)
    db.session.commit()
    flash("Servicio eliminado.", "ok")
    return redirect(url_for("asistencia"))

# ────────────────────────── Actividades pastorales ──────────────────────────
@app.route("/actividades")
@login_required
def actividades():
    mes_txt = request.args.get("mes") or date.today().strftime("%Y-%m")
    inicio, fin = _rango_mes(mes_txt)
    objetivo = _usuario_objetivo()
    consulta = Actividad.query.filter(Actividad.fecha >= inicio, Actividad.fecha <= fin)
    if objetivo:
        consulta = consulta.filter_by(usuario_id=objetivo.id)
    lista = consulta.order_by(Actividad.fecha.desc(), Actividad.id.desc()).all()
    equipo = Usuario.query.order_by(Usuario.nombre).all() if current_user.supervisa else []
    return render_template("actividades.html", actividades=lista, mes=mes_txt,
                           objetivo=objetivo, equipo=equipo,
                           categorias=CATEGORIAS_ACTIVIDAD)


@app.route("/actividades/nueva", methods=["GET", "POST"])
@app.route("/actividades/<int:aid>/editar", methods=["GET", "POST"])
@login_required
def actividad_form(aid=None):
    a = db.session.get(Actividad, aid) if aid else None
    if aid and not a:
        abort(404)
    if a and a.usuario_id != current_user.id and not current_user.supervisa:
        abort(403)
    if request.method == "POST":
        descripcion = request.form.get("descripcion", "").strip()
        if not descripcion:
            flash("Describe la actividad realizada.", "error")
        else:
            if not a:
                a = Actividad(usuario_id=current_user.id)
                db.session.add(a)
            a.fecha = _parse_fecha(request.form.get("fecha")) or date.today()
            cat = request.form.get("categoria", "Otro")
            a.categoria = cat if cat in CATEGORIAS_ACTIVIDAD else "Otro"
            a.descripcion = descripcion
            ids = request.form.getlist("personas", type=int)
            a.personas = (Persona.query.filter(Persona.id.in_(ids)).all()
                          if ids else [])
            a.nombres_externos = request.form.get("nombres_externos", "").strip()
            manual = request.form.get("personas_alcanzadas", type=int) or 0
            a.personas_alcanzadas = max(manual,
                                        len(a.personas) + len(a.lista_externos))
            db.session.commit()
            flash("Actividad registrada.", "ok")
            return redirect(url_for("actividades"))
    todas_personas = Persona.query.order_by(Persona.nombre).all()
    return render_template("actividad_form.html", a=a,
                           categorias=CATEGORIAS_ACTIVIDAD, hoy=date.today(),
                           todas_personas=todas_personas)


@app.route("/actividades/<int:aid>/eliminar", methods=["POST"])
@login_required
def actividad_eliminar(aid):
    a = db.session.get(Actividad, aid) or abort(404)
    if a.usuario_id != current_user.id and not current_user.supervisa:
        abort(403)
    db.session.delete(a)
    db.session.commit()
    flash("Actividad eliminada.", "ok")
    return redirect(url_for("actividades"))


@app.route("/estadisticas")
@login_required
def estadisticas():
    mes_txt = request.args.get("mes") or date.today().strftime("%Y-%m")
    inicio, fin = _rango_mes(mes_txt)
    objetivo = _usuario_objetivo()
    consulta = Actividad.query.filter(Actividad.fecha >= inicio, Actividad.fecha <= fin)
    if objetivo:
        consulta = consulta.filter_by(usuario_id=objetivo.id)
    acts = consulta.all()

    por_cat = {}
    for a in acts:
        por_cat[a.categoria] = por_cat.get(a.categoria, 0) + 1
    por_cat = sorted(por_cat.items(), key=lambda x: -x[1])

    por_semana = {}
    for a in acts:
        lunes = a.fecha - timedelta(days=a.fecha.weekday())
        por_semana[lunes] = por_semana.get(lunes, 0) + 1
    por_semana = sorted(por_semana.items())

    por_usuario = []
    if current_user.supervisa and not objetivo:
        conteo = {}
        for a in acts:
            conteo.setdefault(a.autor, [0, 0])
            conteo[a.autor][0] += 1
            conteo[a.autor][1] += a.personas_alcanzadas or 0
        por_usuario = sorted(conteo.items(), key=lambda x: -x[1][0])

    equipo = Usuario.query.order_by(Usuario.nombre).all() if current_user.supervisa else []
    return render_template("estadisticas.html", mes=mes_txt, objetivo=objetivo,
                           equipo=equipo, total=len(acts),
                           alcanzadas=sum(a.personas_alcanzadas or 0 for a in acts),
                           dias_activos=len({a.fecha for a in acts}),
                           por_cat=por_cat, max_cat=max([n for _, n in por_cat], default=0),
                           por_semana=por_semana,
                           max_semana=max([n for _, n in por_semana], default=0),
                           por_usuario=por_usuario)

# ────────────────────────── Reportes ──────────────────────────
@app.route("/reportes")
@login_required
def reportes():
    equipo = Usuario.query.order_by(Usuario.nombre).all() if current_user.supervisa else []
    return render_template("reportes.html", hoy=date.today(), equipo=equipo)


@app.route("/reportes/personas.xlsx")
@login_required
@requiere("admin", "pastor")
def reporte_personas():
    wb = Workbook()
    ws = wb.active
    ws.title = "Personas"
    _hoja_estilizada(ws, ["Nombre", "Teléfono", "Email", "Estado", "Ministerio",
                          "Fecha de nacimiento", "Fecha de registro", "Notas"])
    for p in Persona.query.order_by(Persona.nombre).all():
        ws.append([p.nombre, p.telefono, p.email, p.estado, p.ministerio,
                   p.fecha_nacimiento.strftime("%d/%m/%Y") if p.fecha_nacimiento else "",
                   p.fecha_registro.strftime("%d/%m/%Y") if p.fecha_registro else "",
                   p.notas])
    return _enviar_xlsx(wb, f"personas_bethel_{date.today():%Y%m%d}.xlsx")


@app.route("/reportes/visitantes.xlsx")
@login_required
@requiere("admin", "pastor")
def reporte_visitantes():
    wb = Workbook()
    ws = wb.active
    ws.title = "Visitantes"
    _hoja_estilizada(ws, ["Nombre", "Teléfono", "Email", "Llegó el", "Notas"])
    for p in (Persona.query.filter_by(estado="Visitante")
              .order_by(Persona.fecha_registro.desc()).all()):
        ws.append([p.nombre, p.telefono, p.email,
                   p.fecha_registro.strftime("%d/%m/%Y") if p.fecha_registro else "",
                   p.notas])
    return _enviar_xlsx(wb, f"visitantes_bethel_{date.today():%Y%m%d}.xlsx")


@app.route("/reportes/asistencia.xlsx")
@login_required
@requiere("admin", "pastor")
def reporte_asistencia():
    desde = _parse_fecha(request.args.get("desde")) or (date.today() - timedelta(days=90))
    hasta = _parse_fecha(request.args.get("hasta")) or date.today()
    servicios = (Servicio.query.filter(Servicio.fecha >= desde, Servicio.fecha <= hasta)
                 .order_by(Servicio.fecha).all())
    wb = Workbook()
    ws = wb.active
    ws.title = "Resumen"
    _hoja_estilizada(ws, ["Fecha", "Servicio", "Asistentes", "Notas"])
    for s in servicios:
        ws.append([s.fecha.strftime("%d/%m/%Y"), s.tipo, s.total, s.notas])
    if servicios:
        # Gráfica de barras nativa de Excel
        grafica = BarChart()
        grafica.title = "Asistencia por servicio"
        grafica.style = 10
        grafica.y_axis.title = "Personas"
        datos = Reference(ws, min_col=3, min_row=1, max_row=1 + len(servicios))
        cats = Reference(ws, min_col=1, min_row=2, max_row=1 + len(servicios))
        grafica.add_data(datos, titles_from_data=True)
        grafica.set_categories(cats)
        grafica.height, grafica.width = 9, 20
        ws.add_chart(grafica, f"F2")
        fila_prom = len(servicios) + 3
        ws.cell(row=fila_prom, column=2, value="Promedio").font = Font(bold=True)
        ws.cell(row=fila_prom, column=3,
                value=round(sum(s.total for s in servicios) / len(servicios), 1)).font = Font(bold=True)

    ws2 = wb.create_sheet("Detalle")
    _hoja_estilizada(ws2, ["Fecha", "Servicio", "Nombre", "Estado"])
    for s in servicios:
        for a in sorted(s.asistencias, key=lambda x: x.persona.nombre):
            ws2.append([s.fecha.strftime("%d/%m/%Y"), s.tipo,
                        a.persona.nombre, a.persona.estado])
    return _enviar_xlsx(wb, f"asistencia_bethel_{desde:%Y%m%d}_{hasta:%Y%m%d}.xlsx")


@app.route("/reportes/actividades.xlsx")
@login_required
def reporte_actividades_xlsx():
    mes_txt = request.args.get("mes") or date.today().strftime("%Y-%m")
    inicio, fin = _rango_mes(mes_txt)
    objetivo = _usuario_objetivo()
    consulta = Actividad.query.filter(Actividad.fecha >= inicio, Actividad.fecha <= fin)
    if objetivo:
        consulta = consulta.filter_by(usuario_id=objetivo.id)
    acts = consulta.order_by(Actividad.fecha).all()

    wb = Workbook()
    ws = wb.active
    ws.title = "Actividades"
    _hoja_estilizada(ws, ["Fecha", "Pastor/Copastor", "Categoría",
                          "Descripción", "Personas alcanzadas"])
    ws.column_dimensions["D"].width = 60
    for a in acts:
        ws.append([a.fecha.strftime("%d/%m/%Y"), a.autor.nombre, a.categoria,
                   a.descripcion, a.personas_alcanzadas or 0])

    # Hoja de resumen por categoría con gráfica
    ws2 = wb.create_sheet("Resumen")
    _hoja_estilizada(ws2, ["Categoría", "Actividades"])
    por_cat = {}
    for a in acts:
        por_cat[a.categoria] = por_cat.get(a.categoria, 0) + 1
    for cat, n in sorted(por_cat.items(), key=lambda x: -x[1]):
        ws2.append([cat, n])
    if por_cat:
        g = BarChart()
        g.type = "bar"
        g.title = "Actividades por categoría"
        g.style = 10
        datos = Reference(ws2, min_col=2, min_row=1, max_row=1 + len(por_cat))
        cats = Reference(ws2, min_col=1, min_row=2, max_row=1 + len(por_cat))
        g.add_data(datos, titles_from_data=True)
        g.set_categories(cats)
        g.height, g.width = 9, 18
        ws2.add_chart(g, "D2")

    quien = objetivo.usuario if objetivo else "equipo"
    return _enviar_xlsx(wb, f"actividades_{quien}_{mes_txt}.xlsx")


# ────────────────────────── PDFs con gráficas y membrete ──────────────────────────
def _estilos_pdf():
    from reportlab.lib.colors import HexColor
    from reportlab.lib.styles import ParagraphStyle
    AZUL = HexColor("#21386B")
    return {
        "AZUL": AZUL, "CIELO": HexColor("#7EAFE0"), "MEDIO": HexColor("#41699C"),
        "GRIS": HexColor("#4A5568"), "SUAVE": HexColor("#EFF5FC"),
        "BORDE": HexColor("#C9D6E8"),
        "t": ParagraphStyle("t", fontName="Helvetica-Bold", fontSize=19,
                            textColor=AZUL, spaceAfter=2),
        "s": ParagraphStyle("s", fontName="Helvetica", fontSize=10,
                            textColor=HexColor("#4A5568"), spaceAfter=12),
        "h": ParagraphStyle("h", fontName="Helvetica-Bold", fontSize=12.5,
                            textColor=AZUL, spaceBefore=16, spaceAfter=6),
        "c": ParagraphStyle("c", fontName="Helvetica", fontSize=9.5, leading=13.5,
                            textColor=HexColor("#1E2735")),
    }


def _membrete_pdf(titulo_doc):
    """Banda azul marino con el logo y pie de página en cada hoja."""
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.units import mm
    from reportlab.lib.colors import HexColor

    logo = os.path.join(app.root_path, "static", "logo_blanco.png")

    def dibujar(canvas, doc):
        W, H = letter
        canvas.saveState()
        canvas.setFillColor(HexColor("#21386B"))
        canvas.rect(0, H - 22 * mm, W, 22 * mm, fill=1, stroke=0)
        canvas.setFillColor(HexColor("#7EAFE0"))
        canvas.rect(0, H - 23.4 * mm, W, 1.4 * mm, fill=1, stroke=0)
        try:
            canvas.drawImage(logo, 14 * mm, H - 20.2 * mm, width=26 * mm,
                             height=18.5 * mm, preserveAspectRatio=True,
                             mask="auto", anchor="w")
        except Exception:
            pass
        canvas.setFont("Helvetica-Bold", 13)
        canvas.setFillColorRGB(1, 1, 1)
        canvas.drawRightString(W - 14 * mm, H - 12 * mm, titulo_doc)
        canvas.setFont("Helvetica", 8.5)
        canvas.setFillColor(HexColor("#A9C6E8"))
        canvas.drawRightString(W - 14 * mm, H - 17 * mm,
                               "Iglesia Bautista Bethel Echegaray")
        # Pie
        canvas.setStrokeColor(HexColor("#DEE7F2"))
        canvas.setLineWidth(0.6)
        canvas.line(14 * mm, 14 * mm, W - 14 * mm, 14 * mm)
        canvas.setFont("Helvetica", 7.5)
        canvas.setFillColor(HexColor("#8A94A6"))
        canvas.drawString(14 * mm, 10 * mm, "Plataforma pastoral · Bethel Echegaray")
        canvas.drawRightString(W - 14 * mm, 10 * mm,
                               f"Generado el {date.today().strftime('%d/%m/%Y')} · Página {doc.page}")
        canvas.restoreState()
    return dibujar


def _tabla_pdf(datos, anchos_mm, color="#21386B"):
    from reportlab.platypus import Table, TableStyle
    from reportlab.lib.units import mm
    from reportlab.lib.colors import HexColor
    t = Table(datos, colWidths=[a * mm for a in anchos_mm], repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), HexColor(color)),
        ("TEXTCOLOR", (0, 0), (-1, 0), HexColor("#FFFFFF")),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTNAME", (0, 1), (-1, -1), "Helvetica"),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("LINEBELOW", (0, 0), (-1, -2), 0.4, HexColor("#DEE7F2")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [HexColor("#FFFFFF"), HexColor("#F4F8FC")]),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ("LEFTPADDING", (0, 0), (-1, -1), 8),
    ]))
    return t


def _kpis_pdf(pares):
    """Fila de indicadores grandes: [(valor, etiqueta), ...]"""
    from reportlab.platypus import Table, TableStyle, Paragraph
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.colors import HexColor
    from reportlab.lib.units import mm
    st_num = ParagraphStyle("kn", fontName="Helvetica-Bold", fontSize=21,
                            textColor=HexColor("#21386B"), alignment=1)
    st_lab = ParagraphStyle("kl", fontName="Helvetica", fontSize=8,
                            textColor=HexColor("#4A5568"), alignment=1, spaceBefore=3)
    celdas = [[Paragraph(str(v), st_num) for v, _ in pares],
              [Paragraph(l, st_lab) for _, l in pares]]
    ancho = 178 / len(pares)
    t = Table(celdas, colWidths=[ancho * mm] * len(pares))
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), HexColor("#EFF5FC")),
        ("BOX", (0, 0), (-1, -1), 0.8, HexColor("#C9D6E8")),
        ("LINEBEFORE", (1, 0), (-1, -1), 0.6, HexColor("#C9D6E8")),
        ("TOPPADDING", (0, 0), (-1, 0), 12),
        ("BOTTOMPADDING", (0, 1), (-1, 1), 12),
    ]))
    return t


def _grafica_barras_pdf(etiquetas, valores, ancho=460, alto=150, titulo=""):
    from reportlab.graphics.shapes import Drawing, String
    from reportlab.graphics.charts.barcharts import VerticalBarChart
    from reportlab.lib.colors import HexColor
    d = Drawing(ancho, alto + (18 if titulo else 0))
    g = VerticalBarChart()
    g.x, g.y = 30, 18
    g.width, g.height = ancho - 45, alto - 28
    g.data = [valores]
    g.categoryAxis.categoryNames = etiquetas
    g.categoryAxis.labels.fontName = "Helvetica"
    g.categoryAxis.labels.fontSize = 7
    g.valueAxis.valueMin = 0
    g.valueAxis.labels.fontSize = 7
    g.valueAxis.strokeColor = HexColor("#C9D6E8")
    g.categoryAxis.strokeColor = HexColor("#C9D6E8")
    g.bars[0].fillColor = HexColor("#7EAFE0")
    g.bars[0].strokeColor = HexColor("#41699C")
    d.add(g)
    if titulo:
        d.add(String(30, alto + 4, titulo, fontName="Helvetica-Bold",
                     fontSize=9.5, fillColor=HexColor("#21386B")))
    return d


def _grafica_barras_h_pdf(pares, ancho=460):
    from reportlab.platypus import Table, TableStyle
    from reportlab.graphics.shapes import Drawing, Rect
    from reportlab.lib.colors import HexColor
    if not pares:
        return None
    maximo = max(n for _, n in pares)
    filas = []
    for cat, n in pares:
        barra = Drawing(190, 13)
        ancho_b = max(7, int(186 * n / maximo))
        barra.add(Rect(0, 1.5, ancho_b, 10, fillColor=HexColor("#7EAFE0"),
                       strokeColor=HexColor("#41699C"), strokeWidth=0.5, rx=3, ry=3))
        filas.append([cat, barra, str(n)])
    t = Table(filas, colWidths=[150, 200, 30])
    t.setStyle(TableStyle([
        ("FONTNAME", (0, 0), (-1, -1), "Helvetica"),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("FONTNAME", (2, 0), (2, -1), "Helvetica-Bold"),
        ("TEXTCOLOR", (2, 0), (2, -1), HexColor("#21386B")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    return t


@app.route("/reportes/resumen.pdf")
@login_required
@requiere("admin", "pastor")
def reporte_resumen_pdf():
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer

    mes_txt = request.args.get("mes") or date.today().strftime("%Y-%m")
    inicio, fin = _rango_mes(mes_txt)
    e = _estilos_pdf()

    servicios = (Servicio.query.filter(Servicio.fecha >= inicio, Servicio.fecha <= fin)
                 .order_by(Servicio.fecha).all())
    visitantes = (Persona.query.filter_by(estado="Visitante")
                  .filter(Persona.fecha_registro >= inicio, Persona.fecha_registro <= fin)
                  .order_by(Persona.fecha_registro).all())
    cumple = sorted([p for p in Persona.query.filter(Persona.fecha_nacimiento.isnot(None)).all()
                     if p.fecha_nacimiento.month == inicio.month],
                    key=lambda p: p.fecha_nacimiento.day)
    acts = Actividad.query.filter(Actividad.fecha >= inicio, Actividad.fecha <= fin).all()

    buf = io.BytesIO()
    docpdf = SimpleDocTemplate(buf, pagesize=letter, leftMargin=16 * mm,
                               rightMargin=16 * mm, topMargin=30 * mm, bottomMargin=18 * mm)
    flujo = [Paragraph(f"{MESES[inicio.month - 1].capitalize()} {inicio.year}", e["t"]),
             Paragraph("Resumen del mes para la reunión pastoral", e["s"])]

    promedio = (round(sum(s.total for s in servicios) / len(servicios), 1)
                if servicios else 0)
    flujo.append(_kpis_pdf([
        (len(servicios), "Servicios"),
        (promedio, "Asistencia promedio"),
        (len(visitantes), "Visitantes nuevos"),
        (len(acts), "Actividades pastorales"),
    ]))

    flujo.append(Paragraph("Asistencia", e["h"]))
    if servicios:
        flujo.append(_grafica_barras_pdf(
            [s.fecha.strftime("%d/%m") for s in servicios],
            [s.total for s in servicios],
            titulo="Asistentes por servicio"))
        datos = [["Fecha", "Servicio", "Asistentes"]]
        datos += [[s.fecha.strftime("%d/%m/%Y"), s.tipo, str(s.total)] for s in servicios]
        flujo.append(Spacer(1, 6))
        flujo.append(_tabla_pdf(datos, [32, 98, 28]))
    else:
        flujo.append(Paragraph("Sin servicios registrados en el mes.", e["c"]))

    flujo.append(Paragraph("Trabajo del equipo pastoral", e["h"]))
    if acts:
        conteo = {}
        for a in acts:
            conteo.setdefault(a.autor.nombre, [0, 0])
            conteo[a.autor.nombre][0] += 1
            conteo[a.autor.nombre][1] += a.personas_alcanzadas or 0
        datos = [["Pastor / Copastor", "Actividades", "Personas alcanzadas"]]
        for nombre, (n, alc) in sorted(conteo.items(), key=lambda x: -x[1][0]):
            datos.append([nombre, str(n), str(alc)])
        flujo.append(_tabla_pdf(datos, [80, 35, 45], color="#41699C"))
        por_cat = {}
        for a in acts:
            por_cat[a.categoria] = por_cat.get(a.categoria, 0) + 1
        flujo.append(Paragraph("¿En qué invirtió el tiempo el equipo?", e["h"]))
        flujo.append(_grafica_barras_h_pdf(sorted(por_cat.items(), key=lambda x: -x[1])))
    else:
        flujo.append(Paragraph("Sin actividades registradas en el mes.", e["c"]))

    flujo.append(Paragraph(f"Visitantes nuevos ({len(visitantes)})", e["h"]))
    if visitantes:
        datos = [["Nombre", "Llegó el", "Teléfono"]]
        for v in visitantes:
            datos.append([v.nombre, v.fecha_registro.strftime("%d/%m/%Y"),
                          v.telefono or "—"])
        flujo.append(_tabla_pdf(datos, [85, 35, 40]))
    else:
        flujo.append(Paragraph("Sin visitantes nuevos registrados.", e["c"]))

    flujo.append(Paragraph("Cumpleaños del mes", e["h"]))
    if cumple:
        for p in cumple:
            flujo.append(Paragraph(f"• Día {p.fecha_nacimiento.day} — {p.nombre}", e["c"]))
    else:
        flujo.append(Paragraph("Sin cumpleaños registrados este mes.", e["c"]))

    membrete = _membrete_pdf("Resumen pastoral")
    docpdf.build(flujo, onFirstPage=membrete, onLaterPages=membrete)
    buf.seek(0)
    return send_file(buf, as_attachment=True,
                     download_name=f"resumen_bethel_{inicio:%Y%m}.pdf",
                     mimetype="application/pdf")


@app.route("/reportes/actividades.pdf")
@login_required
def reporte_actividades_pdf():
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer

    mes_txt = request.args.get("mes") or date.today().strftime("%Y-%m")
    inicio, fin = _rango_mes(mes_txt)
    objetivo = _usuario_objetivo()
    e = _estilos_pdf()

    consulta = Actividad.query.filter(Actividad.fecha >= inicio, Actividad.fecha <= fin)
    if objetivo:
        consulta = consulta.filter_by(usuario_id=objetivo.id)
    acts = consulta.order_by(Actividad.fecha).all()

    quien = objetivo.nombre if objetivo else "Equipo pastoral completo"
    buf = io.BytesIO()
    docpdf = SimpleDocTemplate(buf, pagesize=letter, leftMargin=16 * mm,
                               rightMargin=16 * mm, topMargin=30 * mm, bottomMargin=18 * mm)
    flujo = [Paragraph(quien, e["t"]),
             Paragraph(f"Informe de actividades — {MESES[inicio.month - 1].capitalize()} "
                       f"{inicio.year}", e["s"])]

    total_alc = sum(a.personas_alcanzadas or 0 for a in acts)
    dias = len({a.fecha for a in acts})
    flujo.append(_kpis_pdf([
        (len(acts), "Actividades"),
        (dias, "Días con reporte"),
        (total_alc, "Personas alcanzadas"),
    ]))

    por_cat = {}
    for a in acts:
        por_cat[a.categoria] = por_cat.get(a.categoria, 0) + 1
    if por_cat:
        flujo.append(Paragraph("Distribución por categoría", e["h"]))
        flujo.append(_grafica_barras_h_pdf(sorted(por_cat.items(), key=lambda x: -x[1])))

    por_semana = {}
    for a in acts:
        lunes = a.fecha - timedelta(days=a.fecha.weekday())
        por_semana[lunes] = por_semana.get(lunes, 0) + 1
    if por_semana:
        semanas = sorted(por_semana.items())
        flujo.append(Spacer(1, 8))
        flujo.append(_grafica_barras_pdf(
            [f"Sem {s.strftime('%d/%m')}" for s, _ in semanas],
            [n for _, n in semanas], titulo="Ritmo semanal"))

    flujo.append(Paragraph("Detalle de actividades", e["h"]))
    if acts:
        for a in acts:
            autor = f" — {a.autor.nombre}" if not objetivo else ""
            todos = [p.nombre for p in a.personas] + \
                    [n + " (no registrado)" for n in a.lista_externos]
            nombres = ", ".join(todos[:5])
            if len(todos) > 5:
                nombres += f" y {len(todos) - 5} más"
            extra = f"<br/><i>Personas: {nombres}</i>" if nombres else (
                f" ({a.personas_alcanzadas} personas)" if a.personas_alcanzadas else "")
            flujo.append(Paragraph(
                f"<b>{a.fecha.strftime('%d/%m')}</b> · <b>{a.categoria}</b>{autor}: "
                f"{a.descripcion}{extra}", e["c"]))
            flujo.append(Spacer(1, 4))
    else:
        flujo.append(Paragraph("Sin actividades registradas en el periodo.", e["c"]))

    membrete = _membrete_pdf("Informe de actividades")
    docpdf.build(flujo, onFirstPage=membrete, onLaterPages=membrete)
    buf.seek(0)
    archivo = f"actividades_{objetivo.usuario if objetivo else 'equipo'}_{mes_txt}.pdf"
    return send_file(buf, as_attachment=True, download_name=archivo,
                     mimetype="application/pdf")


# ────────────────────────── Ficha y métricas por persona ──────────────────────────
def _metricas_persona(p, dias=90):
    desde = date.today() - timedelta(days=dias)
    servicios = (Servicio.query.filter(Servicio.fecha >= desde)
                 .order_by(Servicio.fecha.desc()).all())
    asistio_ids = {a.servicio_id for a in p.asistencias}
    total = len(servicios)
    asistidas = sum(1 for s in servicios if s.id in asistio_ids)
    pct = round(100 * asistidas / total) if total else None

    racha = 0
    for s in servicios:
        if s.id in asistio_ids:
            racha += 1
        else:
            break

    ultima = None
    u = (db.session.query(Servicio.fecha).join(Asistencia)
         .filter(Asistencia.persona_id == p.id)
         .order_by(Servicio.fecha.desc()).first())
    if u:
        ultima = u[0]

    if pct is None:
        etiqueta, clase = "Sin servicios en el periodo", "gris"
    elif pct >= 75:
        etiqueta, clase = "Constante", "verde"
    elif pct >= 40:
        etiqueta, clase = "Regular", "cielo"
    elif pct > 0:
        etiqueta, clase = "Ocasional", "oro"
    else:
        etiqueta, clase = "Ausente en el periodo", "rojo"

    historial = [(s, s.id in asistio_ids) for s in servicios[:12]]
    atenciones = sorted(p.atenciones, key=lambda a: a.fecha, reverse=True)
    return {"pct": pct, "asistidas": asistidas, "total": total, "racha": racha,
            "ultima": ultima, "etiqueta": etiqueta, "clase": clase,
            "historial": historial, "atenciones": atenciones, "dias": dias}


@app.route("/personas/<int:pid>")
@login_required
@requiere("admin", "pastor")
def persona_ficha(pid):
    p = db.session.get(Persona, pid) or abort(404)
    return render_template("persona_ficha.html", p=p, m=_metricas_persona(p))


@app.route("/reportes/miembro/<int:pid>.pdf")
@login_required
@requiere("admin", "pastor")
def reporte_miembro_pdf(pid):
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
    p = db.session.get(Persona, pid) or abort(404)
    m = _metricas_persona(p)
    e = _estilos_pdf()

    buf = io.BytesIO()
    docpdf = SimpleDocTemplate(buf, pagesize=letter, leftMargin=16 * mm,
                               rightMargin=16 * mm, topMargin=30 * mm,
                               bottomMargin=18 * mm)
    flujo = [Paragraph(p.nombre, e["t"]),
             Paragraph(f"{p.estado}{' · ' + p.ministerio if p.ministerio else ''} · "
                       f"Reporte individual al {date.today().strftime('%d/%m/%Y')}", e["s"])]

    flujo.append(_kpis_pdf([
        (f"{m['pct']}%" if m["pct"] is not None else "—", f"Asistencia {m['dias']} días"),
        (str(m["racha"]), "Racha actual"),
        (str(len(m["atenciones"])), "Atenciones recibidas"),
        (m["ultima"].strftime("%d/%m/%y") if m["ultima"] else "—", "Última asistencia"),
    ]))
    flujo.append(Spacer(1, 4))
    flujo.append(Paragraph(f"Clasificación de constancia: <b>{m['etiqueta']}</b> "
                           f"({m['asistidas']} de {m['total']} servicios del periodo)", e["c"]))

    flujo.append(Paragraph("Datos de contacto", e["h"]))
    datos = []
    if p.telefono:
        datos.append(["Teléfono", p.telefono])
    if p.email:
        datos.append(["Email", p.email])
    if p.fecha_nacimiento:
        datos.append(["Nacimiento", p.fecha_nacimiento.strftime("%d/%m/%Y")])
    if p.fecha_registro:
        datos.append(["En la iglesia desde", p.fecha_registro.strftime("%d/%m/%Y")])
    if datos:
        flujo.append(_tabla_pdf([["Campo", "Dato"]] + datos, [45, 125]))
    if p.notas:
        flujo.append(Paragraph(f"<b>Notas pastorales:</b> {p.notas}", e["c"]))

    flujo.append(Paragraph("Historial de asistencia reciente", e["h"]))
    if m["historial"]:
        filas = [["Fecha", "Servicio", "Asistió"]]
        for s, vino in m["historial"]:
            filas.append([s.fecha.strftime("%d/%m/%Y"), s.tipo, "Sí" if vino else "No"])
        flujo.append(_tabla_pdf(filas, [35, 100, 25]))
    else:
        flujo.append(Paragraph("Sin servicios registrados en el periodo.", e["c"]))

    flujo.append(Paragraph(f"Atenciones pastorales recibidas ({len(m['atenciones'])})", e["h"]))
    if m["atenciones"]:
        for a in m["atenciones"][:25]:
            flujo.append(Paragraph(
                f"<b>{a.fecha.strftime('%d/%m/%y')}</b> · {a.categoria} — "
                f"{a.autor.nombre}: {a.descripcion[:160]}", e["c"]))
            flujo.append(Spacer(1, 2))
    else:
        flujo.append(Paragraph("Aún sin atenciones vinculadas. Cuando el equipo pastoral "
                               "registre actividades y seleccione a esta persona, "
                               "aparecerán aquí.", e["c"]))

    docpdf.build(flujo, onFirstPage=_membrete_pdf("Reporte de miembro"),
                 onLaterPages=_membrete_pdf("Reporte de miembro"))
    buf.seek(0)
    return send_file(buf, as_attachment=True,
                     download_name=f"miembro_{p.nombre.split()[0].lower()}_{date.today():%Y%m%d}.pdf",
                     mimetype="application/pdf")


# ────────────────────────── Usuarios (solo admin) ──────────────────────────
@app.route("/usuarios", methods=["GET", "POST"])
@login_required
@requiere("admin")
def usuarios():
    if request.method == "POST":
        usuario = request.form.get("usuario", "").strip().lower()
        nombre = request.form.get("nombre", "").strip()
        password = request.form.get("password", "")
        rol = request.form.get("rol", "copastor")
        if not usuario or not nombre or len(password) < 8:
            flash("Completa todos los campos. La contraseña necesita 8+ caracteres.", "error")
        elif Usuario.query.filter_by(usuario=usuario).first():
            flash("Ese nombre de usuario ya existe.", "error")
        else:
            u = Usuario(usuario=usuario, nombre=nombre,
                        rol=rol if rol in ROLES else "copastor")
            u.set_password(password)
            db.session.add(u)
            db.session.commit()
            flash(f"Usuario {usuario} creado.", "ok")
        return redirect(url_for("usuarios"))
    lista = Usuario.query.order_by(Usuario.nombre).all()
    return render_template("usuarios.html", usuarios=lista, roles=ROLES)


@app.route("/usuarios/<int:uid>/eliminar", methods=["POST"])
@login_required
@requiere("admin")
def usuario_eliminar(uid):
    u = db.session.get(Usuario, uid) or abort(404)
    if u.id == current_user.id:
        flash("No puedes eliminar tu propia cuenta.", "error")
    else:
        db.session.delete(u)
        db.session.commit()
        flash("Usuario eliminado.", "ok")
    return redirect(url_for("usuarios"))


@app.route("/usuarios/<int:uid>/reset", methods=["POST"])
@login_required
@requiere("admin")
def usuario_reset(uid):
    u = db.session.get(Usuario, uid) or abort(404)
    nueva = request.form.get("password", "")
    if len(nueva) < 8:
        flash("La contraseña necesita 8+ caracteres.", "error")
    else:
        u.set_password(nueva)
        db.session.commit()
        flash(f"Contraseña de {u.usuario} actualizada.", "ok")
    return redirect(url_for("usuarios"))


# ────────────────────────── Páginas de error amigables ──────────────────────────
@app.errorhandler(403)
def error_403(e):
    return render_template("error.html", codigo=403,
        mensaje="Esta sección no está disponible para tu rol.",
        detalle="Si crees que deberías tener acceso, pídele al administrador que revise tu usuario."), 403


@app.errorhandler(404)
def error_404(e):
    return render_template("error.html", codigo=404,
        mensaje="No encontramos esta página.",
        detalle="Es posible que el enlace haya cambiado o el registro ya no exista."), 404


@app.errorhandler(413)
def error_413(e):
    return render_template("error.html", codigo=413,
        mensaje="El archivo es demasiado grande.",
        detalle="El límite es de 10 MB. Si tu Excel pesa más, divídelo en partes."), 413


@app.errorhandler(500)
def error_500(e):
    db.session.rollback()
    return render_template("error.html", codigo=500,
        mensaje="Algo salió mal de nuestro lado.",
        detalle="Intenta de nuevo. Si el problema continúa, avisa al administrador."), 500


if __name__ == "__main__":
    app.run(debug=True, host="0.0.0.0", port=5000)
