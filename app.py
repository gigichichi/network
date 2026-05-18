import os
import shutil
from datetime import date, datetime
from functools import wraps

from flask import (
    Flask,
    flash,
    redirect,
    render_template,
    request,
    send_from_directory,
    session,
    url_for,
)
from werkzeug.utils import secure_filename

from models import (
    Announcement,
    Department,
    Document,
    DocumentViewer,
    FinanceEntry,
    InfoPost,
    InfoViewer,
    Message,
    ModulePermission,
    Position,
    User,
    db,
)

APP_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_DIR = os.path.join(APP_DIR, "uploads")
ALLOWED_EXT = {".doc", ".docx", ".xls", ".xlsx", ".pdf", ".txt", ".ppt", ".pptx"}

app = Flask(__name__)
app.config["SECRET_KEY"] = "school-demo-change-in-real-use"
app.config["SQLALCHEMY_DATABASE_URI"] = "sqlite:///" + os.path.join(APP_DIR, "office.db")
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024

db.init_app(app)

MODULE_LABELS = {
    "announcement": "公告管理",
    "info": "信息管理",
    "message": "站内短信",
    "personnel": "人员管理",
    "department": "部门管理",
    "position": "职位管理",
    "permission": "权限管理",
    "document": "公文管理",
    "finance": "财务管理",
    "backup": "数据备份",
}


def ensure_dirs():
    os.makedirs(UPLOAD_DIR, exist_ok=True)


def current_user():
    uid = session.get("user_id")
    if not uid:
        return None
    return db.session.get(User, uid)


def login_required(f):
    @wraps(f)
    def w(*args, **kwargs):
        if not current_user():
            return redirect(url_for("login"))
        return f(*args, **kwargs)

    return w


def user_can(module_key: str, need_write: bool = False) -> bool:
    u = current_user()
    if not u:
        return False
    if u.is_admin:
        return True
    if not u.position_id:
        return False
    q = ModulePermission.query.filter_by(position_id=u.position_id, module_key=module_key)
    row = q.first()
    if not row:
        return False
    if need_write:
        return bool(row.can_write)
    return bool(row.can_read)


def can_see_confidential_info(post: InfoPost, u: User) -> bool:
    if u.is_admin or post.author_id == u.id:
        return True
    return InfoViewer.query.filter_by(post_id=post.id, user_id=u.id).first() is not None


def can_see_confidential_doc(doc: Document, u: User) -> bool:
    if u.is_admin or doc.uploader_id == u.id:
        return True
    return DocumentViewer.query.filter_by(document_id=doc.id, user_id=u.id).first() is not None


def unread_message_count(u: User) -> int:
    return Message.query.filter_by(receiver_id=u.id, is_read=False).count()


@app.context_processor
def inject_globals():
    u = current_user()
    return {
        "current_user": u,
        "unread_messages": unread_message_count(u) if u else 0,
        "MODULE_LABELS": MODULE_LABELS,
    }


@app.route("/")
def index():
    if current_user():
        return redirect(url_for("dashboard"))
    return redirect(url_for("login"))


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        name = (request.form.get("username") or "").strip()
        pw = request.form.get("password") or ""
        user = User.query.filter_by(username=name).first()
        if user and user.check_password(pw):
            session["user_id"] = user.id
            return redirect(url_for("dashboard"))
        flash("用户名或密码错误", "danger")
    return render_template("login.html")


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/dashboard")
@login_required
def dashboard():
    u = current_user()
    recent_ann = Announcement.query.order_by(Announcement.created_at.desc()).limit(5).all()
    return render_template("dashboard.html", recent_ann=recent_ann, user=u)


@app.route("/announcements", methods=["GET", "POST"])
@login_required
def announcements():
    u = current_user()
    if not user_can("announcement"):
        flash("无权限访问公告管理", "warning")
        return redirect(url_for("dashboard"))
    if request.method == "POST":
        if not user_can("announcement", need_write=True):
            flash("无权限发布公告", "warning")
        else:
            title = (request.form.get("title") or "").strip()
            body = request.form.get("body") or ""
            if title:
                db.session.add(Announcement(title=title, body=body, author_id=u.id))
                db.session.commit()
                flash("公告已发布", "success")
            else:
                flash("标题不能为空", "danger")
    items = Announcement.query.order_by(Announcement.created_at.desc()).all()
    return render_template("announcements.html", items=items, can_write=user_can("announcement", True))


@app.route("/announcements/<int:aid>/delete", methods=["POST"])
@login_required
def announcement_delete(aid):
    if not user_can("announcement", need_write=True):
        flash("无权限删除", "warning")
        return redirect(url_for("announcements"))
    a = db.session.get(Announcement, aid)
    if a and (current_user().is_admin or a.author_id == current_user().id):
        db.session.delete(a)
        db.session.commit()
        flash("已删除", "success")
    return redirect(url_for("announcements"))


@app.route("/info", methods=["GET", "POST"])
@login_required
def info_posts():
    u = current_user()
    if not user_can("info"):
        flash("无权限访问信息管理", "warning")
        return redirect(url_for("dashboard"))
    if request.method == "POST":
        if not user_can("info", need_write=True):
            flash("无权限发布", "warning")
        else:
            title = (request.form.get("title") or "").strip()
            body = request.form.get("body") or ""
            confidential = request.form.get("confidential") == "on"
            viewer_ids = request.form.getlist("viewers")
            if title:
                p = InfoPost(title=title, body=body, author_id=u.id, is_confidential=confidential)
                db.session.add(p)
                db.session.flush()
                for vid in viewer_ids:
                    try:
                        iid = int(vid)
                        if iid != u.id:
                            db.session.add(InfoViewer(post_id=p.id, user_id=iid))
                    except ValueError:
                        pass
                db.session.commit()
                flash("信息已保存", "success")
            else:
                flash("标题不能为空", "danger")
    all_posts = InfoPost.query.order_by(InfoPost.created_at.desc()).all()
    visible = []
    for p in all_posts:
        if p.is_confidential:
            if can_see_confidential_info(p, u):
                visible.append(p)
        else:
            visible.append(p)
    users = User.query.order_by(User.username).all()
    return render_template(
        "info.html",
        items=visible,
        all_users=users,
        can_write=user_can("info", True),
    )


@app.route("/info/<int:pid>/delete", methods=["POST"])
@login_required
def info_delete(pid):
    p = db.session.get(InfoPost, pid)
    u = current_user()
    if not p or not user_can("info", need_write=True):
        flash("无权限", "warning")
        return redirect(url_for("info_posts"))
    if p.author_id != u.id and not u.is_admin:
        flash("只能删除自己的信息", "warning")
        return redirect(url_for("info_posts"))
    InfoViewer.query.filter_by(post_id=p.id).delete()
    db.session.delete(p)
    db.session.commit()
    flash("已删除", "success")
    return redirect(url_for("info_posts"))


@app.route("/messages", methods=["GET", "POST"])
@login_required
def messages():
    u = current_user()
    if not user_can("message"):
        flash("无权限", "warning")
        return redirect(url_for("dashboard"))
    if request.method == "POST" and user_can("message", need_write=True):
        body = (request.form.get("body") or "").strip()
        ids = request.form.getlist("receivers")
        if body and ids:
            for rid in ids:
                try:
                    r = int(rid)
                    if db.session.get(User, r):
                        db.session.add(Message(sender_id=u.id, receiver_id=r, body=body))
                except ValueError:
                    pass
            db.session.commit()
            flash("已发送", "success")
        else:
            flash("请选择收件人并填写内容", "danger")
    inbox = (
        Message.query.filter_by(receiver_id=u.id).order_by(Message.created_at.desc()).limit(50).all()
    )
    sent = Message.query.filter_by(sender_id=u.id).order_by(Message.created_at.desc()).limit(20).all()
    others = User.query.filter(User.id != u.id).all()
    return render_template(
        "messages.html",
        inbox=inbox,
        sent=sent,
        others=others,
        can_write=user_can("message", True),
    )


@app.route("/messages/read/<int:mid>", methods=["POST"])
@login_required
def message_read(mid):
    m = db.session.get(Message, mid)
    u = current_user()
    if m and m.receiver_id == u.id:
        m.is_read = True
        db.session.commit()
    return redirect(url_for("messages"))


@app.route("/personnel", methods=["GET", "POST"])
@login_required
def personnel():
    if not user_can("personnel"):
        flash("无权限", "warning")
        return redirect(url_for("dashboard"))
    if request.method == "POST" and user_can("personnel", need_write=True):
        username = (request.form.get("username") or "").strip()
        password = request.form.get("password") or "123456"
        real_name = (request.form.get("real_name") or "").strip()
        phone = (request.form.get("phone") or "").strip()
        dept_id = request.form.get("department_id") or None
        pos_id = request.form.get("position_id") or None
        is_admin = request.form.get("is_admin") == "on"
        if username and not User.query.filter_by(username=username).first():
            u = User(
                username=username,
                real_name=real_name,
                phone=phone,
                is_admin=is_admin,
                department_id=int(dept_id) if dept_id else None,
                position_id=int(pos_id) if pos_id else None,
            )
            u.set_password(password)
            db.session.add(u)
            db.session.commit()
            flash("人员已添加", "success")
        else:
            flash("用户名已存在或未填写", "danger")
    users = User.query.order_by(User.id).all()
    depts = Department.query.order_by(Department.name).all()
    positions = Position.query.order_by(Position.name).all()
    return render_template(
        "personnel.html",
        users=users,
        depts=depts,
        positions=positions,
        can_write=user_can("personnel", True),
    )


@app.route("/departments", methods=["GET", "POST"])
@login_required
def departments():
    if not user_can("department"):
        flash("无权限", "warning")
        return redirect(url_for("dashboard"))
    if request.method == "POST" and user_can("department", need_write=True):
        name = (request.form.get("name") or "").strip()
        if name:
            db.session.add(Department(name=name))
            db.session.commit()
            flash("部门已添加", "success")
        else:
            flash("名称不能为空", "danger")
    items = Department.query.order_by(Department.name).all()
    return render_template("departments.html", items=items, can_write=user_can("department", True))


@app.route("/positions", methods=["GET", "POST"])
@login_required
def positions():
    if not user_can("position"):
        flash("无权限", "warning")
        return redirect(url_for("dashboard"))
    if request.method == "POST" and user_can("position", need_write=True):
        name = (request.form.get("name") or "").strip()
        if name:
            db.session.add(Position(name=name))
            db.session.commit()
            flash("职位已添加", "success")
        else:
            flash("名称不能为空", "danger")
    items = Position.query.order_by(Position.name).all()
    return render_template("positions.html", items=items, can_write=user_can("position", True))


@app.route("/permissions", methods=["GET", "POST"])
@login_required
def permissions():
    if not user_can("permission"):
        flash("无权限", "warning")
        return redirect(url_for("dashboard"))
    positions = Position.query.order_by(Position.name).all()
    modules = list(MODULE_LABELS.keys())
    if request.method == "POST" and user_can("permission", need_write=True):
        ModulePermission.query.delete()
        for pos in positions:
            for mk in modules:
                r = request.form.get(f"read_{pos.id}_{mk}") == "on"
                w = request.form.get(f"write_{pos.id}_{mk}") == "on"
                if r or w:
                    db.session.add(
                        ModulePermission(position_id=pos.id, module_key=mk, can_read=r, can_write=w)
                    )
        db.session.commit()
        flash("权限已保存", "success")
        return redirect(url_for("permissions"))
    matrix = {}
    for pos in positions:
        matrix[pos.id] = {}
        for mk in modules:
            row = ModulePermission.query.filter_by(position_id=pos.id, module_key=mk).first()
            matrix[pos.id][mk] = row
    return render_template(
        "permissions.html",
        positions=positions,
        modules=modules,
        matrix=matrix,
        can_write=user_can("permission", True),
    )


@app.route("/documents", methods=["GET", "POST"])
@login_required
def documents():
    u = current_user()
    if not user_can("document"):
        flash("无权限", "warning")
        return redirect(url_for("dashboard"))
    if request.method == "POST" and user_can("document", need_write=True):
        f = request.files.get("file")
        title = (request.form.get("title") or "").strip()
        confidential = request.form.get("confidential") == "on"
        viewer_ids = request.form.getlist("viewers")
        if f and f.filename and title:
            ext = os.path.splitext(f.filename)[1].lower()
            if ext not in ALLOWED_EXT:
                flash("仅允许上传办公常用格式", "warning")
            else:
                safe = secure_filename(f.filename) or "file"
                stored = f"{datetime.utcnow().strftime('%Y%m%d%H%M%S')}_{safe}"
                path = os.path.join(UPLOAD_DIR, stored)
                f.save(path)
                d = Document(title=title, filename=stored, uploader_id=u.id, is_confidential=confidential)
                db.session.add(d)
                db.session.flush()
                for vid in viewer_ids:
                    try:
                        iid = int(vid)
                        if iid != u.id:
                            db.session.add(DocumentViewer(document_id=d.id, user_id=iid))
                    except ValueError:
                        pass
                db.session.commit()
                flash("公文已上传", "success")
        else:
            flash("请填写标题并选择文件", "danger")
    all_docs = Document.query.order_by(Document.created_at.desc()).all()
    visible = []
    for d in all_docs:
        if d.is_confidential:
            if can_see_confidential_doc(d, u):
                visible.append(d)
        else:
            visible.append(d)
    users = User.query.order_by(User.username).all()
    return render_template(
        "documents.html",
        items=visible,
        all_users=users,
        can_write=user_can("document", True),
    )


@app.route("/documents/download/<int:did>")
@login_required
def document_download(did):
    u = current_user()
    d = db.session.get(Document, did)
    if not d or not user_can("document"):
        flash("无权限", "warning")
        return redirect(url_for("documents"))
    if d.is_confidential and not can_see_confidential_doc(d, u):
        flash("保密公文，无权限查看", "warning")
        return redirect(url_for("documents"))
    return send_from_directory(UPLOAD_DIR, d.filename, as_attachment=True, download_name=d.title + os.path.splitext(d.filename)[1])


@app.route("/workflow")
@login_required
def workflow():
    return render_template("workflow.html")


@app.route("/finance", methods=["GET", "POST"])
@login_required
def finance():
    u = current_user()
    if not user_can("finance"):
        flash("无权限", "warning")
        return redirect(url_for("dashboard"))
    if request.method == "POST" and user_can("finance", need_write=True):
        name = (request.form.get("item_name") or "").strip()
        try:
            amount = float(request.form.get("amount") or 0)
        except ValueError:
            amount = 0
        category = (request.form.get("category") or "其他").strip()
        note = (request.form.get("note") or "").strip()
        ed = request.form.get("entry_date") or str(date.today())
        try:
            entry_date = datetime.strptime(ed, "%Y-%m-%d").date()
        except ValueError:
            entry_date = date.today()
        if name:
            db.session.add(
                FinanceEntry(
                    item_name=name,
                    amount=amount,
                    category=category,
                    note=note,
                    entry_date=entry_date,
                    created_by=u.id,
                )
            )
            db.session.commit()
            flash("已录入", "success")
        else:
            flash("项目名称不能为空", "danger")
    q = request.args.get("q", "").strip()
    cat = request.args.get("category", "").strip()
    query = FinanceEntry.query
    if q:
        query = query.filter(FinanceEntry.item_name.contains(q))
    if cat:
        query = query.filter(FinanceEntry.category == cat)
    entries = query.order_by(FinanceEntry.entry_date.desc()).all()
    total = sum(e.amount for e in entries)
    cats = db.session.query(FinanceEntry.category).distinct().all()
    cat_list = [c[0] for c in cats]
    return render_template(
        "finance.html",
        entries=entries,
        total=total,
        cat_list=cat_list,
        can_write=user_can("finance", True),
        today=str(date.today()),
    )


@app.route("/backup", methods=["GET", "POST"])
@login_required
def backup():
    if not user_can("backup"):
        flash("无权限", "warning")
        return redirect(url_for("dashboard"))
    db_path = os.path.join(APP_DIR, "office.db")
    msg = None
    if request.method == "POST" and user_can("backup", need_write=True):
        if os.path.isfile(db_path):
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            dest = os.path.join(APP_DIR, f"office_backup_{ts}.db")
            shutil.copy2(db_path, dest)
            msg = f"已复制数据库到：{os.path.basename(dest)}"
        else:
            msg = "数据库文件不存在"
    backups = sorted(
        [f for f in os.listdir(APP_DIR) if f.startswith("office_backup_") and f.endswith(".db")]
    )
    return render_template("backup.html", backups=backups[-10:], message=msg, can_write=user_can("backup", True))


@app.route("/backup/download/<name>")
@login_required
def backup_download(name):
    if not user_can("backup"):
        flash("无权限", "warning")
        return redirect(url_for("backup"))
    if not name.startswith("office_backup_") or ".." in name:
        flash("非法文件", "danger")
        return redirect(url_for("backup"))
    return send_from_directory(APP_DIR, name, as_attachment=True)


def seed():
    ensure_dirs()
    if User.query.filter_by(username="admin").first():
        return
    d1 = Department(name="教务处")
    d2 = Department(name="学生处")
    db.session.add_all([d1, d2])
    db.session.flush()
    p_staff = Position(name="科员")
    p_lead = Position(name="科长")
    db.session.add_all([p_staff, p_lead])
    db.session.flush()
    admin = User(username="admin", real_name="系统管理员", is_admin=True, department_id=d1.id, position_id=p_lead.id)
    admin.set_password("admin123")
    u2 = User(username="zhang", real_name="张三", department_id=d2.id, position_id=p_staff.id)
    u2.set_password("123456")
    db.session.add_all([admin, u2])
    db.session.flush()
    for pos_id in [p_staff.id, p_lead.id]:
        for mk, cr, cw in [
            ("announcement", True, pos_id == p_lead.id),
            ("info", True, True),
            ("message", True, True),
            ("personnel", pos_id == p_lead.id, pos_id == p_lead.id),
            ("department", pos_id == p_lead.id, pos_id == p_lead.id),
            ("position", pos_id == p_lead.id, pos_id == p_lead.id),
            ("permission", pos_id == p_lead.id, pos_id == p_lead.id),
            ("document", True, True),
            ("finance", True, pos_id == p_lead.id),
            ("backup", pos_id == p_lead.id, pos_id == p_lead.id),
        ]:
            db.session.add(ModulePermission(position_id=pos_id, module_key=mk, can_read=cr, can_write=cw))
    db.session.add(
        Announcement(title="欢迎使用简易网上办公系统", body="这是课程作业演示数据。", author_id=admin.id)
    )
    db.session.add(
        Message(
            sender_id=admin.id,
            receiver_id=u2.id,
            body="【演示】您有一条待办提醒：请查看本系统各功能模块并完成课程报告。",
            is_read=False,
        )
    )
    db.session.commit()


with app.app_context():
    ensure_dirs()
    db.create_all()
    seed()


if __name__ == "__main__":
    app.run(debug=True, host="127.0.0.1", port=5000)
