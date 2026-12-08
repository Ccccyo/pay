from __future__ import annotations

import io
import hashlib
import inspect as py_inspect
import json
import os
import re
import secrets
import time
import uuid
from datetime import datetime
from zoneinfo import ZoneInfo
from collections import Counter
from pathlib import Path

from flask import Flask, abort, redirect, render_template, request, send_file, url_for, session, jsonify, g
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

ROOT = Path(__file__).resolve().parent
IS_VERCEL = bool(os.environ.get("VERCEL"))
DATA = Path("/tmp/pre_payroll_demo") if IS_VERCEL else ROOT / "runtime"
DATA.mkdir(exist_ok=True)
CONFIG = json.loads((ROOT / "tenants.json").read_text(encoding="utf-8"))
APP = Flask(__name__)
SESSION_KEY_FILE = ROOT / ".session_secret"
if not IS_VERCEL and not SESSION_KEY_FILE.exists():
    try:
        fd = os.open(SESSION_KEY_FILE, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
        with os.fdopen(fd, "w") as key_file: key_file.write(secrets.token_hex(32))
    except FileExistsError:
        pass
if IS_VERCEL:
    shared_secret = os.environ.get("FLASK_SECRET_KEY") or os.environ.get("LLM_API_KEY") or os.environ.get("BLOB_READ_WRITE_TOKEN")
    APP.secret_key = hashlib.sha256((shared_secret + ":pre-payroll-session").encode()).hexdigest() if shared_secret else secrets.token_hex(32)
else:
    APP.secret_key = SESSION_KEY_FILE.read_text().strip()
APP.config["SESSION_COOKIE_SECURE"] = IS_VERCEL
app = APP


if IS_VERCEL:
    import cloud_storage

    @APP.before_request
    def load_shared_data():
        if not (os.environ.get("BLOB_READ_WRITE_TOKEN") or os.environ.get("BLOB_STORE_ID")):
            return "线上项目存储尚未连接，请联系管理员。", 503
        try:
            cloud_storage.load(DATA)
        except Exception:
            APP.logger.exception("Could not load shared project data")
            return "项目数据暂时无法读取，请稍后重试。", 503

    @APP.after_request
    def save_shared_data(response):
        if not g.get("cloud_lock_held"):
            return response
        try:
            if response.status_code < 400:
                cloud_storage.save(DATA)
        except Exception:
            APP.logger.exception("Could not save shared project data")
            return APP.make_response(("项目数据未能保存，请重试。", 503))
        finally:
            cloud_storage.release()
        return response

    @APP.teardown_request
    def release_shared_data(error):
        cloud_storage.release()


@APP.errorhandler(401)
def login_required(error):
    if request.method == "GET":
        return redirect(url_for("portal_login", next=request.full_path.rstrip("?")))
    return jsonify(error="登录已失效，请刷新页面重新登录。"), 401


def send_attachment(path, filename):
    name_arg = "download_name" if "download_name" in py_inspect.signature(send_file).parameters else "attachment_filename"
    return send_file(path, as_attachment=True, **{name_arg: filename})
SHEET = "新进离职员工"
HEADERS = ["Pay Element Code", "Effective Date", "ID", "Chinese Name", "English Name", "Legal Entity", "Cost Center", "Action", "Gender", "Certificate Type", "Certificate Number", "Nationality", "Remark"]
LABELS = ["表头", "生效日期", "员工工号", "中文姓名", "英文姓名", "所属公司", "成本中心", "员工状态", "性别", "证照类型", "证照号码", "国籍", "备注"]
DICT_MAP = {"所属公司": 2, "员工状态": 3, "性别": 4, "证照类型": 6, "国籍": 1}
FIELD_COL = {"所属公司": 6, "员工状态": 8, "性别": 9, "证照类型": 10, "国籍": 12}


def batch_dir(tenant, batch):
    if tenant not in CONFIG or not re.fullmatch(r"[0-9a-f]{32}", batch):
        abort(404)
    p = DATA / tenant / batch
    if not p.exists(): abort(404)
    return p


def state(p): return json.loads((p / "state.json").read_text(encoding="utf-8"))
def save(p, s): (p / "state.json").write_text(json.dumps(s, ensure_ascii=False, indent=2), encoding="utf-8")


def inspect(p, s):
    wb = load_workbook(p / s["source"], data_only=False)
    errors = []
    if SHEET not in wb.sheetnames: errors.append("缺少工作表：" + SHEET)
    if "数据字典" not in wb.sheetnames: errors.append("缺少工作表：数据字典")
    if SHEET in wb:
        ws = wb[SHEET]
        if [ws.cell(1, c).value for c in range(1, 14)] != HEADERS: errors.append("英文表头与标准模板不一致")
        if [ws.cell(2, c).value for c in range(1, 14)] != LABELS: errors.append("中文表头与标准模板不一致")
        if any(ws.row_dimensions[r].hidden for r in range(1, ws.max_row + 1)): errors.append("存在隐藏行，需人工确认")
        if any(ws.column_dimensions[k].hidden for k in ws.column_dimensions): errors.append("存在隐藏列，需人工确认")
    return errors


def check(p, s):
    wb = load_workbook(p / s["source"])
    ws, dictionary = wb[SHEET], wb["数据字典"]
    allowed = {k: {str(dictionary.cell(r, col).value).strip() for r in range(2, dictionary.max_row + 1) if dictionary.cell(r, col).value is not None} for k, col in DICT_MAP.items()}
    ids = Counter(str(ws.cell(r, 3).value).strip() for r in range(4, ws.max_row + 1) if ws.cell(r, 3).value is not None and any(ws.cell(r, c).value is not None for c in range(2, 13)))
    findings = {}
    for r in range(4, ws.max_row + 1):
        if not any(ws.cell(r, c).value is not None for c in range(2, 13)): continue
        f = []
        emp = ws.cell(r, 3).value
        if emp is None or str(emp).strip() == "": f.append("必填项字段员工工号未填写，请确认")
        elif not re.fullmatch(r"\d{6}", str(emp).strip()): f.append("员工工号应为6位数字，请确认")
        for c, label in enumerate(LABELS, 1):
            if c in (1, 3, 5, 13): continue
            if ws.cell(r, c).value is None or str(ws.cell(r, c).value).strip() == "": f.append(f"必填项字段{label}未填写，请确认")
        if emp is not None and ids[str(emp).strip()] > 1: f.append("员工工号重复，疑似一人多条信息，请确认")
        for label, c in FIELD_COL.items():
            value = ws.cell(r, c).value
            if value is not None and str(value).strip() and str(value).strip() not in allowed[label]: f.append(f"{label}不在数据字典中，请确认")
        cert = ws.cell(r, 10).value
        number = ws.cell(r, 11).value
        if cert == "NID" and number is not None and len(str(number).strip()) != 18: f.append("身份证号码应为18位，请确认")
        if f: findings[r] = f
    return wb, findings


def report(p, s):
    wb, findings = check(p, s)
    ws = wb[SHEET]
    ws.insert_cols(1)
    ws.cell(1, 1, "可疑数据说明")
    ws.cell(2, 1, "逐行核查结果")
    ws.column_dimensions["A"].width = 68
    for r, msgs in findings.items():
        cell = ws.cell(r, 1, "；".join(msgs))
        for flagged_cell in ws[r]:
            flagged_cell.fill = PatternFill("solid", fgColor="FFF1F2")
        cell.fill = PatternFill("solid", fgColor="FEE2E2")
        cell.font = Font(color="991B1B", bold=True)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = min(90, 17 * len(msgs))
    name = Path(s["original_name"]).stem + "_suspicion.xlsx"
    stored_name = f"round{s['round']}__{name}"
    wb.save(p / stored_name)
    s["report"] = stored_name
    s["report_name"] = name
    s["finding_rows"] = len(findings)
    s["finding_items"] = sum(map(len, findings.values()))
    save(p, s)


HTML = '''<!doctype html><html lang="zh-CN"><meta charset="utf-8"><title>Pre-payroll 数据核查 Demo</title>
<style>body{font:15px system-ui;background:#f5f7fa;color:#1c2935;margin:0}.wrap{max-width:1050px;margin:35px auto;padding:0 22px}h1{font-size:28px}h2{font-size:18px}.card{background:white;border:1px solid #dce3ea;border-radius:12px;padding:22px;margin:15px 0}button,.btn{background:#135d67;color:white;border:0;border-radius:7px;padding:10px 15px;cursor:pointer;text-decoration:none}select,input{padding:9px;border:1px solid #bdc9d2;border-radius:6px}li{margin:9px 0}.warn{color:#a54c00}.ok{color:#156148}.muted{color:#647586} .grid{display:grid;grid-template-columns:1fr 1fr;gap:16px}code{background:#edf1f4;padding:2px 4px}</style><div class="wrap"><h1>算薪前 · 数据收集—核对—反馈</h1><p class="muted">本地演示｜每个客户独立配置、批次和报告；人工确认后才推进。</p>
<div class="card"><h2>建立批次</h2><form action="/new" method="post" enctype="multipart/form-data">客户 <select name="tenant">{% for id,c in config.items() %}<option value="{{id}}">{{c.name}}</option>{% endfor %}</select>　原始 Excel <input type="file" name="file" accept=".xlsx" required>　<button>收件</button></form></div>
{% if s %}<div class="card"><h2>当前批次 · {{config[tenant].name}}</h2><p>批次 {{batch}} · 第 {{s.round}} 轮 · {{s.source}}</p><ol>
<li>收件与审批：{% if s.approved %}<span class="ok">已人工确认客户审批和提供权限</span>{% else %}<form action="{{url_for('advance',tenant=tenant,batch=batch)}}" method="post"><input type="hidden" name="action" value="approve"><label><input type="checkbox" name="confirmed" required> 我已核对客户审批、数据类型和人员范围</label> <button>确认并继续</button></form>{% endif %}</li>
<li>模板整体检查：{% if s.template_checked %}{% if s.template_errors %}<span class="warn">待处理：{{'；'.join(s.template_errors)}}</span>{% else %}<span class="ok">通过</span>{% endif %}{% elif s.approved %}<form action="{{url_for('advance',tenant=tenant,batch=batch)}}" method="post"><button name="action" value="inspect">运行模板检查</button></form>{% endif %}</li>
<li>内容核查：{% if s.report %}<span class="warn">{{s.finding_rows}} 行、{{s.finding_items}} 项疑点</span>　<a class="btn" href="{{url_for('download',tenant=tenant,batch=batch)}}">下载可疑数据报告</a>{% elif s.template_checked and not s.template_errors %}<form action="{{url_for('advance',tenant=tenant,batch=batch)}}" method="post"><button name="action" value="check">运行10项核查</button></form>{% endif %}</li>
<li>反馈与复核：{% if s.report %}<p>客服核对报告后发送客户；收到客户更新的完整模板后上传，重新经过审批与核查。</p><form action="{{url_for('advance',tenant=tenant,batch=batch)}}" method="post" enctype="multipart/form-data"><input type="file" name="file" accept=".xlsx" required><button name="action" value="feedback">上传反馈版本</button></form>{% endif %}</li></ol></div>{% endif %}
<div class="card"><h2>客户隔离配置</h2><div class="grid">{% for id,c in config.items() %}<p><b>{{c.name}}</b><br>客户 ID：{{id}}<br>允许数据：{{'、'.join(c.allowed_data)}}<br>人员范围：{{c.scope}}</p>{% endfor %}</div><p class="muted">这是功能演示。真实上线时，客户身份、上传权限和人员范围必须由认证与授权服务校验。</p></div></div></html>'''


@APP.route("/", methods=["GET"])
def home(): return render_template("landing.html")


@APP.route("/workspace", methods=["GET"])
def workspace():
    tenant = request.args.get("tenant", "client_alpha")
    legacy_guard(tenant)
    batches = []
    folder = DATA / tenant
    if folder.exists():
        for p in sorted(folder.iterdir(), key=lambda x: x.stat().st_mtime, reverse=True):
            if (p / "state.json").exists(): batches.append({"id": p.name, **state(p)})
    return render_template("workspace.html", config=CONFIG, tenant=tenant, batches=batches[:8], batch=None, s=None)


@APP.route("/new", methods=["POST"])
def new():
    tenant = request.form.get("tenant")
    legacy_guard(tenant)
    file = request.files.get("file")
    if not file or not file.filename.lower().endswith(".xlsx"): abort(400)
    batch = uuid.uuid4().hex
    p = DATA / tenant / batch
    p.mkdir(parents=True)
    name = "round1.xlsx"
    file.save(p / name)
    save(p, {"source": name, "original_name": Path(file.filename).name, "round": 1, "approved": False, "template_checked": False, "template_errors": [], "report": None})
    return redirect(url_for("view", tenant=tenant, batch=batch))


@APP.route("/batch/<tenant>/<batch>", methods=["GET"])
def view(tenant, batch):
    legacy_guard(tenant)
    p = batch_dir(tenant, batch)
    return render_template("workspace.html", config=CONFIG, tenant=tenant, batch=batch, s=state(p), batches=[])


@APP.route("/batch/<tenant>/<batch>/review/<int:round_no>/<int:step>", methods=["GET"])
def review(tenant, batch, round_no, step):
    legacy_guard(tenant)
    p = batch_dir(tenant, batch)
    current = state(p)
    if round_no == current["round"]:
        s = current
    else:
        history = p / f"round{round_no}_state.json"
        if not history.exists(): abort(404)
        s = json.loads(history.read_text(encoding="utf-8"))
    if step not in (1, 2, 3, 4): abort(404)
    if (step == 1 and not s["approved"]) or (step == 2 and not s["template_checked"]) or (step in (3, 4) and not s["report"]): abort(404)
    findings = []
    if step in (3, 4):
        _, rows = check(p, s)
        findings = [{"row": row, "messages": messages} for row, messages in rows.items()]
    return render_template("review.html", config=CONFIG, tenant=tenant, batch=batch, round_no=round_no, step=step, s=s, findings=findings, current=current)


@APP.route("/batch/<tenant>/<batch>", methods=["POST"])
def advance(tenant, batch):
    legacy_guard(tenant)
    p = batch_dir(tenant, batch); s = state(p); action = request.form.get("action")
    if action == "approve" and request.form.get("confirmed") == "on": s["approved"] = True
    elif action == "inspect" and s["approved"]: s["template_errors"] = inspect(p, s); s["template_checked"] = True
    elif action == "check" and s["template_checked"] and not s["template_errors"]: report(p, s)
    elif action == "feedback" and s["report"]:
        file = request.files.get("file")
        if not file or not file.filename.lower().endswith(".xlsx"): abort(400)
        (p / f"round{s['round']}_state.json").write_text(json.dumps(s, ensure_ascii=False, indent=2), encoding="utf-8")
        s = {"source": f"round{s['round']+1}.xlsx", "original_name": Path(file.filename).name, "round": s["round"]+1, "approved": False, "template_checked": False, "template_errors": [], "report": None}
        file.save(p / s["source"])
    else: abort(400)
    save(p, s)
    return redirect(url_for("view", tenant=tenant, batch=batch))


@APP.route("/batch/<tenant>/<batch>/report", methods=["GET"])
def download(tenant, batch):
    legacy_guard(tenant)
    p = batch_dir(tenant, batch); s = state(p)
    if not s["report"]: abort(404)
    return send_attachment(p / s["report"], s.get("report_name", s["report"]))


@APP.route("/batch/<tenant>/<batch>/report/<int:round_no>", methods=["GET"])
def download_round(tenant, batch, round_no):
    legacy_guard(tenant)
    p = batch_dir(tenant, batch)
    current = state(p)
    if round_no == current["round"]: s = current
    else:
        history = p / f"round{round_no}_state.json"
        if not history.exists(): abort(404)
        s = json.loads(history.read_text(encoding="utf-8"))
    if not s.get("report"): abort(404)
    return send_attachment(p / s["report"], s.get("report_name", s["report"]))


ACCOUNTS = {
    "service": {"password": "demo123", "name": "客服 · 李明", "role": "service", "tenant": None},
    "client_alpha": {"password": "demo123", "name": "客户甲 · HR", "role": "client", "tenant": "client_alpha"},
    "client_beta": {"password": "demo123", "name": "客户乙 · HR", "role": "client", "tenant": "client_beta"},
}
NODES = [
    ("提交原始数据", "client"), ("客户审批确认", "client"),
    ("提供权限核验", "service"), ("模板整体检查", "service"),
    ("数据内容核查", "service"), ("报告审核与发送", "service"),
    ("客户反馈与修订", "client"), ("阶段关单", "service"),
]
PHASES = [("calendar", "月度算薪日历确认"), ("interface", "接口数据处理与核对"), ("offline", "线下数据收集与反馈"), ("import", "原始数据导入")]
PHASE_TASKS = {
    "calendar": [
        ("制作并发送算薪日历", "service", "客服确认本次算薪节点、提交截止日及交付方式，并将日历提供给客户。"),
        ("确认算薪日历", "client", "客户确认本项目的算薪日历与提交安排。"),
    ],
    "interface": [
        ("查询并分析接口报错", "service", "检查人事、考勤、薪资接口报错；无接口时记录不适用及依据。"),
        ("比对上游与薪资系统数据", "service", "比对客户提供的上游数据与薪资系统数据，记录差异或不适用原因。"),
        ("沟通并处理接口异常", "service", "记录重推、线下提供或其他处理结果，明确仍需客户处理的问题。"),
    ],
    "import": [
        ("制作导入模板", "service", "完成字段映射、格式转换、拆分合并、公式和编码转换。"),
        ("算薪前系统数据备份", "service", "保留导入前基线，用于人头数核对和回算核查。"),
        ("薪资系统准备与调整", "service", "确认薪资核算开关和特殊字段维护。"),
        ("上传薪资引擎", "service", "人工完成上传并记录业务系统中的结果；演示版不连接薪资引擎。"),
    ],
}
ACTION_LABELS = {"upload": "提交原始文件", "resubmit": "同轮补传文件", "return_upload": "退回客户重传", "return_permission": "权限核验退回", "return_check": "报告退回重核", "return_client": "关单退回客户", "approve": "确认客户审批", "permission": "确认提供权限", "inspect": "完成模板检查", "request_reupload": "退回客户重交", "check": "完成内容核查", "send": "确认反馈报告", "revise": "提交修订文件", "done": "确认本阶段无更新", "close": "确认关单"}
SYSTEM_NAMES = {"employee": "员工系统", "attendance": "考勤系统", "payroll": "薪资系统"}
API_KEYS = {"client_alpha": "demo-alpha-api-key", "client_beta": "demo-beta-api-key"}


def seeded_systems(tenant):
    prefix = "100" if tenant == "client_alpha" else "200"
    return {
        "employee": [{"employee_id": prefix + "001", "status": "Hire/Rehire"}, {"employee_id": prefix + "002", "status": "Hire/Rehire"}, {"employee_id": prefix + "003", "status": "Termination/Retirement"}],
        "attendance": [{"employee_id": prefix + "001", "days": 21}, {"employee_id": prefix + "002", "days": 20}, {"employee_id": prefix + "003", "days": 7}],
        "payroll": [{"employee_id": prefix + "001", "status": "Hire/Rehire"}, {"employee_id": prefix + "002", "status": "Termination/Retirement"}],
    }


def system_store(tenant):
    path = DATA / tenant / "systems.json"
    if path.exists(): return json.loads(path.read_text(encoding="utf-8"))
    return seeded_systems(tenant)


def compare_systems(sources):
    employee = {r["employee_id"]: r for r in sources["employee"]}
    payroll = {r["employee_id"]: r for r in sources["payroll"]}
    attendance = {r["employee_id"]: r for r in sources["attendance"]}
    issues = []
    for emp_id, record in employee.items():
        if emp_id not in payroll: issues.append(f"员工 {emp_id} 在员工系统存在，薪资系统缺失")
        elif record.get("status") != payroll[emp_id].get("status"): issues.append(f"员工 {emp_id} 的状态在员工系统与薪资系统不一致")
        if emp_id not in attendance: issues.append(f"员工 {emp_id} 在考勤系统缺失")
    for emp_id in payroll.keys() - employee.keys(): issues.append(f"员工 {emp_id} 在薪资系统存在，员工系统缺失")
    return issues


def now_local():
    return datetime.now(ZoneInfo("Asia/Shanghai")).strftime("%Y-%m-%d %H:%M")


def actor():
    account = session.get("account")
    return ACCOUNTS.get(account) if account else None


def portal_guard(tenant=None):
    a = actor()
    if not a: abort(401)
    if tenant and (tenant not in CONFIG or a["role"] == "client" and a["tenant"] != tenant): abort(403)
    return a


def legacy_guard(tenant):
    if portal_guard(tenant)["role"] != "service": abort(403)


def portal_state(p):
    return json.loads((p / "portal.json").read_text(encoding="utf-8"))


def portal_save(p, s):
    (p / "portal.json").write_text(json.dumps(s, ensure_ascii=False, indent=2), encoding="utf-8")


def audit_append(p, record):
    log = p / "audit.jsonl"
    previous = "0" * 64
    if log.exists():
        lines = log.read_text(encoding="utf-8").splitlines()
        if lines: previous = json.loads(lines[-1])["hash"]
    payload = {"previous_hash": previous, **record}
    digest = hashlib.sha256(json.dumps(payload, ensure_ascii=False, sort_keys=True).encode()).hexdigest()
    with log.open("a", encoding="utf-8") as f:
        f.write(json.dumps({**payload, "hash": digest}, ensure_ascii=False) + "\n")


def portal_batch(tenant, batch):
    if not re.fullmatch(r"[0-9a-f]{32}", batch): abort(404)
    p = DATA / tenant / batch
    if not (p / "portal.json").exists(): abort(404)
    return p


@APP.route("/portal/login", methods=["GET", "POST"])
def portal_login():
    error = None
    if request.method == "POST":
        username = request.form.get("username", "")
        a = ACCOUNTS.get(username)
        if a and request.form.get("password") == a["password"]:
            session.clear(); session["account"] = username
            target = request.args.get("next", "")
            if not target.startswith("/portal/") or "\\" in target or any(ord(ch) < 32 for ch in target):
                target = url_for("portal_home")
            elif a["role"] == "client" and target.split("/")[2] in CONFIG and target.split("/")[2] != a["tenant"]:
                target = url_for("portal_home")
            return redirect(target)
        error = "账号或密码不正确"
    return render_template("portal_login.html", accounts=ACCOUNTS, error=error)


@APP.route("/portal/logout", methods=["POST"])
def portal_logout():
    session.clear()
    return redirect(url_for("portal_login"))


@APP.route("/portal", methods=["GET"])
def portal_home():
    a = actor()
    if not a: return redirect(url_for("portal_login"))
    tenant = request.args.get("tenant") or a["tenant"] or "client_alpha"
    portal_guard(tenant)
    batches = []
    folder = DATA / tenant
    if folder.exists():
        for p in folder.iterdir():
            if (p / "portal.json").exists():
                item = {"id": p.name, **portal_state(p)}
                item["created_order"] = item.get("created_at_epoch") or getattr(p.stat(), "st_birthtime", p.stat().st_ctime) * 1_000_000_000
                read_at = item.get("reads", {}).get(session["account"], 0)
                item["unread"] = sum(1 for i, m in enumerate(item["messages"], 1) if i > read_at and m.get("role") != a["role"] and m.get("visibility", "public") == "public")
                batches.append(item)
    inbox = []
    ai_projects = []
    visible_tenants = CONFIG if a["role"] == "service" else [a["tenant"]]
    for tid in visible_tenants:
        for state_file in (DATA / tid).glob("*/portal.json"):
            item = portal_state(state_file.parent)
            ai_projects.append({"tenant": tid, "id": state_file.parent.name, "title": item["title"], "period": item["period"]})
            read_at = item.get("reads", {}).get(session["account"], 0)
            unread = [m for i, m in enumerate(item.get("messages", []), 1)
                      if i > read_at and m.get("role") != a["role"]
                      and m.get("visibility", "public") == "public"]
            if unread:
                inbox.append({"tenant": tid, "batch": state_file.parent.name,
                              "title": item["title"], "count": len(unread), "latest": unread[-1]})
    inbox.sort(key=lambda item: item["latest"].get("time", ""), reverse=True)
    unread_total = sum(item["count"] for item in inbox)
    batches.sort(key=lambda item: (item["created_order"], item["id"]), reverse=True)
    return render_template("portal.html", actor=a, config=CONFIG, tenant=tenant, batch=None, s=None, batches=batches, nodes=NODES, inbox=inbox, unread_total=unread_total, ai_projects=ai_projects)


@APP.route("/portal/create", methods=["POST"])
def portal_create():
    a = portal_guard()
    tenant = a["tenant"] if a["role"] == "client" else request.form.get("tenant")
    portal_guard(tenant)
    period = request.form.get("period", "").strip()
    title = request.form.get("title", "").strip()
    if not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", period) or not title or len(title) > 80: abort(400)
    batch = uuid.uuid4().hex
    p = DATA / tenant / batch; p.mkdir(parents=True)
    portal_save(p, {"tenant": tenant, "period": period, "title": title, "created_at": now_local(), "created_at_epoch": time.time_ns(), "phase": "calendar", "phase_task": 0, "phase_notes": {}, "step": 1, "round": 1, "closed": False, "source": None, "original_name": None, "approved": False, "template_checked": False, "template_errors": [], "report": None, "messages": [], "events": [], "history": [], "client_done": False})
    return redirect(url_for("portal_view", tenant=tenant, batch=batch))


@APP.route("/portal/<tenant>/<batch>", methods=["GET"])
def portal_view(tenant, batch):
    a = portal_guard(tenant); p = portal_batch(tenant, batch); s = portal_state(p)
    view_phase = request.args.get("phase", s.get("phase", "offline"))
    if view_phase not in dict(PHASES): view_phase = s.get("phase", "offline")
    view_task = request.args.get("task", type=int)
    task_count = len(PHASE_TASKS[view_phase]) if view_phase in PHASE_TASKS else len(NODES)
    if view_task is not None and not 0 <= view_task < task_count: view_task = None
    s.setdefault("reads", {})[session["account"]] = len(s["messages"])
    portal_save(p, s)
    if s.get("phase") in PHASE_TASKS:
        if view_task is None and view_phase == s["phase"]: view_task = s["phase_task"]
        sidebar_tasks = PHASE_TASKS.get(view_phase) or [(name, owner, "") for name, owner in NODES]
        return render_template("phase.html", actor=a, config=CONFIG, tenant=tenant, batch=batch, s=s, phases=PHASES, tasks=PHASE_TASKS[s["phase"]], sidebar_tasks=sidebar_tasks, all_tasks=PHASE_TASKS, nodes=NODES, view_phase=view_phase, view_task=view_task)
    tab = request.args.get("tab", type=int) or s["step"]
    if tab < 1 or tab > 8: tab = s["step"]
    if view_phase == "offline": view_task = tab - 1
    return render_template("portal.html", actor=a, config=CONFIG, tenant=tenant, batch=batch, s=s, batches=[], nodes=NODES, tab=tab, phases=PHASES, all_tasks=PHASE_TASKS, view_phase=view_phase, view_task=view_task)


@APP.route("/portal/<tenant>/<batch>/message", methods=["POST"])
def portal_message(tenant, batch):
    a = portal_guard(tenant); p = portal_batch(tenant, batch); s = portal_state(p)
    body = request.form.get("body", "").strip()
    visibility = request.form.get("visibility", "public")
    if visibility not in ("public", "internal") or visibility == "internal" and a["role"] != "service": abort(403)
    if body:
        message = {"by": a["name"], "role": a["role"], "text": body[:1000], "round": s["round"], "time": now_local(), "visibility": visibility}
        s["messages"].append(message)
        audit_append(p, {"type": "message", **message})
        portal_save(p, s)
    return redirect(url_for("portal_view", tenant=tenant, batch=batch))


SKILLS = {
    "upload": ("collect", "原始数据收集"), "approve": ("approval", "客户审批确认"),
    "permission": ("authorize", "提供权限确认"), "inspect": ("template", "模板整体校验"),
    "check": ("validate", "10项内容核查与报告生成"), "send": ("feedback", "人工审核并反馈"),
    "revise": ("revision", "修订收件与重开核查"), "done": ("confirmation", "客户无更新确认"),
    "close": ("closure", "客服处理确认"), "request_reupload": ("return", "模板退回")}
SKILLS.update({"resubmit": ("collect", "同轮补传"), "return_upload": ("return", "审批退回"), "return_permission": ("return", "权限退回"), "return_check": ("return", "重核退回"), "return_client": ("return", "关单退回")})


@APP.route("/portal/ai", methods=["POST"])
def portal_home_ai():
    import llm_service
    a = portal_guard()
    if request.headers.get("X-Requested-With") != "payroll-ai": abort(403)
    payload = request.get_json(silent=True) or {}
    if payload.get("task") != "reply":
        return jsonify(error="请先选择项目，再分析报告或生成反馈草稿。"), 400
    question = str(payload.get("reply", "")).strip()
    if not question or len(question) > 2000:
        return jsonify(error="请输入2000字以内的问题或脱敏沟通摘要。"), 400
    context = {"requester_role": a["role"], "scope": "通用咨询，未选择项目，不可推断任何实际项目数据", "reply_summary": re.sub(r"[0-9]{6,}[0-9Xx]?", "[号码已隐藏]", question)}
    try:
        answer, model = llm_service.complete(context, "reply")
    except (ValueError, OSError) as exc:
        return jsonify(error=str(exc) if isinstance(exc, ValueError) else "无法读取模型配置。"), 502
    return jsonify(answer=answer, model=model, round=None)


@APP.route("/portal/<tenant>/<batch>/ai", methods=["POST"])
def portal_ai(tenant, batch):
    import llm_service
    a = portal_guard(tenant)
    if request.headers.get("X-Requested-With") != "payroll-ai": abort(403)
    p = portal_batch(tenant, batch); s = portal_state(p)
    payload = request.get_json(silent=True) or {}
    task = payload.get("task")
    if task not in ("guide", "explain", "draft", "reply", "node", "chat"): abort(400)
    context = {"project": s["title"], "period": s["period"], "round": s["round"], "phase": s.get("phase"), "findings": [], "requester_role": a["role"], "draft_recipient": "客户" if a["role"] == "service" else "客服"}
    context["closed"] = s.get("closed", False)
    phase = s.get("phase", "offline")
    if phase in PHASE_TASKS:
        task_info = PHASE_TASKS[phase][s.get("phase_task", 0)]
        context["current_node"] = task_info[0]
        context["responsible_role"] = task_info[1]
    else:
        context["current_node"] = NODES[s["step"] - 1][0]
        context["responsible_role"] = NODES[s["step"] - 1][1]
    context["waiting_for_requester"] = context["responsible_role"] != a["role"]
    context["template_errors"] = s.get("template_errors", [])
    context["integration_issues"] = (s.get("integration_issues") or [])[:20]
    context["integration_issue_count"] = len((s.get("integration_snapshot") or {}).get("issues", []))
    context["submitted_file"] = bool(s.get("source"))
    report_visible = a["role"] == "service" or s["step"] >= 7
    context["finding_items"] = s.get("finding_items", 0) if report_visible else None
    if a["role"] == "client" and task == "explain" and not report_visible:
        return jsonify(error="报告尚未由客服确认反馈，开放后即可使用；现在可以分析沟通摘要。"), 403
    if task == "node":
        try:
            node_round = int(payload.get("node_round"))
            node_index = int(payload.get("node_index"))
        except (TypeError, ValueError): abort(400)
        runs = [run for run in s.get("skill_runs", []) if run.get("round") == node_round]
        if node_index < 0 or node_index >= len(runs): abort(404)
        run = runs[node_index]
        if a["role"] == "client" and not report_visible and run.get("id") in ("validate", "feedback"):
            return jsonify(error="该节点报告尚未向客户开放。"), 403
        context["historical_node"] = {key: run.get(key) for key in ("name", "id", "input", "output", "status", "time", "actor", "round")}
        context["findings"] = []
    if s.get("report") and report_visible and task != "node":
        wb = load_workbook(p / s["report"], read_only=True, data_only=True)
        try:
            for row in wb[SHEET].iter_rows(min_row=4, max_col=1):
                if row[0].value: context["findings"].append({"row": row[0].row, "issue": str(row[0].value)})
        finally: wb.close()
    elif task == "explain":
        return jsonify(error="请先完成本轮内容核查，再使用智能解释或反馈草稿。"), 400
    context["finding_rows"] = len(context["findings"])
    context["findings"] = context["findings"][:100]
    context["truncated"] = context["finding_rows"] > 100
    if task == "reply":
        reply = str(payload.get("reply", "")).strip()
        if not reply or len(reply) > 2000: return jsonify(error="请输入2000字以内、去除个人信息的客户回复摘要。"), 400
        context["reply_summary"] = re.sub(r"[0-9]{6,}[0-9Xx]?", "[号码已隐藏]", reply)
    if task == "chat":
        question = str(payload.get("question", "")).strip()
        history = payload.get("history", [])
        if not question or len(question) > 1000 or not isinstance(history, list) or len(history) > 8:
            return jsonify(error="请输入1000字以内的问题；对话记录最多保留8条。"), 400
        if any(not isinstance(item, dict) or item.get("role") not in ("user", "assistant") or not isinstance(item.get("text"), str) or len(item["text"]) > 800 for item in history): abort(400)
        hide_numbers = lambda value: re.sub(r"[0-9]{6,}[0-9Xx]?", "[号码已隐藏]", value)
        context["question"] = hide_numbers(question)
        context["chat_history"] = [{"role": item["role"], "text": hide_numbers(item["text"])} for item in history]
    try:
        answer, model = llm_service.complete(context, task)
    except (ValueError, OSError) as exc:
        return jsonify(error=str(exc) if isinstance(exc, ValueError) else "无法读取模型配置。"), 502
    audit_append(p, {"type": "ai", "task": task, "model": model, "round": s["round"], "actor": a["name"], "time": now_local(), "status": "generated", "input_hash": hashlib.sha256(json.dumps(context, sort_keys=True).encode()).hexdigest()})
    return jsonify(answer=answer, model=model, round=s["round"])


@APP.route("/solution")
def solution():
    return render_template("solution.html")


@APP.route("/portal/<tenant>/<batch>/act", methods=["POST"])
def portal_act(tenant, batch):
    a = portal_guard(tenant); p = portal_batch(tenant, batch); s = portal_state(p)
    if s.get("phase", "offline") != "offline": abort(409)
    step = s["step"]
    message_count = len(s["messages"])
    if s["closed"] or a["role"] != NODES[step-1][1]: abort(403)
    action = request.form.get("action")
    reason = request.form.get("reason", "").strip()
    if action in ("return_upload", "return_permission", "return_check", "return_client") and (not reason or len(reason) > 500): abort(400)
    def remember_current_submission():
        if s.get("source") and not s.get("submissions"):
            s["submissions"] = [{"round": s["round"], "version": 1, "stored": s["source"], "original": s["original_name"], "actor": "历史提交", "time": s.get("created_at", "")}]
    def save_submission(file):
        if not file or not file.filename.lower().endswith(".xlsx"): abort(400)
        version = 1 + sum(item["round"] == s["round"] for item in s.get("submissions", []))
        stored = f"round{s['round']}_v{version}_{uuid.uuid4().hex[:8]}.xlsx"
        file.save(p / stored)
        s["source"], s["original_name"] = stored, Path(file.filename).name
        s.setdefault("submissions", []).append({"round": s["round"], "version": version, "stored": stored, "original": s["original_name"], "actor": a["name"], "time": now_local()})
    if step == 1 and action == "upload":
        remember_current_submission(); save_submission(request.files.get("file")); s["step"] = 2
    elif step == 2 and action == "resubmit":
        remember_current_submission(); save_submission(request.files.get("file"))
        s.update({"approved": False, "template_checked": False, "template_errors": [], "report": None, "report_name": None})
    elif step == 2 and action == "return_upload":
        s.update({"step": 1, "approved": False})
    elif step == 2 and action == "approve" and request.form.get("confirmed") == "on":
        s["approved"] = True; s["step"] = 3
    elif step == 3 and action == "return_permission":
        s.update({"step": 1, "approved": False, "template_checked": False, "template_errors": [], "report": None})
    elif step == 3 and action == "permission" and request.form.get("confirmed") == "on": s["step"] = 4
    elif step == 4 and action == "inspect":
        s["template_errors"] = inspect(p, s); s["template_checked"] = True
        if not s["template_errors"]: s["step"] = 5
    elif step == 4 and action == "request_reupload" and s["template_errors"]:
        s["messages"].append({"by": a["name"], "role": "service", "text": "模板检查未通过：" + "；".join(s["template_errors"]) + "。请重新提交文件。", "round": s["round"], "time": now_local()})
        s.update({"step": 1, "approved": False, "template_checked": False, "template_errors": [], "report": None})
    elif step == 5 and action == "check": report(p, s); s["step"] = 6
    elif step == 6 and action == "return_check":
        s.update({"step": 5, "report": None, "report_name": None})
    elif step == 6 and action == "send" and request.form.get("confirmed") == "on":
        s["messages"].append({"by": a["name"], "role": "service", "text": f"本轮核查发现 {s.get('finding_rows', 0)} 行、{s.get('finding_items', 0)} 项需确认，请查看可疑数据报告并反馈。", "round": s["round"], "time": now_local(), "attachment": "report"})
        s["step"] = 7
    elif step == 7 and action == "revise":
        f = request.files.get("file")
        if not f or not f.filename.lower().endswith(".xlsx"): abort(400)
        remember_current_submission()
        s["history"].append({k: s.get(k) for k in ("round", "source", "original_name", "report", "report_name", "finding_rows", "finding_items", "template_errors")})
        s["round"] += 1; save_submission(f)
        s["messages"].append({"by": a["name"], "role": "client", "text": "已提交修订文件，进入新一轮核查。", "round": s["round"], "time": now_local(), "attachment": "source"})
        s.update({"step": 2, "approved": False, "template_checked": False, "template_errors": [], "report": None, "report_name": None, "client_done": False})
    elif step == 7 and action == "done" and request.form.get("confirmed") == "on":
        s["client_done"] = True; s["step"] = 8
        s["messages"].append({"by": a["name"], "role": "client", "text": "确认本阶段无数据更新，请客服复核并关单。", "round": s["round"], "time": now_local()})
    elif step == 8 and action == "close" and request.form.get("confirmed") == "on":
        note = request.form.get("resolution", "").strip()
        if s.get("finding_rows", 0) and not note: abort(400)
        s["resolution"] = note[:1000]
        s["phase"] = "import"; s["phase_task"] = 0
    elif step == 8 and action == "return_client":
        s.update({"step": 7, "client_done": False})
    else: abort(400)
    if reason:
        s["messages"].append({"by": a["name"], "role": a["role"], "text": f"{ACTION_LABELS[action]}：{reason}", "round": s["round"], "time": now_local(), "visibility": "public"})
    event = {"step": step, "actor": a["name"], "action": action, "label": ACTION_LABELS[action], "round": s["round"], "time": now_local(), "file": s.get("original_name") if action in ("upload", "resubmit", "revise") else None, "note": reason}
    skill_id, skill_name = SKILLS[action]
    run = {"id": skill_id, "name": skill_name, "version": "1.0", "round": s["round"],
           "actor": a["name"], "time": now_local(), "input": s.get("original_name") or "人工确认",
           "status": "退回" if action.startswith("return_") or action == "request_reupload" else "待修正" if action == "inspect" and s["template_errors"] else "完成",
           "output": ("；".join(s["template_errors"]) or "模板通过") if action == "inspect" else
                     f"{s['finding_rows']}行 / {s['finding_items']}项疑点；{s['report_name']}" if action == "check" else
                     f"{ACTION_LABELS[action]}：{reason}" if reason else ACTION_LABELS[action]}
    s.setdefault("skill_runs", []).append(run)
    audit_append(p, {"type": "skill", **run})
    s["events"].append(event)
    for message in s["messages"][message_count:]: audit_append(p, {"type": "message", **message})
    audit_append(p, {"type": "workflow", **event})
    portal_save(p, s)
    return redirect(url_for("portal_view", tenant=tenant, batch=batch))


@APP.route("/portal/<tenant>/<batch>/phase/act", methods=["POST"])
def portal_phase_act(tenant, batch):
    a = portal_guard(tenant); p = portal_batch(tenant, batch); s = portal_state(p)
    phase = s.get("phase")
    if phase not in PHASE_TASKS or s["closed"]: abort(409)
    index = s["phase_task"]
    if index >= len(PHASE_TASKS[phase]): abort(409)
    title, owner, _ = PHASE_TASKS[phase][index]
    if a["role"] != owner: abort(403)
    note = request.form.get("note", "").strip()
    if not note or len(note) > 1000: abort(400)
    if phase == "interface" and index in (0, 1) and not s.get("integration_snapshot") and request.form.get("not_applicable") != "on": abort(400)
    if phase == "interface" and request.form.get("not_applicable") == "on": s["integration_not_applicable"] = True
    task_key = f"{phase}:{index}"
    s.setdefault("phase_notes", {})[task_key] = note
    file = request.files.get("file")
    original_name = None
    if file and file.filename:
        original_name = Path(file.filename).name
        if Path(original_name).suffix.lower() not in (".xlsx", ".csv", ".pdf"): abort(400)
        stored_name = f"phase_{phase}_{index}_{uuid.uuid4().hex[:8]}{Path(original_name).suffix.lower()}"
        file.save(p / stored_name)
        s.setdefault("phase_files", {})[task_key] = {"stored": stored_name, "original": original_name}
    event = {"phase": phase, "phase_task": index, "actor": a["name"], "label": title, "note": note, "time": now_local(), "file": original_name}
    s["events"].append(event)
    audit_append(p, {"type": "workflow", **event})
    message = {"by": a["name"], "role": a["role"], "text": f"{title}：{note}", "round": s["round"], "time": now_local(), "visibility": "public"}
    if original_name: message.update({"attachment": "phase", "phase": phase, "task": index, "attachment_name": original_name})
    s["messages"].append(message)
    audit_append(p, {"type": "message", **message})
    if index + 1 < len(PHASE_TASKS[phase]): s["phase_task"] += 1
    elif phase == "calendar": s["phase"] = "interface"; s["phase_task"] = 0
    elif phase == "interface": s["phase"] = "offline"; s["phase_task"] = 0
    elif phase == "import": s["closed"] = True
    portal_save(p, s)
    return redirect(url_for("portal_view", tenant=tenant, batch=batch))


@APP.route("/portal/<tenant>/<batch>/phase/file/<phase>/<int:index>", methods=["GET"])
def portal_phase_file(tenant, batch, phase, index):
    portal_guard(tenant); p = portal_batch(tenant, batch); s = portal_state(p)
    record = s.get("phase_files", {}).get(f"{phase}:{index}")
    if not record: abort(404)
    return send_attachment(p / record["stored"], record["original"])


@APP.route("/portal/<tenant>/<batch>/phase/fetch", methods=["POST"])
def portal_phase_fetch(tenant, batch):
    a = portal_guard(tenant); p = portal_batch(tenant, batch); s = portal_state(p)
    if a["role"] != "service" or s.get("phase") != "interface" or s["closed"]: abort(403)
    sources = system_store(tenant)
    snapshot = {"fetched_at": now_local(), "sources": sources, "issues": compare_systems(sources), "source_type": "mock_api"}
    s["integration_snapshot"] = snapshot
    message = {"by": a["name"], "role": "service", "text": f"已从模拟员工系统、考勤系统和薪资系统拉取数据，识别 {len(snapshot['issues'])} 项跨系统差异。详情可在接口处理阶段回看。", "round": s["round"], "time": now_local(), "visibility": "public"}
    s["messages"].append(message)
    audit_append(p, {"type": "message", **message})
    event = {"phase": "interface", "actor": a["name"], "label": "从模拟员工、考勤和薪资 API 拉取数据", "time": now_local(), "issue_count": len(snapshot["issues"])}
    s["events"].append(event)
    audit_append(p, {"type": "integration", **event})
    portal_save(p, s)
    return redirect(url_for("portal_view", tenant=tenant, batch=batch))


@APP.route("/portal/<tenant>/<batch>/phase/simulate", methods=["POST"])
def portal_phase_simulate(tenant, batch):
    a = portal_guard(tenant); p = portal_batch(tenant, batch); s = portal_state(p)
    phase, index = s.get("phase"), s.get("phase_task", 0)
    if a["role"] != "service" or s.get("closed") or phase not in ("calendar", "interface", "import") or phase == "calendar" and index != 0: abort(403)
    descriptions = {("calendar", 0): "生成月度日历草案", ("interface", 1): "运行跨系统差异比对", ("interface", 2): "模拟接口异常重推", ("import", 0): "生成导入字段映射预览", ("import", 1): "建立算薪前数据备份记录", ("import", 2): "检查薪资系统准备状态", ("import", 3): "模拟上传薪资引擎"}
    operation = descriptions.get((phase, index))
    if not operation: abort(409)
    if phase == "interface" and not s.get("integration_snapshot"): abort(409)
    scope = request.form.get("scope", "").strip()
    if not scope or len(scope) > 200: abort(400)
    snapshot = s.get("integration_snapshot") or {}
    employee_count = len(snapshot.get("sources", {}).get("employee", []))
    result = {"operation": operation, "scope": scope, "period": s["period"], "time": now_local(), "mock": True,
              "details": {("calendar", 0): "已生成本月节点安排草案；实际日期与发送渠道须由客服确认。", ("interface", 1): f"已比对本项目取数快照，识别 {len(snapshot.get('issues', []))} 项差异；请核对差异清单。", ("interface", 2): "已生成模拟重推请求；差异不会自动消失，需记录客户确认与处理结果。", ("import", 0): "已建立字段映射预览；需核对目标系统模板和编码。", ("import", 1): f"已生成本项目备份记录；模拟员工数 {employee_count}，未连接真实系统。", ("import", 2): "已返回模拟准备检查结果；实际开关与特殊字段须到业务系统确认。", ("import", 3): "模拟接口返回接收成功；真实薪资引擎未收到数据。"}[(phase, index)]}
    key = f"{phase}:{index}"
    s.setdefault("simulations", {})[key] = result
    event = {"phase": phase, "phase_task": index, "actor": a["name"], "label": operation, "note": result["details"], "time": result["time"], "mock": True}
    s["events"].append(event)
    audit_append(p, {"type": "mock_operation", **event})
    portal_save(p, s)
    return redirect(url_for("portal_view", tenant=tenant, batch=batch))


@APP.route("/portal/<tenant>/<batch>/integration/snapshot", methods=["GET"])
def portal_integration_snapshot(tenant, batch):
    portal_guard(tenant); p = portal_batch(tenant, batch); s = portal_state(p)
    if not s.get("integration_snapshot"): abort(404)
    payload = json.dumps(s["integration_snapshot"], ensure_ascii=False, indent=2)
    return APP.response_class(payload, mimetype="application/json", headers={"Content-Disposition": f"attachment; filename={batch}_integration_snapshot.json"})


@APP.route("/api/demo/v1/tenants/<tenant>/systems/<system>", methods=["GET", "POST"])
def demo_system_api(tenant, system):
    if tenant not in CONFIG or system not in SYSTEM_NAMES: abort(404)
    supplied = request.headers.get("X-Demo-API-Key", "")
    if not secrets.compare_digest(supplied, API_KEYS[tenant]): abort(403)
    if request.method == "POST":
        payload = request.get_json(silent=True)
        records = payload.get("records") if isinstance(payload, dict) else None
        if not isinstance(records, list) or len(records) > 100 or any(not isinstance(r, dict) or not re.fullmatch(r"\d{6}", str(r.get("employee_id", ""))) for r in records): abort(400)
        folder = DATA / tenant; folder.mkdir(exist_ok=True)
        sources = system_store(tenant); sources[system] = records
        (folder / "systems.json").write_text(json.dumps(sources, ensure_ascii=False, indent=2), encoding="utf-8")
    records = system_store(tenant)[system]
    return jsonify({"tenant": tenant, "system": system, "system_name": SYSTEM_NAMES[system], "mock": True, "records": records})


@APP.route("/portal/<tenant>/<batch>/phase/<phase>/history", methods=["GET"])
def portal_phase_history(tenant, batch, phase):
    a = portal_guard(tenant); p = portal_batch(tenant, batch); s = portal_state(p)
    keys = [key for key, _ in PHASES]
    if phase not in keys: abort(404)
    tasks = PHASE_TASKS.get(phase) or [(name, owner, "在本项目中完成该节点并保留处理记录。") for name, owner in NODES]
    current_index = keys.index(s.get("phase", "offline"))
    status = "已完成" if keys.index(phase) < current_index else "进行中" if keys.index(phase) == current_index else "待开始"
    if not s.get("phase") and phase != "offline": status = "旧版未记录"
    notes = dict(s.get("phase_notes", {}))
    if phase == "offline":
        for event in s.get("events", []):
            if "step" in event:
                key = f"offline:{event['step'] - 1}"
                entry = f"第{event.get('round', 1)}轮 · {event.get('actor', '')} · {event.get('label') or event.get('action', '')}"
                notes[key] = (notes.get(key, "") + "；" + entry).strip("；")
    return render_template("phase_history.html", actor=a, config=CONFIG, tenant=tenant, batch=batch, s=s, phase=phase, phase_name=dict(PHASES)[phase], tasks=tasks, notes=notes, status=status)


@APP.route("/portal/<tenant>/<batch>/file/<kind>", methods=["GET"])
def portal_file(tenant, batch, kind):
    a = portal_guard(tenant); p = portal_batch(tenant, batch); s = portal_state(p)
    round_no = request.args.get("round", type=int) or s["round"]
    record = s if round_no == s["round"] else next((h for h in s["history"] if h["round"] == round_no), None)
    if not record: abort(404)
    if kind == "source": filename, display = record.get("source"), record.get("original_name")
    elif kind == "report": filename, display = record.get("report"), record.get("report_name") or record.get("report")
    else: abort(404)
    if kind == "report" and a["role"] == "client" and round_no == s["round"] and s["step"] < 7: abort(403)
    if not filename: abort(404)
    return send_attachment(p / filename, display)


@APP.route("/portal/<tenant>/<batch>/submission/<int:index>", methods=["GET"])
def portal_submission(tenant, batch, index):
    portal_guard(tenant); p = portal_batch(tenant, batch); s = portal_state(p)
    submissions = s.get("submissions", [])
    if index < 0 or index >= len(submissions): abort(404)
    item = submissions[index]
    return send_attachment(p / item["stored"], item["original"])


@APP.route("/portal/<tenant>/<batch>/audit", methods=["GET"])
def portal_audit(tenant, batch):
    if portal_guard(tenant)["role"] != "service": abort(403)
    p = portal_batch(tenant, batch)
    log = p / "audit.jsonl"
    if not log.exists(): abort(404)
    return send_attachment(log, f"{batch}_audit.jsonl")


if IS_VERCEL:
    from demo_seed import seed_demo_projects
    seed_demo_projects(DATA, HEADERS, LABELS, report, portal_save, audit_append)


if __name__ == "__main__": APP.run(host="127.0.0.1", port=int(os.environ.get("PORT", "8501")), debug=False)
