"""Create entirely fictional, disposable projects for the public Vercel demo."""

from pathlib import Path

from openpyxl import Workbook


DEMO_TIME = "2026-12-08 10:00"


def _state(tenant, title, phase, phase_task=0, step=1):
    return {
        "tenant": tenant, "period": "2026-12", "title": title,
        "created_at": DEMO_TIME, "created_at_epoch": 1796724000000000000,
        "phase": phase, "phase_task": phase_task, "phase_notes": {},
        "step": step, "round": 1, "closed": False,
        "source": None, "original_name": None, "approved": False,
        "template_checked": False, "template_errors": [], "report": None,
        "messages": [], "events": [], "history": [], "skill_runs": [],
        "client_done": False, "finding_rows": 0, "finding_items": 0,
    }


def _event(step, actor, label, action, phase="offline", phase_task=None):
    record = {"step": step, "actor": actor, "label": label, "action": action,
              "round": 1, "time": DEMO_TIME, "phase": phase}
    if phase_task is not None:
        record["phase_task"] = phase_task
    return record


def _workbook(path, headers, labels):
    book = Workbook()
    sheet = book.active
    sheet.title = "新进离职员工"
    sheet.append(headers)
    sheet.append(labels)
    sheet.append([None] * 13)
    # Obvious fake identifiers; no real identity or payroll information.
    sheet.append(["DEMO", "2026-12-01", "900001", "测试员工甲", "Demo A",
                  "演示公司", "D001", "Hire/Rehire", "F", "PASSPORT",
                  "DEMO-PASSPORT-001", "CN", "虚构样例"])
    sheet.append(["DEMO", "2026-12-01", None, "测试员工乙", "Demo B",
                  "演示公司", None, "Hire/Rehire", "F", "PASSPORT",
                  "DEMO-PASSPORT-002", "CN", "故意留空工号和成本中心"])
    dictionary = book.create_sheet("数据字典")
    dictionary.append(["国籍", "所属公司", "员工状态", "性别", "备注", "证照类型"])
    dictionary.append(["CN", "演示公司", "Hire/Rehire", "F", "虚构样例", "PASSPORT"])
    book.save(path)


def seed_demo_projects(data, headers, labels, report, portal_save, audit_append):
    """Seed only a fresh Vercel scratch directory; never overwrite visitor work."""
    marker = data / ".fictional_demo_seed_v1"
    if marker.exists():
        return

    calendar_dir = data / "client_alpha" / ("1" * 32)
    calendar_dir.mkdir(parents=True, exist_ok=True)
    if not (calendar_dir / "portal.json").exists():
        state = _state("client_alpha", "模拟项目 · 日历确认中", "calendar", phase_task=1)
        state["phase_notes"]["calendar:0"] = "已生成并向客户发送演示算薪日历"
        state["events"].append(_event(1, "客服 · 李明", "制作并发送算薪日历", "calendar", "calendar", 0))
        state["messages"].append({"by": "客服 · 李明", "role": "service",
                                  "text": "演示日历已准备好，请客户确认提交安排。", "round": 1,
                                  "time": DEMO_TIME, "visibility": "public"})
        portal_save(calendar_dir, state)
        for event in state["events"]:
            audit_append(calendar_dir, {"type": "workflow", **event})

    review_dir = data / "client_alpha" / ("2" * 32)
    review_dir.mkdir(parents=True, exist_ok=True)
    if not (review_dir / "portal.json").exists():
        state = _state("client_alpha", "模拟项目 · 核查报告待反馈", "offline", step=6)
        state["created_at_epoch"] += 1
        state["phase_notes"] = {
            "calendar:0": "已发送演示日历", "calendar:1": "客户已确认演示日历",
            "interface:0": "模拟接口返回正常", "interface:1": "已完成模拟差异核对",
            "interface:2": "差异处理已登记",
        }
        state["source"] = "round1_demo.xlsx"
        state["original_name"] = "模拟员工数据.xlsx"
        state["approved"] = True
        state["template_checked"] = True
        state["integration_snapshot"] = {
            "fetched_at": DEMO_TIME, "source_type": "mock_api",
            "sources": {"employee": [{"employee_id": "900001", "status": "Hire/Rehire"}],
                        "attendance": [{"employee_id": "900001", "days": 20}],
                        "payroll": [{"employee_id": "900001", "status": "Hire/Rehire"}]},
            "issues": [],
        }
        _workbook(review_dir / state["source"], headers, labels)
        report(review_dir, state)
        actions = [
            (1, "客户甲 · HR", "提交原始文件", "upload", "collect", "原始数据收集"),
            (2, "客户甲 · HR", "确认客户审批", "approve", "approval", "客户审批确认"),
            (3, "客服 · 李明", "确认提供权限", "permission", "authorize", "提供权限确认"),
            (4, "客服 · 李明", "完成模板检查", "inspect", "template", "模板整体校验"),
            (5, "客服 · 李明", "完成内容核查", "check", "validate", "内容核查与报告生成"),
        ]
        for step, actor, label, action, skill_id, skill_name in actions:
            state["events"].append(_event(step, actor, label, action))
            state["skill_runs"].append({"id": skill_id, "name": skill_name,
                                        "version": "1.0", "round": 1, "actor": actor,
                                        "time": DEMO_TIME, "input": "模拟员工数据.xlsx",
                                        "output": label if step != 5 else f"{state['finding_rows']}行 / {state['finding_items']}项疑点",
                                        "status": "完成"})
        state["messages"].append({"by": "客户甲 · HR", "role": "client",
                                  "text": "已提交完全虚构的测试员工文件。", "round": 1,
                                  "time": DEMO_TIME, "visibility": "public"})
        portal_save(review_dir, state)
        for event in state["events"]:
            audit_append(review_dir, {"type": "workflow", **event})

    interface_dir = data / "client_beta" / ("3" * 32)
    interface_dir.mkdir(parents=True, exist_ok=True)
    if not (interface_dir / "portal.json").exists():
        state = _state("client_beta", "模拟项目 · 接口核对中", "interface", phase_task=1)
        state["phase_notes"] = {
            "calendar:0": "已发送演示日历", "calendar:1": "客户已确认演示日历",
            "interface:0": "已拉取模拟系统数据，发现一项状态差异",
        }
        state["integration_snapshot"] = {
            "fetched_at": DEMO_TIME, "source_type": "mock_api",
            "sources": {"employee": [{"employee_id": "900002", "status": "Hire/Rehire"}],
                        "attendance": [{"employee_id": "900002", "days": 19}],
                        "payroll": [{"employee_id": "900002", "status": "Termination/Retirement"}]},
            "issues": [{"employee_id": "900002", "type": "状态差异",
                        "detail": "演示数据：员工系统与薪资系统状态不同"}],
        }
        state["events"].append(_event(1, "客服 · 李明", "查询并分析接口报错", "interface", "interface", 0))
        state["messages"].append({"by": "客服 · 李明", "role": "service",
                                  "text": "模拟接口识别一项状态差异，等待人工核对。", "round": 1,
                                  "time": DEMO_TIME, "visibility": "public"})
        portal_save(interface_dir, state)
        for event in state["events"]:
            audit_append(interface_dir, {"type": "workflow", **event})

    marker.touch()
