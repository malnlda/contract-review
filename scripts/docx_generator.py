"""
Word Track Changes 生成器
基于 python-docx 实现，将审核结果写入 Word 文档（Track Changes + Comments）。

依赖：python-docx >= 1.0（pip install python-docx）
"""

import copy
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

RISK_LEVEL_MAP = {
    "致命风险": "P0",
    "重要风险": "P1",
    "一般风险": "P2",
    "轻微瑕疵": "P3",
}

RISK_COLOR_MAP = {
    "致命风险": RGBColor(0xC0, 0x00, 0x00),   # 深红
    "重要风险": RGBColor(0xFF, 0x66, 0x00),   # 橙红
    "一般风险": RGBColor(0xFF, 0xC0, 0x00),   # 黄
    "轻微瑕疵": RGBColor(0x00, 0x70, 0xC0),   # 蓝
}


def _make_del_run(text: str, author: str, date_str: str, rpr_elem=None) -> OxmlElement:
    """构造 <w:del> 删除标记元素"""
    del_elem = OxmlElement("w:del")
    del_elem.set(qn("w:id"), "1")
    del_elem.set(qn("w:author"), author)
    del_elem.set(qn("w:date"), date_str)

    r = OxmlElement("w:r")
    if rpr_elem is not None:
        r.append(copy.deepcopy(rpr_elem))
    del_text = OxmlElement("w:delText")
    del_text.set(qn("xml:space"), "preserve")
    del_text.text = text
    r.append(del_text)
    del_elem.append(r)
    return del_elem


def _make_ins_run(text: str, author: str, date_str: str, rpr_elem=None) -> OxmlElement:
    """构造 <w:ins> 插入标记元素"""
    ins_elem = OxmlElement("w:ins")
    ins_elem.set(qn("w:id"), "2")
    ins_elem.set(qn("w:author"), author)
    ins_elem.set(qn("w:date"), date_str)

    r = OxmlElement("w:r")
    if rpr_elem is not None:
        r.append(copy.deepcopy(rpr_elem))
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    r.append(t)
    ins_elem.append(r)
    return ins_elem


def _add_comment(doc: Document, paragraph, comment_text: str,
                 author: str, initials: str, date_str: str, comment_id: int) -> None:
    """向段落添加 Word 批注（Comments XML 注入）"""
    # 在 word/comments.xml 中添加批注
    comments_part = _get_or_create_comments_part(doc)
    comment_elem = OxmlElement("w:comment")
    comment_elem.set(qn("w:id"), str(comment_id))
    comment_elem.set(qn("w:author"), author)
    comment_elem.set(qn("w:initials"), initials)
    comment_elem.set(qn("w:date"), date_str)

    c_para = OxmlElement("w:p")
    c_run = OxmlElement("w:r")
    c_rpr = OxmlElement("w:rPr")
    c_lang = OxmlElement("w:lang")
    c_lang.set(qn("w:val"), "zh-CN")
    c_rpr.append(c_lang)
    c_run.append(c_rpr)
    c_text = OxmlElement("w:t")
    c_text.set(qn("xml:space"), "preserve")
    c_text.text = comment_text
    c_run.append(c_text)
    c_para.append(c_run)
    comment_elem.append(c_para)
    comments_part.append(comment_elem)

    # 在段落中插入 commentRangeStart / commentRangeEnd / commentReference
    p_xml = paragraph._p
    cs = OxmlElement("w:commentRangeStart")
    cs.set(qn("w:id"), str(comment_id))
    ce = OxmlElement("w:commentRangeEnd")
    ce.set(qn("w:id"), str(comment_id))
    cr_run = OxmlElement("w:r")
    cr = OxmlElement("w:commentReference")
    cr.set(qn("w:id"), str(comment_id))
    cr_run.append(cr)

    p_xml.insert(0, cs)
    p_xml.append(ce)
    p_xml.append(cr_run)


def _get_or_create_comments_part(doc: Document):
    """获取或初始化 comments.xml 的根元素"""
    try:
        comments_part = doc.part.comments_part
        return comments_part._element
    except Exception:
        pass
    # 手动创建 comments part
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.opc.part import Part
    from docx.opc.packuri import PackURI
    from lxml import etree

    comments_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:comments xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas"'
        ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
        ' xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        "</w:comments>"
    )
    root = etree.fromstring(comments_xml.encode())
    partname = PackURI("/word/comments.xml")
    content_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
    comments_part = Part(partname, content_type, etree.tostring(root), doc.part.package)
    doc.part.relate_to(
        comments_part,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments",
    )
    return root


class DocxTrackChangesGenerator:
    """将审核结果写入 Word 文档，生成带 Track Changes 和 Comments 的 .docx"""

    STANDARD_CLAUSES = [
        {
            "keyword": "实现债权费用",
            "suggest": "因实现债权而产生的一切费用（包括但不限于公证费、鉴定费、律师费、诉讼费、仲裁费、保全费、担保费等）由违约方承担。",
        },
        {
            "keyword": "送达确认",
            "suggest": "双方确认以下地址为有效送达地址，通知以邮寄/快递/电子邮件方式送达，寄出之日起第3日视为送达。",
        },
        {
            "keyword": "签章生效",
            "suggest": "本合同自双方签字并加盖公章之日起生效，合同一式[数量]份，各方各执[数量]份，具有同等法律效力。",
        },
    ]

    def __init__(
        self,
        original_docx_path: str,
        risk_report: Dict,
        output_dir: str,
        author: str = "Chengzhe Mo",
        initials: str = "CM",
        revision_router=None,
    ):
        self.original_docx = Path(original_docx_path)
        self.risk_report = risk_report
        self.output_dir = Path(output_dir)
        self.author = author
        self.initials = initials
        self.revision_router = revision_router
        self._comment_id = 1
        self._date_str = datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ")

        self.output_dir.mkdir(parents=True, exist_ok=True)

    def generate(self, contract_name: str) -> Optional[str]:
        """生成带修订标记的 Word 文档，返回输出文件路径，失败返回 None。"""
        if not self.original_docx.exists():
            print(f"[docx_generator] 原始文件不存在: {self.original_docx}")
            return None

        try:
            doc = Document(str(self.original_docx))
            risks_by_level = self.risk_report.get("risks_by_level", {})
            total = applied = 0

            # 收集合同全文，用于标准条款缺失检测
            full_text = "\n".join(p.text for p in doc.paragraphs)

            for level in ["致命风险", "重要风险", "一般风险", "轻微瑕疵"]:
                for risk in risks_by_level.get(level, []):
                    total += 1
                    if self._apply_risk(doc, risk, level):
                        applied += 1

            # 自动追加缺失的常用条款
            self._append_standard_clauses(doc, full_text)

            output_path = self.output_dir / f"{contract_name}-审核修订版.docx"
            doc.save(str(output_path))
            print(f"[docx_generator] 审核修订版已生成: {output_path}（{applied}/{total} 项已标注）")
            return str(output_path)

        except Exception as e:
            import traceback
            print(f"[docx_generator] 生成失败: {e}")
            traceback.print_exc()
            return None

    def _apply_risk(self, doc: Document, risk: Dict, level: str) -> bool:
        """对单个风险项在文档中定位段落，添加批注；有改动建议时加 Track Changes。"""
        original_text = risk.get("original_text", "").strip()
        suggestion = risk.get("suggestion", "").strip()
        description = risk.get("description", "")
        analysis = risk.get("analysis", "")
        legal_basis = risk.get("legal_basis", "")

        if not original_text:
            return False

        priority = RISK_LEVEL_MAP.get(level, "P?")
        comment_parts = [f"[{priority}] {description}"]
        if analysis:
            comment_parts.append(f"分析: {analysis}")
        if legal_basis:
            comment_parts.append(f"依据: {legal_basis}")
        comment_text = "\n".join(comment_parts)

        # 搜索匹配段落（截取前60字符匹配）
        search_key = original_text[:60]
        target_para = None
        for para in doc.paragraphs:
            if search_key in para.text:
                target_para = para
                break

        if target_para is None:
            print(f"[docx_generator] 未找到: {search_key[:30]}…")
            return False

        try:
            # 有明确修改建议时，追加 Track Changes 块
            need_track = (
                suggestion
                and suggestion not in {"无", "无建议", "—", ""}
            )
            if need_track:
                clean_suggest = suggestion
                for prefix in ["修改为：", "修改为:", "建议修改为：", "建议修改为:"]:
                    if clean_suggest.startswith(prefix):
                        clean_suggest = clean_suggest[len(prefix):].strip()

                # 在段落末追加 del+ins XML 块
                p_xml = target_para._p
                del_elem = _make_del_run(original_text[:60], self.author, self._date_str)
                del_elem.set(qn("w:id"), str(self._comment_id * 10))
                ins_elem = _make_ins_run(clean_suggest, self.author, self._date_str)
                ins_elem.set(qn("w:id"), str(self._comment_id * 10 + 1))
                p_xml.append(del_elem)
                p_xml.append(ins_elem)

            # 添加批注
            _add_comment(
                doc, target_para, comment_text,
                self.author, self.initials, self._date_str, self._comment_id
            )
            self._comment_id += 1
            return True

        except Exception as e:
            print(f"[docx_generator] 风险项处理失败 [{description[:20]}]: {e}")
            return False

    def _append_standard_clauses(self, doc: Document, full_text: str) -> List[str]:
        """末尾追加缺失的常用条款（Track Changes 插入标记）"""
        inserted = []
        for clause in self.STANDARD_CLAUSES:
            if clause["keyword"] not in full_text:
                para = doc.add_paragraph()
                p_xml = para._p
                ins_elem = _make_ins_run(clause["suggest"], self.author, self._date_str)
                ins_elem.set(qn("w:id"), str(9000 + len(inserted)))
                p_xml.append(ins_elem)
                inserted.append(clause["keyword"])

        if inserted:
            print(f"[docx_generator] 自动追加常用条款: {inserted}")
        return inserted

    def generate_comments_json(self, output_path: Optional[str] = None) -> Optional[str]:
        """生成 Comments 数据 JSON（数据与脚本分离）"""
        import json
        comments = []
        risks_by_level = self.risk_report.get("risks_by_level", {})
        for level in ["致命风险", "重要风险", "一般风险", "轻微瑕疵"]:
            for risk in risks_by_level.get(level, []):
                desc = risk.get("description", "")
                method = "comment"
                if self.revision_router:
                    decision = self.revision_router.determine_revision_method(desc)
                    method = decision.method
                comments.append({
                    "description": desc,
                    "original": risk.get("original_text", ""),
                    "suggestion": risk.get("suggestion", ""),
                    "risk_level": level,
                    "method": method,
                    "legal_basis": risk.get("legal_basis", ""),
                })
        if output_path:
            with open(output_path, "w", encoding="utf-8") as f:
                json.dump(comments, f, ensure_ascii=False, indent=2)
            print(f"[docx_generator] Comments JSON: {output_path}")
        return json.dumps(comments, ensure_ascii=False, indent=2)
