#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build academic resumes and a simple editable defense PPTX from profile JSON."""

from __future__ import annotations

import argparse
import json
import re
import zipfile
from datetime import datetime, timezone
from html import escape
from pathlib import Path
from typing import Any


EMU = 914400
SLIDE_W = 12192000
SLIDE_H = 6858000


SAMPLE_PROFILE: dict[str, Any] = {
    "name": "张三",
    "name_en": "San Zhang",
    "target": {
        "mode": "both",
        "program": "Computer Science",
        "direction": "AI for Education",
        "schools": ["Target University"],
        "professors": ["Prof. Example"],
        "deadline": "2026-09",
    },
    "contact": {
        "email": "name@example.com",
        "phone": "+86 13800000000",
        "city": "Shanghai",
        "website": "https://example.com",
    },
    "education": [
        {
            "school": "XX University",
            "degree": "B.Eng.",
            "major": "Computer Science and Technology",
            "start": "2022.09",
            "end": "2026.06",
            "gpa": "3.85/4.00",
            "rank": "2/120",
            "courses": ["Machine Learning", "Data Structures", "Algorithms"],
        }
    ],
    "research": [
        {
            "title": "Adaptive Learning Recommendation Research",
            "role": "Research Assistant",
            "advisor": "Prof. Example",
            "period": "2024.03-2025.01",
            "summary": "Studied sequence modeling methods for personalized exercise recommendation.",
            "highlights": [
                "Implemented a transformer baseline and evaluated it on a 50k-interaction dataset.",
                "Built ablation experiments for feature design and temporal context.",
            ],
            "outcome": "Manuscript in preparation",
        }
    ],
    "projects": [
        {
            "title": "Course Assistant Agent",
            "role": "Lead developer",
            "period": "2024",
            "summary": "Built a retrieval-augmented assistant for course Q&A.",
            "tech": ["Python", "FastAPI", "RAG"],
            "highlights": ["Reduced repeated teaching-assistant questions by 35% in pilot use."],
        }
    ],
    "publications": [],
    "awards": ["National Scholarship, 2025"],
    "internships": [],
    "skills": ["Python", "PyTorch", "SQL", "LaTeX"],
    "languages": [{"name": "English", "score": "CET-6 610 / TOEFL 105"}],
    "leadership": ["Academic peer mentor"],
    "self_summary": "Interested in trustworthy AI systems for education and human learning.",
}


def as_list(value: Any) -> list[Any]:
    if value is None:
        return []
    if isinstance(value, list):
        return value
    if isinstance(value, tuple):
        return list(value)
    if isinstance(value, str):
        return [value] if value.strip() else []
    return [value]


def clean(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, str):
        return re.sub(r"\s+", " ", value).strip()
    return str(value).strip()


def pick(item: Any, *keys: str) -> str:
    if not isinstance(item, dict):
        return clean(item)
    for key in keys:
        value = clean(item.get(key))
        if value:
            return value
    return ""


def join_nonempty(parts: list[str], sep: str = " | ") -> str:
    return sep.join(part for part in parts if part)


def truncate(text: str, limit: int = 120) -> str:
    text = clean(text)
    if len(text) <= limit:
        return text
    return text[: limit - 1].rstrip() + "..."


def load_profile(path: Path) -> dict[str, Any]:
    with path.open("r", encoding="utf-8") as f:
        data = json.load(f)
    if not isinstance(data, dict):
        raise ValueError("Profile JSON must be an object at the top level.")
    return data


def write_json(path: Path, data: dict[str, Any]) -> None:
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def contact_line(profile: dict[str, Any]) -> str:
    contact = profile.get("contact", {})
    if not isinstance(contact, dict):
        return ""
    return join_nonempty(
        [
            clean(contact.get("email")),
            clean(contact.get("phone")),
            clean(contact.get("city")),
            clean(contact.get("website")),
        ]
    )


def target_line(profile: dict[str, Any], lang: str) -> str:
    target = profile.get("target", {})
    if not isinstance(target, dict):
        return ""
    schools = ", ".join(clean(x) for x in as_list(target.get("schools")) if clean(x))
    professors = ", ".join(clean(x) for x in as_list(target.get("professors")) if clean(x))
    labels = {
        "zh": ["申请方向", "目标项目", "目标学校", "意向导师"],
        "en": ["Direction", "Program", "Schools", "Professors"],
    }[lang]
    parts = [
        f"{labels[0]}: {clean(target.get('direction'))}" if clean(target.get("direction")) else "",
        f"{labels[1]}: {clean(target.get('program'))}" if clean(target.get("program")) else "",
        f"{labels[2]}: {schools}" if schools else "",
        f"{labels[3]}: {professors}" if professors else "",
    ]
    return join_nonempty(parts)


def entry_header(item: Any, title_keys: tuple[str, ...], meta_keys: tuple[str, ...]) -> str:
    if not isinstance(item, dict):
        return clean(item)
    title = pick(item, *title_keys)
    meta = join_nonempty([pick(item, key) for key in meta_keys], " · ")
    return join_nonempty([title, meta], " | ")


def entry_bullets(item: Any) -> list[str]:
    if not isinstance(item, dict):
        return []
    bullets: list[str] = []
    for key in ("summary", "description"):
        value = clean(item.get(key))
        if value:
            bullets.append(value)
    tech = ", ".join(clean(x) for x in as_list(item.get("tech")) if clean(x))
    if tech:
        bullets.append(f"Tech stack: {tech}")
    for value in as_list(item.get("highlights")):
        text = clean(value)
        if text:
            bullets.append(text)
    outcome = clean(item.get("outcome"))
    if outcome:
        bullets.append(f"Outcome: {outcome}")
    return bullets


def render_structured_section(
    title: str,
    items: list[Any],
    title_keys: tuple[str, ...],
    meta_keys: tuple[str, ...],
) -> str:
    if not items:
        return ""
    lines = [f"## {title}", ""]
    for item in items:
        header = entry_header(item, title_keys, meta_keys)
        if header:
            lines.append(f"**{header}**")
        for bullet in entry_bullets(item):
            lines.append(f"- {bullet}")
        if not entry_bullets(item) and not isinstance(item, dict):
            lines.append(f"- {clean(item)}")
        lines.append("")
    return "\n".join(lines).rstrip() + "\n\n"


def render_simple_section(title: str, values: list[Any]) -> str:
    formatted: list[str] = []
    for value in values:
        if isinstance(value, dict):
            if clean(value.get("name")) and clean(value.get("score")):
                formatted.append(f"{clean(value.get('name'))}: {clean(value.get('score'))}")
            else:
                formatted.append(join_nonempty([clean(k) + ": " + clean(v) for k, v in value.items() if clean(v)], "; "))
        else:
            formatted.append(clean(value))
    values = formatted
    values = [v for v in values if v]
    if not values:
        return ""
    lines = [f"## {title}", ""]
    lines.extend(f"- {value}" for value in values)
    return "\n".join(lines) + "\n\n"


def render_education(profile: dict[str, Any], lang: str) -> str:
    education = as_list(profile.get("education"))
    if not education:
        return ""
    title = "教育背景" if lang == "zh" else "Education"
    lines = [f"## {title}", ""]
    for item in education:
        if isinstance(item, dict):
            header = entry_header(item, ("school",), ("degree", "major", "start", "end"))
            metrics = join_nonempty(
                [
                    f"GPA: {clean(item.get('gpa'))}" if clean(item.get("gpa")) else "",
                    f"Rank: {clean(item.get('rank'))}" if clean(item.get("rank")) else "",
                ]
            )
            courses = ", ".join(clean(x) for x in as_list(item.get("courses")) if clean(x))
            if header:
                lines.append(f"**{header}**")
            if metrics:
                lines.append(f"- {metrics}")
            if courses:
                label = "核心课程" if lang == "zh" else "Core courses"
                lines.append(f"- {label}: {courses}")
        else:
            lines.append(f"- {clean(item)}")
        lines.append("")
    return "\n".join(lines).rstrip() + "\n\n"


def render_publications(profile: dict[str, Any], lang: str) -> str:
    publications = as_list(profile.get("publications"))
    if not publications:
        return ""
    title = "论文与学术产出" if lang == "zh" else "Publications and Outputs"
    lines = [f"## {title}", ""]
    for item in publications:
        if isinstance(item, dict):
            pieces = [
                pick(item, "authors"),
                pick(item, "title"),
                pick(item, "venue"),
                pick(item, "status"),
                pick(item, "year"),
            ]
            lines.append(f"- {join_nonempty(pieces, '. ')}")
        else:
            lines.append(f"- {clean(item)}")
    return "\n".join(lines) + "\n\n"


def build_resume(profile: dict[str, Any], lang: str) -> str:
    name = clean(profile.get("name")) if lang == "zh" else clean(profile.get("name_en")) or clean(profile.get("name"))
    title = f"# {name or 'Applicant'}"
    lines = [title, ""]
    contact = contact_line(profile)
    target = target_line(profile, lang)
    if contact:
        lines.extend([contact, ""])
    if target:
        lines.extend([target, ""])
    summary = clean(profile.get("self_summary"))
    if summary:
        lines.extend([f"## {'个人定位' if lang == 'zh' else 'Profile'}", "", summary, ""])

    lines.append(render_education(profile, lang))
    lines.append(
        render_structured_section(
            "科研经历" if lang == "zh" else "Research Experience",
            as_list(profile.get("research")),
            ("title", "name"),
            ("role", "advisor", "period"),
        )
    )
    lines.append(
        render_structured_section(
            "项目经历" if lang == "zh" else "Projects",
            as_list(profile.get("projects")),
            ("title", "name"),
            ("role", "period"),
        )
    )
    lines.append(render_publications(profile, lang))
    lines.append(render_simple_section("获奖荣誉" if lang == "zh" else "Awards", as_list(profile.get("awards"))))
    lines.append(
        render_structured_section(
            "实习经历" if lang == "zh" else "Internships",
            as_list(profile.get("internships")),
            ("organization", "company", "lab"),
            ("role", "period"),
        )
    )
    lines.append(render_simple_section("技能" if lang == "zh" else "Skills", as_list(profile.get("skills"))))
    lines.append(render_simple_section("语言与考试" if lang == "zh" else "Languages and Tests", as_list(profile.get("languages"))))
    lines.append(render_simple_section("学生工作与服务" if lang == "zh" else "Leadership and Service", as_list(profile.get("leadership"))))
    return "\n".join(part for part in lines if part).replace("\n\n\n", "\n\n").rstrip() + "\n"


def first_education(profile: dict[str, Any]) -> dict[str, Any]:
    for item in as_list(profile.get("education")):
        if isinstance(item, dict):
            return item
    return {}


def top_items(items: list[Any], limit: int = 2) -> list[str]:
    results: list[str] = []
    for item in items:
        if isinstance(item, dict):
            header = entry_header(item, ("title", "name", "organization", "company", "lab"), ("role", "period"))
            if header:
                results.append(header)
            for bullet in entry_bullets(item)[:2]:
                results.append(bullet)
        else:
            value = clean(item)
            if value:
                results.append(value)
        if len(results) >= limit:
            break
    return [truncate(x, 110) for x in results[:limit]]


def build_slides(profile: dict[str, Any], mode: str) -> list[dict[str, Any]]:
    name = clean(profile.get("name")) or clean(profile.get("name_en")) or "Applicant"
    target = profile.get("target", {}) if isinstance(profile.get("target"), dict) else {}
    edu = first_education(profile)
    schools = ", ".join(clean(x) for x in as_list(target.get("schools")) if clean(x))
    direction = clean(target.get("direction")) or clean(target.get("program")) or "Academic Application"
    school_line = join_nonempty([pick(edu, "school"), pick(edu, "major"), pick(edu, "degree")], " | ")
    metric_line = join_nonempty(
        [
            f"GPA {clean(edu.get('gpa'))}" if clean(edu.get("gpa")) else "",
            f"Rank {clean(edu.get('rank'))}" if clean(edu.get("rank")) else "",
        ]
    )
    courses = ", ".join(clean(x) for x in as_list(edu.get("courses")) if clean(x))
    awards = [truncate(clean(x), 100) for x in as_list(profile.get("awards")) if clean(x)]
    languages = [
        truncate(join_nonempty([pick(x, "name"), pick(x, "score")], ": ") if isinstance(x, dict) else clean(x), 100)
        for x in as_list(profile.get("languages"))
    ]
    research_items = top_items(as_list(profile.get("research")), 4)
    project_items = top_items(as_list(profile.get("projects")), 4)
    publications = top_items(as_list(profile.get("publications")), 2)
    internships = top_items(as_list(profile.get("internships")), 2)
    skills = ", ".join(clean(x) for x in as_list(profile.get("skills")) if clean(x))
    summary = clean(profile.get("self_summary"))

    title_mode = {
        "baoyan": "保研/推免答辩介绍",
        "abroad": "Study-Abroad Application Introduction",
        "both": "Academic Application Introduction",
    }[mode]
    slides = [
        {
            "title": f"{name} | {title_mode}",
            "subtitle": join_nonempty([school_line, direction, schools], "\n"),
            "bullets": [],
        },
        {
            "title": "Personal Snapshot",
            "bullets": [
                school_line,
                metric_line,
                f"Direction: {direction}" if direction else "",
                f"Target: {schools}" if schools else "",
                summary,
            ],
        },
        {
            "title": "Academic Foundation",
            "bullets": [
                metric_line,
                f"Core courses: {courses}" if courses else "",
                *awards[:3],
            ],
        },
        {
            "title": "Research and Project Highlights",
            "bullets": [*research_items[:3], *project_items[:2]],
        },
        {
            "title": "Representative Work",
            "bullets": [*(research_items or project_items)[:4], *(publications[:1])],
        },
        {
            "title": "Fit and Motivation",
            "bullets": [
                f"Research direction: {direction}" if direction else "",
                f"Interested schools/labs: {schools}" if schools else "",
                f"Relevant skills: {skills}" if skills else "",
                "Next step: align representative work with the target lab/program.",
            ],
        },
        {
            "title": "Preparation Timeline",
            "bullets": [
                "Finalize resume/CV and application narrative.",
                "Prepare transcript, ranking proof, certificates, and portfolio links.",
                "Customize materials for each target school or professor.",
                "Rehearse 3-minute and 8-minute self-introduction versions.",
            ],
        },
        {
            "title": "Closing",
            "bullets": [
                "Core positioning: academic foundation + research training + target fit.",
                *languages[:2],
                *internships[:1],
                "Thank you. Q&A.",
            ],
        },
    ]
    for slide in slides:
        slide["bullets"] = [truncate(x, 115) for x in slide.get("bullets", []) if clean(x)]
    return slides


def render_slides_md(slides: list[dict[str, Any]]) -> str:
    lines: list[str] = ["# Defense Introduction Slides", ""]
    for idx, slide in enumerate(slides, 1):
        lines.extend([f"## {idx}. {slide['title']}", ""])
        subtitle = str(slide.get("subtitle") or "").strip()
        if subtitle:
            lines.append(subtitle)
            lines.append("")
        for bullet in slide.get("bullets", []):
            lines.append(f"- {bullet}")
        lines.append("")
    return "\n".join(lines).rstrip() + "\n"


def missing_info(profile: dict[str, Any], mode: str) -> str:
    missing: list[str] = []
    edu = first_education(profile)
    target = profile.get("target", {}) if isinstance(profile.get("target"), dict) else {}
    contact = profile.get("contact", {}) if isinstance(profile.get("contact"), dict) else {}

    checks = [
        ("name", clean(profile.get("name")) or clean(profile.get("name_en"))),
        ("contact.email", clean(contact.get("email"))),
        ("education[0].school", clean(edu.get("school"))),
        ("education[0].major", clean(edu.get("major"))),
        ("education[0].gpa or rank", clean(edu.get("gpa")) or clean(edu.get("rank"))),
        ("target.direction or program", clean(target.get("direction")) or clean(target.get("program"))),
        ("research or projects", as_list(profile.get("research")) or as_list(profile.get("projects"))),
    ]
    for label, value in checks:
        if not value:
            missing.append(label)

    if mode in ("baoyan", "both"):
        if not clean(edu.get("rank")):
            missing.append("baoyan: ranking proof / major ranking")
        if not as_list(profile.get("awards")):
            missing.append("baoyan: awards, scholarships, or competitions")
    if mode in ("abroad", "both"):
        if not as_list(profile.get("languages")):
            missing.append("abroad: TOEFL/IELTS/GRE/CET score")
        if not as_list(target.get("schools")):
            missing.append("abroad: target schools/programs")
        if not as_list(profile.get("publications")) and not as_list(profile.get("research")):
            missing.append("abroad: research output, manuscript, poster, or writing sample")

    lines = ["# Missing Information", ""]
    if missing:
        lines.append("Fill these fields to improve credibility and targeting:")
        lines.append("")
        lines.extend(f"- {item}" for item in missing)
    else:
        lines.append("No critical gaps detected. Still verify all claims against source documents.")
    lines.extend(
        [
            "",
            "Evidence reminders:",
            "",
            "- Confirm GPA/rank with transcript or school proof.",
            "- Label publications as accepted, submitted, under review, or in preparation.",
            "- Keep professor/lab fit factual unless direct communication exists.",
        ]
    )
    return "\n".join(lines) + "\n"


def xml_text(value: str) -> str:
    return escape(value, quote=True)


def emu(inches: float) -> int:
    return int(inches * EMU)


def shape_rect(shape_id: int, x: int, y: int, w: int, h: int, color: str) -> str:
    return f"""
<p:sp>
  <p:nvSpPr><p:cNvPr id="{shape_id}" name="Rect {shape_id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
  <p:spPr>
    <a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>
    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
    <a:solidFill><a:srgbClr val="{color}"/></a:solidFill>
    <a:ln><a:noFill/></a:ln>
  </p:spPr>
</p:sp>"""


def paragraph(text: str, size: int, color: str, bold: bool = False, bullet: bool = False) -> str:
    b = ' b="1"' if bold else ""
    ppr = '<a:pPr marL="285750" indent="-142875"><a:buChar char="•"/></a:pPr>' if bullet else "<a:pPr/>"
    return f"""
<a:p>
  {ppr}
  <a:r>
    <a:rPr lang="zh-CN" sz="{size}"{b}>
      <a:solidFill><a:srgbClr val="{color}"/></a:solidFill>
      <a:latin typeface="Aptos"/>
      <a:ea typeface="Microsoft YaHei"/>
    </a:rPr>
    <a:t>{xml_text(text)}</a:t>
  </a:r>
  <a:endParaRPr lang="zh-CN" sz="{size}"/>
</a:p>"""


def shape_text(
    shape_id: int,
    name: str,
    x: int,
    y: int,
    w: int,
    h: int,
    paragraphs: list[str],
    size: int,
    color: str = "111827",
    bold: bool = False,
    bullet: bool = False,
) -> str:
    body = "\n".join(paragraph(line, size, color, bold=bold, bullet=bullet) for line in paragraphs if clean(line))
    return f"""
<p:sp>
  <p:nvSpPr><p:cNvPr id="{shape_id}" name="{xml_text(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
  <p:spPr>
    <a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>
    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
    <a:noFill/>
    <a:ln><a:noFill/></a:ln>
  </p:spPr>
  <p:txBody><a:bodyPr wrap="square" anchor="t"/><a:lstStyle/>{body}</p:txBody>
</p:sp>"""


def slide_xml(slide: dict[str, Any], idx: int, total: int) -> str:
    shapes: list[str] = [
        shape_rect(2, 0, 0, SLIDE_W, SLIDE_H, "F8FAFC"),
        shape_rect(3, 0, 0, emu(0.18), SLIDE_H, "0F766E"),
        shape_rect(4, emu(0.18), 0, SLIDE_W - emu(0.18), emu(0.16), "D97706"),
    ]
    title_lines = clean(slide.get("title")).split("\n")
    shapes.append(shape_text(5, "Title", emu(0.55), emu(0.45), emu(12.2), emu(0.9), title_lines, 3000, "0F172A", True))
    subtitle = str(slide.get("subtitle") or "").strip()
    top = 1.35
    if subtitle:
        shapes.append(shape_text(6, "Subtitle", emu(0.6), emu(1.18), emu(12.1), emu(0.8), subtitle.split("\n"), 1700, "334155"))
        top = 2.0
    bullets = [clean(x) for x in slide.get("bullets", []) if clean(x)]
    if bullets:
        shapes.append(shape_text(7, "Bullets", emu(0.9), emu(top), emu(11.6), emu(4.7), bullets, 1900, "111827", bullet=True))
    shapes.append(shape_text(8, "Footer", emu(10.9), emu(7.05), emu(2.0), emu(0.25), [f"{idx}/{total}"], 1000, "64748B"))
    shape_xml = "\n".join(shapes)
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      {shape_xml}
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>"""


def slide_rels_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>"""


def content_types_xml(slide_count: int) -> str:
    slide_overrides = "\n".join(
        f'<Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        for i in range(1, slide_count + 1)
    )
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  {slide_overrides}
</Types>"""


def root_rels_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>"""


def presentation_xml(slide_count: int) -> str:
    slide_ids = "\n".join(f'<p:sldId id="{255 + i}" r:id="rId{i + 1}"/>' for i in range(1, slide_count + 1))
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>{slide_ids}</p:sldIdLst>
  <p:sldSz cx="{SLIDE_W}" cy="{SLIDE_H}" type="wide"/>
  <p:notesSz cx="6858000" cy="9144000"/>
  <p:defaultTextStyle><a:defPPr><a:defRPr lang="zh-CN"/></a:defPPr></p:defaultTextStyle>
</p:presentation>"""


def presentation_rels_xml(slide_count: int) -> str:
    rels = ['<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>']
    for i in range(1, slide_count + 1):
        rels.append(f'<Relationship Id="rId{i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i}.xml"/>')
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  {' '.join(rels)}
</Relationships>"""


def slide_master_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
  <p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles>
</p:sldMaster>"""


def slide_master_rels_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>"""


def slide_layout_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">
  <p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>"""


def slide_layout_rels_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>"""


def theme_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Academic">
  <a:themeElements>
    <a:clrScheme name="Academic">
      <a:dk1><a:srgbClr val="111827"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="334155"/></a:dk2><a:lt2><a:srgbClr val="F8FAFC"/></a:lt2>
      <a:accent1><a:srgbClr val="0F766E"/></a:accent1><a:accent2><a:srgbClr val="D97706"/></a:accent2>
      <a:accent3><a:srgbClr val="2563EB"/></a:accent3><a:accent4><a:srgbClr val="7C3AED"/></a:accent4>
      <a:accent5><a:srgbClr val="475569"/></a:accent5><a:accent6><a:srgbClr val="DC2626"/></a:accent6>
      <a:hlink><a:srgbClr val="2563EB"/></a:hlink><a:folHlink><a:srgbClr val="7C3AED"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Academic"><a:majorFont><a:latin typeface="Aptos Display"/><a:ea typeface="Microsoft YaHei"/></a:majorFont><a:minorFont><a:latin typeface="Aptos"/><a:ea typeface="Microsoft YaHei"/></a:minorFont></a:fontScheme>
    <a:fmtScheme name="Academic"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>
  </a:themeElements>
</a:theme>"""


def app_xml(slide_count: int) -> str:
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>Codex Academic Application Pack</Application>
  <PresentationFormat>Widescreen</PresentationFormat>
  <Slides>{slide_count}</Slides>
</Properties>"""


def core_xml() -> str:
    now = datetime.now(timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>Academic Defense Introduction</dc:title>
  <dc:creator>Codex Academic Application Pack</dc:creator>
  <cp:lastModifiedBy>Codex Academic Application Pack</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">{now}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">{now}</dcterms:modified>
</cp:coreProperties>"""


def write_pptx(path: Path, slides: list[dict[str, Any]]) -> None:
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types_xml(len(slides)))
        z.writestr("_rels/.rels", root_rels_xml())
        z.writestr("docProps/app.xml", app_xml(len(slides)))
        z.writestr("docProps/core.xml", core_xml())
        z.writestr("ppt/presentation.xml", presentation_xml(len(slides)))
        z.writestr("ppt/_rels/presentation.xml.rels", presentation_rels_xml(len(slides)))
        z.writestr("ppt/slideMasters/slideMaster1.xml", slide_master_xml())
        z.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", slide_master_rels_xml())
        z.writestr("ppt/slideLayouts/slideLayout1.xml", slide_layout_xml())
        z.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", slide_layout_rels_xml())
        z.writestr("ppt/theme/theme1.xml", theme_xml())
        for idx, slide in enumerate(slides, 1):
            z.writestr(f"ppt/slides/slide{idx}.xml", slide_xml(slide, idx, len(slides)))
            z.writestr(f"ppt/slides/_rels/slide{idx}.xml.rels", slide_rels_xml())


def build_pack(profile: dict[str, Any], outdir: Path, mode: str, language: str) -> None:
    outdir.mkdir(parents=True, exist_ok=True)
    write_json(outdir / "profile.normalized.json", profile)
    if language in ("zh", "both"):
        (outdir / "resume_zh.md").write_text(build_resume(profile, "zh"), encoding="utf-8")
    if language in ("en", "both"):
        (outdir / "resume_en.md").write_text(build_resume(profile, "en"), encoding="utf-8")
    slides = build_slides(profile, mode)
    (outdir / "defense_intro_slides.md").write_text(render_slides_md(slides), encoding="utf-8")
    (outdir / "missing_info.md").write_text(missing_info(profile, mode), encoding="utf-8")
    write_pptx(outdir / "defense_intro.pptx", slides)


def main() -> int:
    parser = argparse.ArgumentParser(description="Build academic application resume and defense PPTX.")
    parser.add_argument("--input", type=Path, help="Profile JSON path.")
    parser.add_argument("--outdir", type=Path, default=Path("academic-pack"), help="Output directory.")
    parser.add_argument("--mode", choices=("baoyan", "abroad", "both"), default="both")
    parser.add_argument("--language", choices=("zh", "en", "both"), default="both")
    parser.add_argument("--init-profile", type=Path, help="Write a starter profile JSON and exit.")
    args = parser.parse_args()

    if args.init_profile:
        write_json(args.init_profile, SAMPLE_PROFILE)
        print(f"Wrote starter profile: {args.init_profile}")
        return 0
    if not args.input:
        parser.error("--input is required unless --init-profile is used")
    profile = load_profile(args.input)
    build_pack(profile, args.outdir, args.mode, args.language)
    print(f"Wrote academic application pack to: {args.outdir}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
