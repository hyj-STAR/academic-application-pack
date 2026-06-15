---
name: academic-application-pack
description: Build academic application materials for Chinese baoyan/tuimian, postgraduate recommendation interviews, study-abroad applications, CV/resume drafting, academic self-introduction, and defense/interview PPTs. Use when Codex needs to turn a student's profile, transcripts, awards, research, projects, internships, publications, language scores, target schools, or raw personal materials into polished Chinese/English resumes, application summaries, missing-information checklists, or an editable academic defense introduction PPT.
---

# Academic Application Pack

## Overview

Create an academic application package from raw student facts. Produce concise, evidence-based resumes and an editable PPTX for baoyan, postgraduate interview, or study-abroad self-introduction/defense scenarios.

## Workflow

1. Gather source materials: existing resume, transcript notes, award list, project/research notes, publications, internships, language scores, target schools/programs, and preferred language.
2. Normalize the facts into the JSON structure in `references/profile-schema.md`. Do not invent GPA, rank, awards, publications, language scores, or advisor fit. Mark unknown facts as empty strings or omit them.
3. Run the bundled script:

```bash
python3 /Users/yuhanjiang/.codex/skills/academic-application-pack/scripts/build_academic_pack.py --input profile.json --outdir academic-pack --mode both --language both
```

4. Review the generated `missing_info.md` first. Ask the user only for facts that materially affect credibility, ranking, school fit, or application eligibility.
5. Polish the generated resumes and deck against `references/output-guidelines.md`.
6. If the user needs a more visual deck, use the generated `defense_intro_slides.md` as the content source and create a refined PPTX with the Presentations plugin. Keep all factual claims traceable to the profile.

## Script Outputs

`scripts/build_academic_pack.py` creates:

- `resume_zh.md`: Chinese academic resume
- `resume_en.md`: English CV/resume skeleton
- `defense_intro.pptx`: editable academic introduction deck
- `defense_intro_slides.md`: slide-by-slide content outline
- `missing_info.md`: credibility and completeness checklist
- `profile.normalized.json`: normalized copy of the input facts

To create a starter profile file:

```bash
python3 /Users/yuhanjiang/.codex/skills/academic-application-pack/scripts/build_academic_pack.py --init-profile profile.example.json
```

## Decision Rules

- For baoyan/tuimian, emphasize GPA, rank, core courses, research training, competitions, academic potential, target lab fit, and a realistic graduate research plan.
- For study abroad, emphasize research fit, publications/preprints/posters, internships, technical depth, language tests, recommenders, SOP themes, and school/program alignment.
- For mixed cases, create a shared fact base but produce different positioning: baoyan can be more rank-and-defense oriented; abroad materials should read as research-fit and evidence-driven.
- Prefer strong quantified bullets over broad self-evaluation. Use "built/evaluated/published/led/implemented" style claims with method, scale, result, or evidence.
- Do not overstate authorship, accepted papers, competition level, rank, or professor interest. If a result is pending, label it as submitted, in preparation, under review, or ongoing.

## Useful References

- Read `references/profile-schema.md` before extracting facts or creating a profile JSON.
- Read `references/output-guidelines.md` before final polishing, adapting to a specific school, or deciding what to cut.
