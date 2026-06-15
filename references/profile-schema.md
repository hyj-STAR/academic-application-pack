# Profile Schema

Use this JSON shape as the shared fact base. Omit fields that are unknown. Keep factual evidence in the most specific field available.

```json
{
  "name": "张三",
  "name_en": "San Zhang",
  "target": {
    "mode": "both",
    "program": "Computer Science",
    "direction": "AI for Education",
    "schools": ["Tsinghua University", "National University of Singapore"],
    "professors": ["Prof. A"],
    "deadline": "2026-09"
  },
  "contact": {
    "email": "name@example.com",
    "phone": "+86 ...",
    "city": "Shanghai",
    "website": "https://..."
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
      "courses": ["Machine Learning", "Data Structures"]
    }
  ],
  "research": [
    {
      "title": "Research project title",
      "role": "Research Assistant",
      "advisor": "Prof. ...",
      "period": "2024.03-2025.01",
      "summary": "One-sentence problem and method",
      "highlights": ["Implemented ...", "Evaluated on ..."],
      "outcome": "Poster / paper under review / patent / open-source repo"
    }
  ],
  "projects": [
    {
      "title": "Project title",
      "role": "Lead developer",
      "period": "2024",
      "summary": "What it solves",
      "tech": ["Python", "PyTorch"],
      "highlights": ["Improved ... by ..."]
    }
  ],
  "publications": [
    {
      "title": "Paper title",
      "authors": "Zhang, S.; ...",
      "venue": "Conference / Journal",
      "status": "accepted / under review / in preparation",
      "year": "2025"
    }
  ],
  "awards": ["National Scholarship, 2025"],
  "internships": [
    {
      "organization": "Company/Lab",
      "role": "Research Intern",
      "period": "2025.06-2025.09",
      "highlights": ["Built ..."]
    }
  ],
  "skills": ["Python", "PyTorch", "LaTeX"],
  "languages": [
    {"name": "English", "score": "TOEFL 105 / IELTS 7.5 / CET-6 610"}
  ],
  "leadership": ["Student Union academic department lead"],
  "self_summary": "One paragraph of academic positioning."
}
```

Extraction rules:

- Preserve original terms for school names, major names, awards, publications, and professor names.
- Split one long project description into `summary`, `highlights`, `tech`, and `outcome`.
- Put evidence before adjectives. "Ranked 2/120" is stronger than "excellent academic performance".
- Track uncertainty with empty fields and `missing_info.md`; do not fill gaps by guessing.
- For Chinese outputs, Chinese school/award names can stay Chinese. For English outputs, translate generic words but keep official names when known.
