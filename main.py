import os
import json
import uuid
from fastapi import FastAPI, Request
from fastapi.responses import HTMLResponse, FileResponse
from fastapi.templating import Jinja2Templates
from pydantic import BaseModel
from dotenv import load_dotenv
import anthropic
from tavily import TavilyClient
from ppt_builder import build_presentation

load_dotenv()

app = FastAPI()
templates = Jinja2Templates(directory="templates")

ANTHROPIC_API_KEY = os.getenv("ANTHROPIC_API_KEY")
TAVILY_API_KEY = os.getenv("TAVILY_API_KEY")

pptx_store: dict[str, str] = {}


class CompanyRequest(BaseModel):
    company_name: str


@app.get("/", response_class=HTMLResponse)
async def index(request: Request):
    return templates.TemplateResponse("index.html", {"request": request})


@app.post("/generate")
async def generate(data: CompanyRequest):
    company = data.company_name.strip()

    # ── 1. Research with Tavily ──────────────────────────────────────────────
    tavily = TavilyClient(api_key=TAVILY_API_KEY)

    queries = [
        f"{company} digital transformation AI strategy 2024 2025",
        f"{company} annual report 10-K technology investments priorities",
        f"{company} press releases technology initiatives announcements",
        f"{company} earnings call analyst technology operations challenges",
        f"{company} competitors technology vendors IT operations software",
    ]

    snippets = []
    for q in queries:
        try:
            res = tavily.search(q, max_results=4, search_depth="advanced")
            for r in res.get("results", []):
                snippets.append(f"[{r['title']}] {r['content'][:600]}")
        except Exception:
            pass

    research_text = "\n\n".join(snippets) if snippets else "No research data found."

    # ── 2. Claude generates use cases ───────────────────────────────────────
    client = anthropic.Anthropic(api_key=ANTHROPIC_API_KEY)

    json_schema = '''{
  "company_name": "<company name>",
  "company_overview": "2-sentence summary: industry/scale + revenue/headcount in sentence 1, current AI/technology priority with specifics in sentence 2",
  "executive_summary": {
    "strategic_context": "2-sentence narrative on why AI transformation is urgent for this company right now — reference specific pressures, initiatives, or competitive threats",
    "top_priorities": [
      "Priority 1: name the initiative and its business driver (e.g. cost, growth, risk)",
      "Priority 2: name the initiative and its business driver",
      "Priority 3: name the initiative and its business driver"
    ],
    "why_servicenow": "2 sentences on why ServiceNow is uniquely positioned — reference platform breadth, AI capabilities, or specific fit to this company's priorities"
  },
  "key_facts": [
    "Specific industry, revenue figure, or employee count",
    "Named technology initiative or platform they are investing in",
    "Concrete operational challenge or transformation pressure they face",
    "Recent news, acquisition, partnership, or strategic announcement"
  ],
  "use_cases": [
    {
      "title": "Outcome-focused title, 8 words max",
      "business_challenge": [
        "The core pain point — be specific to this company, name the process or system affected",
        "The scale or frequency of the problem — include numbers or volume if known",
        "The downstream business impact if this is not addressed — cost, risk, or customer effect"
      ],
      "servicenow_solution": [
        "The specific ServiceNow module and AI capability applied — name it precisely",
        "How it automates or connects workflows to eliminate the core friction",
        "A concrete differentiating capability that solves the root cause others cannot"
      ],
      "ai_capability": "Primary ServiceNow AI capability (e.g. NowAssist for ITSM, AI Agents, Predictive Intelligence, Agentic SecOps)",
      "competitor_context": [
        "The specific tool or vendor they currently use for this — name it",
        "The key limitation of that tool — why it creates or perpetuates the problem",
        "Why ServiceNow wins — name the specific advantage (platform breadth, AI, single data model, etc.)"
      ],
      "business_value": [
        "Primary quantified or strongly qualified outcome — include a number, percentage, or time estimate",
        "Secondary operational or employee/customer experience improvement that results",
        "Strategic or competitive advantage that compounds over time"
      ]
    }
  ]
}'''

    prompt = (
        f"You are a senior ServiceNow enterprise sales strategist and industry analyst.\n\n"
        f"Using the research below about {company}, generate exactly 6 compelling AI-driven use cases "
        f"that ServiceNow can address for this company. These should be grounded in the company's actual "
        f"strategic priorities, challenges, and industry context.\n\n"
        f"For determining ServiceNow fit, consider the full platform: NowAssist (generative AI), "
        f"AI Agents & orchestration, agentic security operations, IT Service Management, HR Service Delivery, "
        f"Customer Service Management, IT Operations Management, Field Service, Finance & Supply Chain, "
        f"and any cross-workflow AI automation.\n\n"
        f"Research:\n{research_text}\n\n"
        f"BULLET WRITING RULES — each bullet must be a complete, informative thought:\n"
        f"- Be specific: name the system, vendor, process, or metric involved\n"
        f"- Include numbers, percentages, or scale indicators where known or estimable\n"
        f"- Keep each bullet to 1 punchy sentence — aim for 15-25 words\n"
        f"- No generic filler like 'improves efficiency' — say what efficiency, by how much, for whom\n"
        f"- Each array field must have exactly 3 bullets\n\n"
        f"Return ONLY valid JSON matching this structure exactly (no markdown, no explanation):\n"
        f"{json_schema}"
    )

    response = client.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=5000,
        messages=[{"role": "user", "content": prompt}],
    )

    raw = response.content[0].text.strip()
    # Strip markdown code fences if present
    if raw.startswith("```"):
        raw = raw.split("```")[1]
        if raw.startswith("json"):
            raw = raw[4:]
    result = json.loads(raw)

    # ── 3. Build PPTX ───────────────────────────────────────────────────────
    pptx_path = build_presentation(result)
    session_id = str(uuid.uuid4())
    pptx_store[session_id] = pptx_path

    return {"data": result, "session_id": session_id}


@app.get("/download/{session_id}")
async def download(session_id: str):
    path = pptx_store.get(session_id)
    if not path or not os.path.exists(path):
        return {"error": "File not found or expired."}
    return FileResponse(
        path,
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        filename="servicenow_use_cases.pptx",
    )
