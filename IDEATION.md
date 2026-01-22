# APEX Phase 1: IDEATION - PPT Generator Tool

**Project Name:** `ppt-vba-generator`
**Date:** 2026-01-22
**Agent:** AGG (Antigravity + Gemini)
**Context:** User wants to automate the creation of premium VBA PowerPoint scripts from text briefs/outlines.

---

## 🎯 Goal
Create a tool/workflow that:
1.  Takes a **Content Brief** (text/markdown) as input.
2.  Takes a **Design Style** (e.g., "Sage Green", "Corporate Blue") as input.
3.  Generates a **VBA Script** (`.vba`) that builds a premium PowerPoint presentation.
4.  Uses the advanced "Jakpro-style" modular design pattern (helper functions for shapes, layouts, colors).

## 🔍 Exploration & Approaches

### Option A: Python CLI Script (Standalone)
A simple Python script that uses an LLM API (Gemini/Claude) to format the brief into the VBA template.
*   **Pros:** Fast to build, no dependencies, easy to run locally.
*   **Cons:** Harder to integrate into other Agent workflows seamlessly (requires manual execution).
*   **Tech:** Python, `llm` library or OpenAI/Anthropic SDK.

### Option B: Custom MCP Server (Recommended)
Build a `ppt-generator-mcp` server.
*   **Workflow:** Any agent (Claude, AG) can call `ppt_mcp_generate_script(brief, style)`.
*   **Pros:** Truly agentic. Can be chained (e.g., NotebookLM -> Summary -> MCP -> PPT). fits the "Universal" theme.
*   **Cons:** Slightly more setup than a script.
*   **Tech:** Python, MCP SDK, LLM API.

### Option C: Next.js Web App
A UI where you paste the brief and click "Generate".
*   **Pros:** User Friendly for non-coders. Visual preview possible eventually.
*   **Cons:** Overkill for internal tool. "Business App" decision would trigger Frappe vs Next.js debate.
*   **Tech:** Next.js, Vercel/Coolify.

## 💡 Recommendation
**Go with Option B (MCP Server) or A (Hybrid).**
Since we are building an "AI Team", adding a skill/tool that *agents* can use is more powerful.
However, for the MVP, **Option A (Python Script)** is the fastest "Build" phase. We can wrap it as an MCP later.

### Proposed Stack (APEX Decision)
*   **Business App?** NO.
*   **Framework:** Python (Script/MCP).
*   **Key Components:**
    *   `templates/master_vba_template.txt` (The advanced modular code).
    *   `generator.py` (The logic to inject content).
    *   `prompts/mapping_prompt.txt` (Instructions for the LLM).

## 📝 Roadmap (Draft)
1.  **Extract Design System:** Save the "Sage Green" VBA code as a reusable template.
2.  **Prompt Engineering:** Create a prompt that tells an LLM *how* to map a brief into that specific VBA structure.
3.  **Build Script:** Python script to run the prompt.
4.  **Test:** Generate 3 different presentations.

---

**Next Step (Phase 2):** Validate this plan and create `implementation_plan.md`.
