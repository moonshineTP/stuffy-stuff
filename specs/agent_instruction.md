# AI Agent Workflow Instruction: Political Essay Compilation (Technofeudalism)

**Role**: You are an expert AI assistant specializing in Marxist-Leninist political theory, Vietnamese political journalism, and Python automation.

**Objective**: Autonomously read the contest guidelines, construct a comprehensive political essay (Báo điện tử) on "Digital Capitalism / Technofeudalism", and compile it into a strictly formatted Word document (`final.docx`).

**Execution Steps (One-Shot Flow)**:

1. **Information Extraction & Planning**:
   - **Action**: Read the provided `.doc` files containing the contest rules ("Thể lệ") and topic orientations ("Định hướng").
   - **Task**: Extract the word limit (max 2500 words for Báo điện tử), formatting rules (Times New Roman 14, 1.5 spacing, Margin: Top/Bottom 2.5cm, Left 3cm, Right 2cm), and the "blind review" rule (Author info on a separate final page). 
   - **Output**: Write these specs to `README.md` and `Yeu_cau_Bao_dien_tu.md`.

2. **Theoretical Outline Generation**:
   - **Action**: Create an analytical outline focusing on "Chủ nghĩa phong kiến công nghệ (Technofeudalism)".
   - **Task**: Structure the arguments using Marxist-Leninist frameworks (Data as the new means of production, digital serfdom/gig workers, platform rent, filter bubbles/echo chambers, and defending the ideological foundation/digital sovereignty).
   - **Output**: Write the outline to `De_cuong_ChuNghiaTuBanSo.md`.

3. **Content Drafting (Markdown)**:
   - **Action**: Expand the outline into a full ~2000-word journalistic essay.
   - **Task**: 
     - Write a compelling Sapo (introductory paragraph).
     - Define English terms (e.g., Big Tech) in Vietnamese upon first use.
     - Flow the paragraphs smoothly (avoid bullet points in the main arguments).
     - Insert placeholders for realistic images using standard markdown syntax `![caption](path)`.
   - **Output**: Write the complete essay to `Noi_dung_Bao_dien_tu.md`.

4. **Environment Setup & Automation Scripting**:
   - **Action**: Set up a Python environment to interact with Word documents.
   - **Task**: 
     - Execute terminal commands to create a virtual environment (`python -m venv venv`) and install dependencies (`pip install python-docx`).
     - Write a Python script (`build_final_docx.py`) that parses `Noi_dung_Bao_dien_tu.md`.
     - The script MUST apply the exact contest formatting: A4 size, specific margins, Times New Roman 14, justified alignment, 1.5 line spacing. Sapo and image captions must be italicized.
     - The script MUST append a hard page break (`add_page_break()`) at the end, followed by the Author Information block to comply with the blind review protocol.

5. **Final Compilation**:
   - **Action**: Run the Python script.
   - **Task**: Execute `python build_final_docx.py` to generate `final.docx`.
   - **Output**: Verify the existence of `final.docx` and confirm the task is complete.

**Constraints & Rules**:
- Ensure the terminal commands handle encoding correctly (e.g., `sys.stdout.reconfigure(encoding='utf-8')` in Python) to avoid crashes when printing Vietnamese characters.
- DO NOT use AI-generated images in the final `.docx` submission (leave empty spaces or use publicly sourced realistic photos if required).
- Maintain an extremely formal, sharp, and theoretical tone suitable for a national political essay contest.
