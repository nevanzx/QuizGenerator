import streamlit as st
import os
import io
import json
import re
import math
import time
import random
import tempfile
from typing import Optional, List, Any, Dict
from io import BytesIO

import docx
import pptx
import PyPDF2
from openpyxl import Workbook, load_workbook
import requests
import pandas as pd

# Placeholder for Gemini API. Make sure you have the library installed:
# pip install google-generativeai
try:
    import google.generativeai as genai
except ImportError:
    genai = None

# ---------------------- Helper functions ----------------------

def clean_json_response(response_text):
    """
    Ensure Gemini/DeepSeek response is a Python object (list or dict).
    Tries direct json.loads first, then attempts to extract the first balanced JSON array/object.
    """
    if isinstance(response_text, (list, dict)):
        return response_text

    if not isinstance(response_text, str):
        st.warning(f"Unexpected response type: {type(response_text)}")
        return None

    # strip code fences and whitespace
    s = response_text.strip()
    s = re.sub(r"^```[a-zA-Z]*\n", "", s).strip()
    s = re.sub(r"```$", "", s).strip()

    # direct attempt
    try:
        return json.loads(s)
    except json.JSONDecodeError:
        pass

    # helper: find balanced JSON by scanning for matching brackets
    def extract_and_parse(text, open_char, close_char):
        start = text.find(open_char)
        while start != -1:
            depth = 0
            for i in range(start, len(text)):
                if text[i] == open_char:
                    depth += 1
                elif text[i] == close_char:
                    depth -= 1
                    if depth == 0:
                        candidate = text[start:i+1]
                        try:
                            return json.loads(candidate)
                        except json.JSONDecodeError:
                            break  # break inner for-loop and try next start
            start = text.find(open_char, start + 1)
        return None

    # prefer arrays first (your top-level is an array)
    parsed = extract_and_parse(s, '[', ']')
    if parsed is not None:
        return parsed

    parsed = extract_and_parse(s, '{', '}')
    if parsed is not None:
        return parsed

    # final fallback: try to find first bracket and load from there
    m = re.search(r"(\[|\{)", s)
    if m:
        try:
            return json.loads(s[m.start():])
        except json.JSONDecodeError as e:
            st.warning("JSON parsing error after fallback: " + str(e))
            return None

    st.warning("No JSON found in response.")
    return None


# ---------------------- File/text extraction ----------------------

def extract_text_from_docx_bytes(file_bytes: bytes) -> str:
    """Extract text from a .docx file uploaded as bytes."""
    try:
        with tempfile.NamedTemporaryFile(delete=False, suffix=".docx") as tmp:
            tmp.write(file_bytes)
            tmp_path = tmp.name
        doc = docx.Document(tmp_path)
        text_content = "\n".join([p.text for p in doc.paragraphs if p.text.strip()])
    except Exception as e:
        st.error(f"Failed to extract text from docx: {e}")
        return ""
    finally:
        try:
            os.unlink(tmp_path)
        except Exception:
            pass
    return text_content.strip()


def extract_text_from_pptx_bytes(file_bytes: bytes) -> str:
    try:
        with tempfile.NamedTemporaryFile(delete=False, suffix=".pptx") as tmp:
            tmp.write(file_bytes)
            tmp_path = tmp.name
        prs = pptx.Presentation(tmp_path)
        text_content = ""
        for slide in prs.slides:
            for shape in slide.shapes:
                if hasattr(shape, "text"):
                    text_content += shape.text + "\n"
    except Exception as e:
        st.error(f"Failed to extract text from pptx: {e}")
        return ""
    finally:
        try:
            os.unlink(tmp_path)
        except Exception:
            pass
    return text_content.strip()


def extract_text_from_pdf_bytes(file_bytes: bytes) -> str:
    try:
        with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp:
            tmp.write(file_bytes)
            tmp_path = tmp.name
        text_content = ""
        with open(tmp_path, 'rb') as file:
            pdf_reader = PyPDF2.PdfReader(file)
            for page in pdf_reader.pages:
                ptext = page.extract_text() or ""
                text_content += ptext + "\n"
    except Exception as e:
        st.error(f"Failed to extract text from pdf: {e}")
        return ""
    finally:
        try:
            os.unlink(tmp_path)
        except Exception:
            pass
    return text_content.strip()


def extract_text_from_xlsx_bytes(file_bytes: bytes) -> str:
    try:
        with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
            tmp.write(file_bytes)
            tmp_path = tmp.name
        wb = load_workbook(tmp_path, data_only=True)
        text_content = ""
        for sheet in wb.worksheets:
            for row in sheet.iter_rows():
                for cell in row:
                    if cell.value is not None:
                        text_content += str(cell.value) + " "
        text_content = text_content.strip() + "\n"
    except Exception as e:
        st.error(f"Failed to extract text from xlsx: {e}")
        return ""
    finally:
        try:
            os.unlink(tmp_path)
        except Exception:
            pass
    return text_content.strip()


def extract_text(filepath: Optional[str]=None, uploaded_file: Optional[Any]=None) -> str:
    """Wrapper that accepts either a local filepath or a Streamlit-uploaded file-like object."""
    if uploaded_file is not None:
        # streamlit's UploadedFile has getvalue()
        b = uploaded_file.read()
        name = getattr(uploaded_file, 'name', '')
        if name.endswith('.docx'):
            return extract_text_from_docx_bytes(b)
        elif name.endswith('.pptx'):
            return extract_text_from_pptx_bytes(b)
        elif name.endswith('.pdf'):
            return extract_text_from_pdf_bytes(b)
        elif name.endswith('.xlsx'):
            return extract_text_from_xlsx_bytes(b)
        else:
            st.warning('Unsupported uploaded file type: ' + name)
            return ""
    elif filepath is not None:
        # fallback for local filepath usage
        if filepath.endswith('.docx'):
            try:
                doc = docx.Document(filepath)
                return "\n".join([p.text for p in doc.paragraphs if p.text.strip()])
            except Exception as e:
                st.error(f"Failed to extract text from {filepath}: {e}")
                return ""
        elif filepath.endswith('.pptx'):
            try:
                prs = pptx.Presentation(filepath)
                text_content = ""
                for slide in prs.slides:
                    for shape in slide.shapes:
                        if hasattr(shape, 'text'):
                            text_content += shape.text + "\n"
                return text_content.strip()
            except Exception as e:
                st.error(f"Failed to extract text from {filepath}: {e}")
                return ""
        elif filepath.endswith('.pdf'):
            try:
                with open(filepath, 'rb') as file:
                    pdf_reader = PyPDF2.PdfReader(file)
                    text_content = ''
                    for page in pdf_reader.pages:
                        text_content += (page.extract_text() or '') + '\n'
                    return text_content.strip()
            except Exception as e:
                st.error(f"Failed to extract text from {filepath}: {e}")
                return ""
        elif filepath.endswith('.xlsx'):
            try:
                wb = load_workbook(filepath, data_only=True)
                text_content = ''
                for sheet in wb.worksheets:
                    for row in sheet.iter_rows():
                        for cell in row:
                            if cell.value is not None:
                                text_content += str(cell.value) + ' '
                return text_content.strip()
            except Exception as e:
                st.error(f"Failed to extract text from {filepath}: {e}")
                return ""
    return ""


# ---------------------- API call helpers ----------------------

def call_gemini(api_key: str, model: str, prompt: str) -> Optional[str]:
    """
    Calls the Gemini API with advanced retry and key-rotation logic for 429 quota errors.
    - Rotates through all Gemini API keys on quota errors.
    - Collects retry delays and applies the minimum + 2s wait if all keys are exhausted.
    - Shows partial API keys for debugging (first 4 + last 4 chars).
    """
    if not genai:
        st.error("Gemini API library not found. Install google-generativeai for Gemini support.")
        return None

    keys = st.session_state.api_keys.get("gemini", []) or [api_key]
    if not keys:
        st.error("No Gemini API keys configured.")
        return None

    max_global_retries = 5  # number of full key rotation cycles

    for cycle in range(max_global_retries):
        retry_delays = {}
        st.info(f"🔁 Starting Gemini retry cycle {cycle + 1}/{max_global_retries}...")

        for idx, key in enumerate(keys):
            key_short = f"{key[:4]}...{key[-4:]}"  # safe partial display
            st.info(f"🔑 Trying Gemini key {idx + 1}/{len(keys)} — {key_short}")

            try:
                genai.configure(api_key=key)
                llm = genai.GenerativeModel(model)
                response = llm.generate_content(prompt)
                st.success(f"✅ Success using key {key_short}")
                return response.text

            except Exception as e:
                error_msg = str(e)

                # --- Handle 429 Quota Exceeded ---
                if "429" in error_msg and "Quota exceeded" in error_msg:
                    import re
                    match = re.search(r"retry_delay\s*{\s*seconds:\s*([\d\.]+)", error_msg)
                    delay_sec = float(match.group(1)) if match else 5.0
                    retry_delays[key] = delay_sec
                    st.warning(f"⚠️ Quota exceeded for key {key_short} (delay: {delay_sec:.1f}s)")
                    continue  # try next key

                else:
                    st.error(f"❌ Gemini API error with key {key_short}: {e}")
                    return None

        # --- If all keys failed with 429s ---
        if retry_delays:
            min_delay = min(retry_delays.values()) + 2.0
            st.warning(f"🕒 All Gemini keys at quota. Retrying in {min_delay:.1f} seconds...")
            import time
            time.sleep(min_delay)
        else:
            break  # no 429s, stop retrying

    st.error("❌ Gemini API failed after all retries and key rotations.")
    return None


def call_deepseek(api_key: str, model: str, prompt: str) -> Optional[str]:
    """
    Call DeepSeek API for chat and reasoning models.
    """
    try:
        url = "https://api.deepseek.com/chat/completions"
        headers = {
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json"
        }
        payload = {
            "model": model,
            "messages": [
                {"role": "system", "content": "You are a quiz-generator assistant."},
                {"role": "user", "content": prompt}
            ],
            "temperature": 0.0
        }

        resp = requests.post(url, headers=headers, json=payload, timeout=120)
        resp.raise_for_status()
        data = resp.json()

        # Handle both models
        if model == "deepseek-chat":
            return data["choices"][0]["message"]["content"]
        elif model == "deepseek-reasoner":
            reasoning = data["choices"][0].get("reasoning_content", "")
            final_answer = data["choices"][0]["message"]["content"]
            return f"{reasoning}\n\n{final_answer}".strip()

    except requests.HTTPError as he:
        st.error(f"DeepSeek HTTP Error: {he} — {getattr(he, 'response', '')}")
        return None
    except Exception as e:
        st.error(f"DeepSeek Error: {e}")
        return None

# ---------------------- Exam period detection ----------------------

def get_exam_period(filename: str, term: str, summer_last_week_str: str) -> str:
    import re
    match = re.search(r'week (\d+)', filename, re.IGNORECASE)
    if not match:
        return ""

    week_num = int(match.group(1))
    if term == "Semester":
        if 1 <= week_num <= 5:
            return "Prelim"
        elif 7 <= week_num <= 11:
            return "Midterm"
        elif 13 <= week_num <= 17:
            return "Finals"
    elif term == "Summer":
        import re
        try:
            last_midterm_week = int(re.search(r'(\d+)', summer_last_week_str).group(1))
            if 1 <= week_num <= last_midterm_week:
                return "Midterm"
            elif (last_midterm_week + 1) <= week_num <= 17:
                return "Finals"
        except Exception:
            pass
    return ""


# ---------------------- Prompt generation ----------------------

def generate_prompt(q_type, mc_subtype, situational_text, difficulty, num_items, words_per_choice, words_per_question, body_text, model=None):
    """Dynamically generates the prompt for the Gemini API with stricter JSON enforcement if using Pro."""

    rules = []
    if words_per_question > 0:
        rules.append(f"- The 'QUESTION' must be approximately {words_per_question} words long.")

    if q_type == "Multiple Choice":
        subtype_rules = {
            "Best Answer": "Create standard best-answer multiple choice questions.",
            "Negative": "At least one option should be worded as an incorrect/NOT statement.",
            "Complex": "Questions should be scenario-based or case-type requiring higher-order thinking.",
            "Analogy": "Questions should be in analogy format (A is to B as C is to ?).",
            "Assertion-Reason": "Use Assertion (A) and Reason (R) type format, where the answer explains their relationship.",
            "Problem Solving": "Questions should primarily focus on calculations only based on the provided text."
        }
        extra_rule = subtype_rules.get(mc_subtype, "Create standard best-answer multiple choice questions.")

        if words_per_choice > 0:
            rules.append(f"- Each choice (A, B, C, D) must be approximately {words_per_choice} words long and plausible.")
        else:
            rules.append("- The word count for each choice (A, B, C, D) can be determined by you, but all four choices must have a similar, plausible word count.")

        rules.extend([
            '- The "Answer" must be only the letter: "A", "B", "C", or "D".',
            '- Do not use "None of the above" or "All of the above".',
            '- Do not reference the source text (e.g., "according to the text").',
            '- "Type of Question" must be "Multiple Choice".',
            '- "Taxonomy" must be one of: [Remembering, Understanding, Applying, Analyzing, Evaluating, Creating].',
            '- Subject code, Exam Period, Description must be empty strings.'
            '- Every Question must structurally different from each other.'
        ])
        rules_string = "\n".join(rules)

        # Stricter JSON handling for Pro
        if model == "gemini-2.5-pro":
            return f"""
            Create {num_items} {situational_text} {q_type} quiz questions ({mc_subtype} type) from the following text.
            Difficulty: {difficulty}.

            {extra_rule}

            Return ONLY a valid JSON array with no explanations or extra text.
            STRICTLY output only this structure, nothing else:
            [
            {{
                "Subject Code": "",
                "Description": "",
                "Exam Period": "",
                "Learning Outcome": "string",
                "Topic": "string",
                "QUESTION": "string",
                "Type of Question": "Multiple Choice",
                "Taxonomy": "string",
                "Choice A": "string",
                "Choice B": "string",
                "Choice C": "string",
                "Choice D": "string",
                "Answer": "A"
            }}
            ]

            ⚠️ Rules:
            {rules_string}

            Text source:
            {body_text}
            """
        else:
            return f"""
            Create {num_items} {situational_text} {q_type} quiz questions ({mc_subtype} type) from the following text.
            Difficulty: {difficulty}.

            {extra_rule}

            Return ONLY a valid JSON array of objects, with no explanations.
            Each object must have these keys: "Subject Code", "Description", "Exam Period", "Learning Outcome", "Topic",
            "QUESTION", "Type of Question", "Taxonomy", "Choice A", "Choice B", "Choice C", "Choice D", "Answer".

            ⚠️ Rules:
            {rules_string}

            Text source:
            {body_text}
            """

    else:  # Covers all other question types
        rules.extend([
            '- Do NOT include multiple-choice style options (A, B, C, D).',
            '- For "True or False", the Answer must be only "True" or "False".',
            '- Do not reference the source text (e.g., "according to the text").',
            '- "Taxonomy" must be one of: [Remembering, Understanding, Applying, Analyzing, Evaluating, Creating].',
            '- Subject code, Exam Period, Description must be empty strings.'
            '- Every Question must structurally different from each other.'
            '- Problem solving questions must include a step-by-step solution in the "Answer" field.'
        ])
        rules_string = "\n".join(rules)

        if model == "gemini-2.5-pro":
            return f"""
            Create {num_items} {situational_text} {q_type} quiz questions from the following text.
            Difficulty: {difficulty}.

            Return ONLY a valid JSON array with no explanations or extra text.
            Each object must have these keys: "Subject Code", "Description", "Exam Period", "Learning Outcome", "Topic",
            "QUESTION", "Type of Question", "Taxonomy", "Answer".

            ⚠️ Rules:
            {rules_string}

            Text source:
            {body_text}
            """
        else:
            return f"""
            Create {num_items} {situational_text} {q_type} quiz questions from the following text.
            Difficulty: {difficulty}.

            Return ONLY a valid JSON array of objects, with no explanations.
            Each object must have these keys: "Subject Code", "Description", "Exam Period", "Learning Outcome", "Topic",
            "QUESTION", "Type of Question", "Taxonomy", "Answer".

            ⚠️ Rules:
            {rules_string}

            Text source:
            {body_text}
            """


# ---------------------- Streamlit UI Setup ----------------------

def main():
    st.set_page_config(page_title="Quiz Generator (Gemini/DeepSeek)", layout="wide")

    # ---- Initialize session variables ----
    for key, default in {
        "generated_quiz": [],
        "uploaded_files": [],
        "config": {},
        "api_keys": {"gemini": [], "deepseek": []}
    }.items():
        if key not in st.session_state:
            st.session_state[key] = default

    # ---- Sidebar ----
    st.sidebar.title("⚙️ Settings")

    st.sidebar.subheader("API Configuration")
    api_key = st.sidebar.text_input("Enter API Key", type="password")
    api_key_file = st.sidebar.file_uploader("Upload API Key JSON (optional)", type=["json"])
    if api_key_file:
        try:
            api_keys = json.load(api_key_file)
            st.session_state.api_keys = api_keys
            st.sidebar.success("API keys loaded successfully!")
        except Exception as e:
            st.sidebar.error(f"Failed to parse JSON: {e}")

    model = st.sidebar.selectbox("Select Model", [
        "gemini-2.5-flash", "gemini-2.5-pro", "gemini-2.0-flash",
        "deepseek-chat", "deepseek-reasoner"
    ])
    delay = st.sidebar.number_input("Delay (seconds)", min_value=0.0, max_value=60.0, value=2.0, step=0.5)

    st.sidebar.subheader("Quiz Configuration")
    q_type = st.sidebar.selectbox("Quiz Type", [
        "Multiple Choice", "Identification", "Short Answer",
        "Problem solving and Calculations with solution", "True or False", "Modified True or False"
    ])
    if q_type == "Multiple Choice":
        mc_subtype = st.sidebar.selectbox(
            "Multiple Choice Subtype",
            ["Best Answer", "Negative", "Complex", "Analogy", "Assertion-Reason", "Problem Solving"],
            index=0
        )
    else:
        mc_subtype = None
    diff = st.sidebar.selectbox("Difficulty", ["Easy", "Medium", "Hard"])
    term = st.sidebar.selectbox("Term", ["Semester", "Summer"])

    if term == "Summer":
        summer_week = st.sidebar.selectbox("Summer Midterm Last Week", ["Week 7", "Week 8", "Week 9", "Week 10"])
    else:
        summer_week = ""  # Not used for Semester

    num_items = st.sidebar.number_input("Items per File", min_value=1, max_value=50, value=10)
    words_per_question = st.sidebar.number_input("Words per Question (0=auto)", min_value=0, max_value=100, value=0)
    words_per_choice = st.sidebar.number_input("Words per Choice (0=auto)", min_value=0, max_value=50, value=0)
    situational = st.sidebar.checkbox("Situational Questions")
    export_format = st.sidebar.selectbox("Export Format", ["Excel", "Word"])

    # Append to existing Excel
    append_existing = False
    existing_excel = None
    if export_format == "Excel":
        append_existing = st.sidebar.checkbox("Append to existing Excel file")
        if append_existing:
            existing_excel = st.sidebar.file_uploader("Select Excel file to append to", type=["xlsx"])
            st.sidebar.caption("If a file is selected, new quiz data will be added directly — no download needed.")

    st.session_state.config = dict(
        api_key=api_key,
        model=model,
        delay=delay,
        q_type=q_type,
        diff=diff,
        term=term,
        summer_week=summer_week,
        num_items=num_items,
        words_per_question=words_per_question,
        words_per_choice=words_per_choice,
        situational=situational,
        export_format=export_format,
        append_existing=append_existing,
        existing_excel=existing_excel,
        mc_subtype=mc_subtype  # ✅ new addition
    )

    st.sidebar.divider()
    uploaded_files = st.sidebar.file_uploader("Upload Files", type=["docx", "pptx", "pdf", "xlsx"], accept_multiple_files=True)
    st.session_state.uploaded_files = uploaded_files

    if st.sidebar.button("🚀 Generate Quiz"):
        generate_quiz()

    # ---- Main page ----
    st.title("🧠 Quiz Generator (Gemini / DeepSeek)")
    st.markdown("Generate quizzes automatically from documents using AI.")

    if st.session_state.generated_quiz:
        results_tab()
    else:
        st.info("Upload files and click **Generate Quiz** to start.")


def get_next_gemini_key():
    keys = st.session_state.api_keys.get("gemini", [])
    if not keys:
        return st.session_state.config["api_key"]
    idx = st.session_state.get("gemini_index", 0)
    key = keys[idx]
    st.session_state["gemini_index"] = (idx + 1) % len(keys)
    return key


def filter_invalid_questions(batch):
    import re
    rejection_pattern = re.compile(r'\b(text|discussion|module|lecture|presentation|document|file|passage)\b', re.IGNORECASE)
    return [q for q in batch if not rejection_pattern.search(q.get("QUESTION", ""))]


def retry_invalid_answers(model, api_key, invalid_batch):
    retry_prompt = (
        "Determine the correct letter answer (A, B, C, or D) for each question below. "
        "Respond ONLY as valid JSON list: "
        '[{"index": <number>, "Answer": "A"}].\n\n'
    )
    for i, q in enumerate(invalid_batch, start=1):
        retry_prompt += f"{i}. {q['QUESTION']}\n"
        for c in ["A", "B", "C", "D"]:
            retry_prompt += f"   {c}. {q.get(f'Choice {c}', '')}\n"
        retry_prompt += "\n"

    response = call_deepseek(api_key, model, retry_prompt) if model.startswith("deepseek") else call_gemini(api_key, model, retry_prompt)
    corrections = clean_json_response(response)
    if not isinstance(corrections, list):
        return invalid_batch
    for i, corr in enumerate(corrections):
        if i < len(invalid_batch) and corr.get("Answer", "").strip().upper() in {"A", "B", "C", "D"}:
            invalid_batch[i]["Answer"] = corr["Answer"].strip().upper()
    return invalid_batch


def verify_questions(api_key, model, all_quiz_data):
    """
    Verifies generated quiz questions for correctness, valid answers,
    and Bloom's Taxonomy classification (in -ing form) before exporting.
    Invalid questions are excluded from the final pool.
    """

    import math
    verified_data = []
    batch_size = 12 if "gemini" in model else 8
    total_batches = math.ceil(len(all_quiz_data) / batch_size)
    st.write(f"🔍 Starting verification of {len(all_quiz_data)} questions in {total_batches} batches...")

    for i in range(0, len(all_quiz_data), batch_size):
        batch = all_quiz_data[i:i + batch_size]
        st.write(f"\n🧾 Verifying batch {i // batch_size + 1}/{total_batches}...")

        # --- Detect if batch is MC or non-MC ---
        is_multiple_choice = all(
            all(k in q for k in ["Choice A", "Choice B", "Choice C", "Choice D"])
            for q in batch
        )

        if is_multiple_choice:
            # --- Existing Multiple Choice Verification ---
            verify_prompt = (
                "You are a quiz evaluator and taxonomy expert.\n\n"
                "Your task:\n"
                "- Verify the correctness and consistency of the following multiple-choice questions.\n"
                "- Ensure the QUESTION is meaningful and clear.\n"
                "- Check that all four choices are relevant.\n"
                "- Verify if the given Answer matches the correct choice.\n"
                "- Identify the most appropriate Bloom's Taxonomy category in -ing form.\n\n"
                "Return ONLY valid JSON like this:\n"
                '[{"index": 1, "is_valid": true, "corrected_answer": "B", "taxonomy": "Applying", "notes": "Answer verified."}]\n\n'
                "Questions:\n"
            )

            for j, q in enumerate(batch, start=1):
                verify_prompt += f"{j}. {q['QUESTION']}\n"
                verify_prompt += f"A. {q.get('Choice A', '')}\n"
                verify_prompt += f"B. {q.get('Choice B', '')}\n"
                verify_prompt += f"C. {q.get('Choice C', '')}\n"
                verify_prompt += f"D. {q.get('Choice D', '')}\n"
                verify_prompt += f"Given Answer: {q.get('Answer', '')}\n\n"

        else:
            # --- New Non-MC Verification ---
            verify_prompt = (
                "You are a quiz validation assistant.\n\n"
                "Your task:\n"
                "- Check if each question is meaningful and grammatically correct.\n"
                "- Check if the given Answer is relevant and matches the question type.\n"
                "- Identify the appropriate Bloom’s Taxonomy category (in -ing form).\n\n"
                "Return ONLY valid JSON like this:\n"
                '[{"index": 1, "is_valid": true, "taxonomy": "Understanding", "notes": "Answer relevant and correct."}]\n\n'
                "Questions:\n"
            )

            for j, q in enumerate(batch, start=1):
                verify_prompt += f"{j}. {q['QUESTION']}\n"
                verify_prompt += f"Answer: {q.get('Answer', '')}\n\n"

        # --- Call model ---
        try:
            if "deepseek" in model:
                response_text = call_deepseek(api_key, model, verify_prompt)
            else:
                response_text = call_gemini(api_key, model, verify_prompt)
        except Exception as e:
            st.write(f"⚠️ API error during verification batch {i // batch_size + 1}: {e}")
            continue

        # --- Parse and clean ---
        results = clean_json_response(response_text)
        if not isinstance(results, list):
            st.write(f"⚠️ Invalid verification response format in batch {i // batch_size + 1}. Skipping batch.")
            continue

        # --- Merge verification results ---
        for idx, result in enumerate(results):
            if idx >= len(batch):
                continue
            q = batch[idx]

            # Only include valid questions
            if result.get("is_valid", False):
                corrected = result.get("corrected_answer", "").strip().upper()
                if corrected:
                    q["Answer"] = corrected

                # ✅ Overwrite generated taxonomy with verified taxonomy
                verified_taxonomy = result.get("taxonomy", "").strip().capitalize()

                if verified_taxonomy:
                    if not verified_taxonomy.endswith("ing"):
                        verified_taxonomy += "ing"
                    q["Taxonomy"] = verified_taxonomy  # overwrite old taxonomy completely
                else:
                    q["Taxonomy"] = "Unclassified"

                q["Verification Notes"] = result.get("notes", "")
                verified_data.append(q)
            else:
                # 🚫 Remove invalid question from pool (do not retry)
                st.write(f"❌ Removing invalid question: {q.get('QUESTION', '')[:80]}...")
                continue


        # 🕒 Optional delay between verification batches
        delay = st.session_state.config.get('delay', 0)
        if delay > 0:
            st.write(f"⏳ Waiting {delay} seconds before next verification batch...")
            time.sleep(delay)

        st.write(f"✅ Batch {i // batch_size + 1} verified: {len(verified_data)} valid so far.")
    st.write(f"\n🎯 Verification complete. {len(verified_data)}/{len(all_quiz_data)} questions passed verification.")
    return verified_data


def append_to_existing_excel(existing_bytes, quiz_data, q_type):
    from io import BytesIO
    wb = load_workbook(filename=BytesIO(existing_bytes))
    ws = wb.active
    headers = [cell.value for cell in ws[1]]
    for q in quiz_data:
        ws.append([q.get(h, "") for h in headers])
    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio


# ---------------------- Quiz generation and export ----------------------


def apply_answer_distribution_and_add_text(all_quiz_data):
    letters = ["A", "B", "C", "D"]
    previous_answer = random.choice(letters)

    for q in all_quiz_data:
        if q.get("Type of Question") != "Multiple Choice":
            continue

        current_correct = q.get("Answer", "").strip().upper()
        if current_correct not in letters:
            continue

        weights = [(0.15 if l == previous_answer else 0.85/3) for l in letters]
        new_answer = random.choices(letters, weights=weights, k=1)[0]

        if new_answer != current_correct:
            old_choice_key, new_choice_key = f"Choice {current_correct}", f"Choice {new_answer}"
            q[old_choice_key], q[new_choice_key] = q[new_choice_key], q[old_choice_key]
            q["Answer"] = new_answer

        q["Correct answer in Words"] = q.get(f"Choice {q['Answer']}", "")
        previous_answer = q["Answer"]

    return all_quiz_data


def save_to_excel_bytes(quiz_data, q_type):
    headers = [
        "Subject Code", "Description", "Exam Period", "Learning Outcome", "Topic",
        "QUESTION", "Type of Question", "Taxonomy",
    ]

    if q_type == "Multiple Choice":
        headers += ["Choice A", "Choice B", "Choice C", "Choice D", "Answer", "Correct answer in Words"]
    else:
        headers += ["Answer"]

    wb = Workbook()
    ws = wb.active
    ws.append(headers)

    for q in quiz_data:
        row = [q.get(h, "") for h in headers]
        ws.append(row)

    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio


def save_to_word_bytes(quiz_data):
    doc = docx.Document()
    doc.add_heading("Generated Quiz", level=1)
    for i, q in enumerate(quiz_data, 1):
        doc.add_paragraph(f"{i}. {q.get('QUESTION', '')}", style="List Number")
        for opt in ["Choice A", "Choice B", "Choice C", "Choice D"]:
            if q.get(opt):
                doc.add_paragraph(f"    {opt[-1]}. {q[opt]}")
        p = doc.add_paragraph()
        p.add_run(f"Answer: {q.get('Answer', '')}").bold = True
    bio = BytesIO()
    doc.save(bio)
    bio.seek(0)
    return bio


def generate_quiz():
    config = st.session_state.config
    uploaded_files = st.session_state.uploaded_files

    if not uploaded_files:
        st.error("Please upload files first.")
        return

    # Use key rotation if Gemini Pro selected
    if config['model'] == "gemini-2.5-pro":
        api_key = get_next_gemini_key()
    else:
        api_key = config['api_key']

    if not api_key:
        st.error("Please enter an API key.")
        return

    progress_bar = st.progress(0)
    all_quiz_data = []

    total_files = len(uploaded_files)
    total_batches = math.ceil(config['num_items'] / 10)
    total_calls = total_files * total_batches

    current_call = 0

    for file in uploaded_files:
        file_text = extract_text(uploaded_file=file)
        if not file_text:
            continue

        base_name = file.name
        topic_name = base_name.split('.')[0]
        exam_period = get_exam_period(base_name, config['term'], config['summer_week'])

        for loop_num in range(total_batches):
            current_call += 1
            questions_this_loop = min(10, config['num_items'] - loop_num * 10)

            mc_subtype = st.session_state.config.get("mc_subtype", "Best Answer")
            situational_text = "situational" if config['situational'] else ""

            prompt = generate_prompt(
                config['q_type'], mc_subtype, situational_text, config['diff'], questions_this_loop,
                config['words_per_choice'], config['words_per_question'], file_text, config['model']
            )

            if config['model'].startswith('deepseek'):
                response = call_deepseek(api_key, config['model'], prompt)
            else:
                response = call_gemini(api_key, config['model'], prompt)

            parsed = clean_json_response(response)
            if isinstance(parsed, list):
                # #############################################################
                # ### START: Auto-reject feature implementation ###
                # #############################################################
                filtered_batch = filter_invalid_questions(parsed)

                # --- Validate each MC question and retry if missing answer ---
                if config['q_type'] == "Multiple Choice":
                    valid_choices = {"A", "B", "C", "D"}
                    final_batch = []
                    invalid_batch = []

                    for q in filtered_batch:
                        ans = str(q.get("Answer", "")).strip().upper()
                        if ans not in valid_choices or not all(q.get(f"Choice {c}", "").strip() for c in valid_choices):
                            invalid_batch.append(q)
                        else:
                            final_batch.append(q)

                    # --- Retry phase for invalid MC questions ---
                    if invalid_batch:
                        retry_prompt = "Determine the correct letter answer (A, B, C, or D) for each question below. " \
                                       "Respond ONLY as valid JSON list of objects: " \
                                       '[{"index": <number>, "Answer": "A"}].\n\n'

                        for i, q in enumerate(invalid_batch, start=1):
                            retry_prompt += f"{i}. {q['QUESTION']}\n"
                            for c in valid_choices:
                                retry_prompt += f"   {c}. {q[f'Choice {c}']}\n"
                            retry_prompt += "\n"

                        # Apply delay before retry if set
                        if config['delay'] > 0:
                            time.sleep(config['delay'])

                        if config['model'].startswith("deepseek"):
                            retry_response = call_deepseek(api_key, config['model'], retry_prompt)
                        else:
                            retry_response = call_gemini(api_key, config['model'], retry_prompt)

                        corrected = clean_json_response(retry_response)
                        if isinstance(corrected, list):
                            for i, corr in enumerate(corrected):
                                if i < len(invalid_batch) and corr.get("Answer", "").strip().upper() in valid_choices:
                                    invalid_batch[i]["Answer"] = corr["Answer"].strip().upper()
                                    final_batch.append(invalid_batch[i])
                    else:
                        final_batch = filtered_batch

                    # --- Apply configurable delay ---
                    if config['delay'] > 0:
                        time.sleep(config['delay'])
                    for q in final_batch:
                        q['Topic'] = topic_name
                        q['Exam Period'] = exam_period
                        all_quiz_data.append(q)
                    # #############################################################
                    # ### END: Auto-reject feature implementation ###
                    # #############################################################
                else:
                    for q in filtered_batch:
                        q['Topic'] = topic_name
                        q['Exam Period'] = exam_period
                        all_quiz_data.append(q)

            progress_bar.progress(current_call / total_calls)

            if config['delay'] > 0:
                time.sleep(config['delay'])

    all_quiz_data = apply_answer_distribution_and_add_text(all_quiz_data)

    # Verify questions before saving
    all_quiz_data = verify_questions(api_key, config['model'], all_quiz_data)

    st.session_state.generated_quiz = all_quiz_data

    st.success(f"Generated {len(all_quiz_data)} quiz items successfully!")


def results_tab():
    if not st.session_state.generated_quiz:
        st.info("No generated quiz yet. Go to the Generate tab to create one.")
        return

    quiz_data = st.session_state.generated_quiz
    st.subheader(f"Generated {len(quiz_data)} Questions Preview")

    df = pd.DataFrame(quiz_data)
    st.dataframe(df.head(20))

    export_format = st.session_state.config['export_format']

    if export_format == 'Excel':
        append_existing = st.session_state.config.get("append_existing", False)
        existing_excel = st.session_state.config.get("existing_excel", None)

        if append_existing and existing_excel:
            try:
                # ✅ Append new quiz data in memory
                updated_file = append_to_existing_excel(existing_excel.getvalue(), quiz_data, st.session_state.config['q_type'])

                # ✅ Provide updated file for user to download
                st.success(f"✅ Successfully merged {len(quiz_data)} questions into {existing_excel.name}.")
                st.download_button(
                    label=f"⬇️ Download Updated File ({existing_excel.name})",
                    data=updated_file,
                    file_name=existing_excel.name,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            except Exception as e:
                st.error(f"❌ Failed to update existing Excel file: {e}")
        else:
            bio = save_to_excel_bytes(quiz_data, st.session_state.config['q_type'])
            st.download_button(
                label="⬇️ Download New Excel",
                data=bio,
                file_name="Generated_Quiz.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
    else:
        bio = save_to_word_bytes(quiz_data)
        st.download_button(
            label="Download Word",
            data=bio,
            file_name="Generated_Quiz.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )


if __name__ == "__main__":
    main()