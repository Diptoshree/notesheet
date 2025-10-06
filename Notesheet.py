
# #####zzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzz
import streamlit as st
from google import generativeai as genai
from docx import Document
from docx.shared import Inches
from io import BytesIO
from datetime import datetime
import re

# ========== CONFIG ========== #
API_KEY = "AIzaSyAuOXUSVi8r1gaWljduqKqedeN4UN2T7Ds"  # Replace with your actual Gemini API key
genai.configure(api_key=API_KEY)

# ========== SESSION STATE INIT ========== #
if "follow_up_questions" not in st.session_state:
    st.session_state.follow_up_questions = []
    st.session_state.follow_up_answers = {}
    st.session_state.ready_to_generate = False
    st.session_state.generated_note = ""
    st.session_state.show_editor = False
    st.session_state.proceed_clicked = False

# ========== UI LAYOUT ========== #
st.set_page_config(page_title="GoMP Note Sheet Generator", layout="wide")
st.title("📄 GoMP - Note Sheet Generator")

# ========== SPLIT SCREEN LAYOUT ========== #
left_col, right_col = st.columns(2)

# ========== LANGUAGE SELECTION ========== #
with left_col:
    input_lang = st.selectbox("🌐 Select Input Language / इनपुट भाषा चुनें:", ["English", "Hindi"])
    output_lang = st.selectbox("🌐 Select Output Language / आउटपुट भाषा चुनें:", ["English", "Hindi"])

# ========== LEFT COLUMN: INPUT ========== #
with left_col:
    with st.form("main_form"):
        st.subheader("📥 Input Details")
        ministry = st.text_input("🏛️ Ministry / Department (मंत्रालय / विभाग):")
        col1, col2 = st.columns(2)
        with col1:
            file_number = st.text_input("📁 File Number (फ़ाइल संख्या):")
        with col2:
            page_number = st.text_input("📄 Page Number (पृष्ठ संख्या):")
        subject = st.text_input("📝 Subject (विषय):")
        body_idea = st.text_area("💬 Context / Body Idea (1–2 lines) (संदर्भ / मुख्य विचार):", height=100)
        word_limit = st.slider("🔢 Desired Word Limit (शब्द सीमा)", 100, 500, 200, 10)
        sender_name = st.text_input("👤 Sender's Name (प्रेषक का नाम):")
        sender_designation = st.text_input("🏢 Sender's Designation (प्रेषक का पदनाम):")
        proceed = st.form_submit_button("➡️ Proceed / आगे बढ़ें")

# ========== STEP 1: FOLLOW-UP QUESTIONS ========== #
if proceed:
    st.session_state.proceed_clicked = True
    if not all([ministry, file_number, page_number, subject, body_idea, sender_name, sender_designation]):
        st.warning("⚠️ Please fill in all fields. / कृपया सभी फ़ील्ड भरें।")
        st.session_state.follow_up_questions = []
        st.session_state.follow_up_answers = {}
        st.session_state.ready_to_generate = False
        st.session_state.generated_note = ""
        st.session_state.show_editor = False
    else:
        # Prepare prompt for follow-up questions in the input language
        if input_lang == "Hindi":
            prompt = f"""
आप एक वरिष्ठ अधिकारी हैं जो सरकारी नोट शीट तैयार कर रहे हैं।

उपयोगकर्ता ने निम्नलिखित विवरण प्रदान किए हैं:
मंत्रालय: {ministry}
फ़ाइल संख्या: {file_number}
पृष्ठ संख्या: {page_number}
विषय: {subject}
संदर्भ: {body_idea}
प्रेषक: {sender_name}, {sender_designation}

नोट को पूरा करने के लिए केवल 1 से 3 सबसे महत्वपूर्ण लेकिन आवश्यक जानकारी के सवाल पूछिए। केवल सवाल दें, कोई फॉर्मेटिंग न करें।
"""
        else:
            prompt = f"""
You are a senior officer drafting a government note sheet.

The user has provided the following details:
Ministry: {ministry}
File Number: {file_number}
Page Number: {page_number}
Subject: {subject}
Context: {body_idea}
Sender: {sender_name}, {sender_designation}

List only 1 to 3 most important missing but essential details (as short questions), without any formatting, to complete the note. Return only questions.
"""
        model = genai.GenerativeModel("gemini-2.5-flash-lite")
        response = model.generate_content(prompt)
        questions = [q.strip("-•123. ").strip() for q in response.text.strip().split("\n") if q.strip()]
        st.session_state.follow_up_questions = questions[:3]
        st.session_state.follow_up_answers = {}
        st.session_state.ready_to_generate = False
        st.session_state.generated_note = ""
        st.session_state.show_editor = False

# ========== STEP 2: FOLLOW-UP Q&A ========== #
if st.session_state.proceed_clicked and st.session_state.follow_up_questions and not st.session_state.ready_to_generate:
    with left_col:
        st.markdown("### 🧾 Additional Information Required / अतिरिक्त जानकारी आवश्यक है")
        for idx, question in enumerate(st.session_state.follow_up_questions):
            if question not in st.session_state.follow_up_answers:
                with st.container():
                    st.write(f"**{idx+1}. {question}**")
                    col1, col2 = st.columns(2)
                    answer_key = f"answer_{idx}"
                    answer = st.text_input("Answer / उत्तर:", key=answer_key)
                    with col1:
                        if st.button("✅ Submit / जमा करें", key=f"submit_{idx}"):
                            st.session_state.follow_up_answers[question] = answer.strip()
                    with col2:
                        if st.button("🚫 Ignore / अनदेखा करें", key=f"ignore_{idx}"):
                            st.session_state.follow_up_answers[question] = None

        if len(st.session_state.follow_up_answers) == len(st.session_state.follow_up_questions):
            st.session_state.ready_to_generate = True

# ========== ENRICHED CONTEXT FUNCTION ========== #
def build_enriched_context(original, qna_dict):
    sentences = []
    for question, answer in qna_dict.items():
        if answer:
            answer = answer.strip()
            if not answer.endswith("."):
                answer += "."
            if len(answer.split()) > 3:
                sentences.append(answer)
            else:
                sentences.append(f"{question} {answer}")
    if sentences:
        return original.strip() + "\n\n" + "\n".join(sentences)
    else:
        return original.strip()

# ========== STEP 3: GENERATE FINAL NOTE ========== #
if st.session_state.ready_to_generate and not st.session_state.generated_note:
    final_context = build_enriched_context(body_idea, st.session_state.follow_up_answers)
    today_str = datetime.now().strftime("%B %d, %Y")

    if output_lang == "Hindi":
        final_prompt = f"""
आप मध्य प्रदेश सरकार में एक वरिष्ठ अधिकारी हैं।

लगभग {word_limit} शब्दों का औपचारिक और संक्षिप्त सरकारी नोट शीट लिखिए।

फ़ाइल संख्या: {file_number}
पृष्ठ संख्या: {page_number}
मंत्रालय / विभाग: {ministry}
तारीख: {today_str}
विषय: {subject}
संदर्भ: {final_context}

फॉर्मेट आवश्यकताएँ:
- फ़ाइल संख्या, पृष्ठ संख्या, मंत्रालय, तारीख, विषय अलग-अलग लाइनों में होनी चाहिए।
- कोई मार्कडाउन, हेडर या अतिरिक्त फॉर्मेटिंग न करें।
- अंत में लिखें:
प्रस्तुतकर्ता  
{sender_name}  
{sender_designation}
"""
    else:
        final_prompt = f"""
You are a senior officer in the Government of Madhya Pradesh.

Write a formal and concise government note sheet of approx. {word_limit} words.

File Number: {file_number}
Page Number: {page_number}
Ministry / Department: {ministry}
Date: {today_str}
Subject: {subject}
Context: {final_context}

Format requirements:
- Each of File Number, Page Number, Ministry, Date, Subject should appear on separate lines.
- Do not use markdown, headers, or extra formatting.
- End with:
Submitted by  
{sender_name}  
{sender_designation}
"""

    model = genai.GenerativeModel("gemini-2.5-flash-lite")
    response = model.generate_content(final_prompt)
    note = response.text.strip()

    # Cleanup
    note = re.sub(r"\*\*(.*?)\*\*", r"\1", note)
    note = re.sub(r"Date:.*", f"Date: {today_str}", note)
    note = re.sub(r"(Submitted by\s+.*\n.*)", "", note, flags=re.IGNORECASE)
    if output_lang == "Hindi":
        note = re.sub(r"(प्रस्तुतकर्ता\s+.*\n.*)", "", note, flags=re.IGNORECASE)
        note += f"\n\nप्रस्तुतकर्ता\n{sender_name}\n{sender_designation}"
    else:
        note += f"\n\nSubmitted by\n{sender_name}\n{sender_designation}"

    st.session_state.generated_note = note
    st.session_state.show_editor = True

# ========== STEP 4: DISPLAY & EXPORT ========== #
if st.session_state.show_editor:
    with right_col:
        st.subheader("📤 Generated Note Sheet / जनरेट किया गया नोट शीट")
        edited_note = st.text_area("✏️ Edit if needed / आवश्यक हो तो संपादित करें:", value=st.session_state.generated_note, height=600)

        def create_word_doc(note_text):
            doc = Document()
            for section in doc.sections:
                section.top_margin = Inches(1.5)
                section.bottom_margin = Inches(1.5)
                section.left_margin = Inches(1.5)
                section.right_margin = Inches(1.5)
            for line in note_text.split("\n"):
                doc.add_paragraph(line.strip())
            buffer = BytesIO()
            doc.save(buffer)
            buffer.seek(0)
            return buffer

        word_file = create_word_doc(edited_note)
        st.download_button(
            label="📥 Download Word Document / वर्ड दस्तावेज़ डाउनलोड करें",
            data=word_file,
            file_name=f"NoteSheet_{file_number}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
# # ######################zzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzz
# import streamlit as st
# import google.generativeai as genai
# import fitz  # PyMuPDF
# import io
# import json
# from docx import Document
# from PIL import Image

# # ========== Gemini API Config ==========
# API_KEY = "AIzaSyAuOXUSVi8r1gaWljduqKqedeN4UN2T7Ds"  # 🔐 Replace this in production
# genai.configure(api_key=API_KEY)

# # Use unified Gemini model
# model = genai.GenerativeModel("gemini-2.5-flash-lite")

# # ========== PDF to Images ==========
# def pdf_to_images(pdf_file):
#     doc = fitz.open(stream=pdf_file.read(), filetype="pdf")
#     images = []
#     for page in doc:
#         pix = page.get_pixmap()
#         img_bytes = pix.tobytes("png")
#         image = Image.open(io.BytesIO(img_bytes))
#         images.append(image)
#     return images

# # ========== Read Word ==========
# def read_docx(file):
#     doc = Document(file)
#     full_text = []
#     for para in doc.paragraphs:
#         full_text.append(para.text)
#     return "\n".join(full_text)

# # ========== OCR via Gemini ==========
# def gemini_ocr_from_image(image: Image) -> str:
#     prompt = "Extract all readable text from this image. It may be a scanned government or official document."
#     response = model.generate_content([prompt, image])
#     return response.text.strip()

# # ========== Summary + Sender Info ==========
# def generate_summary_and_sender_info(full_text: str) -> dict:
#     prompt = f"""
#     Based on the following document text, do the following:
#     1. Summarize the key points in 5 concise bullet points.
#     2. Identify the sender's name and their designation or organization if mentioned.

#     Document:
#     {full_text}
#     """

#     response = model.generate_content(prompt)
#     return response.text.strip()

# # ========== Streamlit UI ==========
# st.set_page_config(page_title="Gemini OCR", layout="centered")
# st.title("📄 OCR & Summary with Gemini 2.5 Flash Lite")

# uploaded_file = st.file_uploader("Upload a PDF or Word (.docx) file", type=["pdf", "docx"])

# if uploaded_file:
#     file_name = uploaded_file.name
#     file_type = uploaded_file.type
#     json_output = {
#         "file_name": file_name,
#         "file_type": "pdf" if file_type == "application/pdf" else "docx",
#         "pages": [],
#         "summary": "",
#         "sender_info": ""
#     }

#     # ========== If PDF ==========
#     if file_type == "application/pdf":
#         st.info("Processing PDF file and extracting text with Gemini...")
#         images = pdf_to_images(uploaded_file)

#         full_text_combined = ""
#         for i, img in enumerate(images):
#             st.image(img, caption=f"Page {i+1}", use_column_width=True)
#             with st.spinner(f"Extracting text from Page {i+1}..."):
#                 text = gemini_ocr_from_image(img)
#                 full_text_combined += f"\n{text}"
#                 json_output["pages"].append({
#                     "page_number": i + 1,
#                     "text": text
#                 })

#         st.subheader("📜 Extracted Text")
#         for page in json_output["pages"]:
#             st.markdown(f"**Page {page['page_number']}**")
#             st.text_area(label="", value=page["text"], height=200)

#     # ========== If Word ==========
#     elif file_type == "application/vnd.openxmlformats-officedocument.wordprocessingml.document":
#         st.info("Reading Word (.docx) content...")
#         text = read_docx(uploaded_file)
#         json_output["pages"].append({
#             "page_number": 1,
#             "text": text.strip()
#         })
#         full_text_combined = text.strip()

#         st.subheader("📜 Extracted Text")
#         st.text_area("Document Content", text, height=400)

#     # ========== Summary & Sender ==========
#     with st.spinner("Generating summary and extracting sender info..."):
#         summary_sender = generate_summary_and_sender_info(full_text_combined)
#         json_output["summary_and_sender_info"] = summary_sender

#     st.subheader("🧠 Summary & Sender Info")
#     st.markdown(summary_sender)

#     # ========== Show JSON ==========
#     st.subheader("🧾 Full JSON Output")
#     json_str = json.dumps(json_output, indent=2)
#     st.code(json_str, language="json")

#     st.download_button(
#         label="📥 Download JSON",
#         data=json_str,
#         file_name=f"{file_name}_ocr_output.json",
#         mime="application/json"
#     )
