import streamlit as st
import hashlib
import os
from jamaibase import JamAI, protocol as p
from docx import Document
from docx.shared import Pt
from io import BytesIO
from tempfile import NamedTemporaryFile
from PIL import Image
import base64
from PyPDF2 import PdfReader   # <-- add this line


# ---------------- PAGE CONFIG (only once, at the very top) ----------------
st.set_page_config(
    page_title="5-H4WN.ai",
    page_icon="📝",
    layout="wide"
)

# ---------------- UTILS ----------------
def make_hashes(password):
    return hashlib.sha256(str.encode(password)).hexdigest()

def check_hashes(password, hashed_text):
    return make_hashes(password) == hashed_text

def load_users(file_path="users.txt"):
    users = {}
    if os.path.exists(file_path):
        with open(file_path, "r") as f:
            for line in f:
                line = line.strip()
                if line:
                    parts = line.split(",", 2)
                    if len(parts) == 3:
                        username, hashed, role = parts
                        users[username] = {"password": hashed, "role": role}
    return users

def save_user(username, hashed_password, role, file_path="users.txt"):
    with open(file_path, "a") as f:
        f.write(f"{username},{hashed_password},{role}\n")

# ---------------- SESSION STATE ----------------
if "logged_in" not in st.session_state:
    st.session_state.logged_in = False
if "username" not in st.session_state:
    st.session_state.username = ""
if "role" not in st.session_state:
    st.session_state.role = ""

# ---------------- LOAD USERS ----------------
users_db = load_users()

# ---------------- AUTHENTICATION ----------------
if not st.session_state.logged_in:
    st.title("🔒 5-H4WN.ai Authentication")

    option = st.selectbox("Choose an option", ["Login", "Sign Up"])
    roles = ["Analyst"]

    if option == "Sign Up":
        st.subheader("Create a New Account")
        new_username = st.text_input("Choose a username")
        new_password = st.text_input("Choose a password", type="password")
        confirm_password = st.text_input("Confirm password", type="password")
        new_role = st.selectbox("Select your role", roles)

        if st.button("Sign Up"):
            if new_username.strip() == "" or new_password.strip() == "":
                st.warning("⚠️ Username and password cannot be empty.")
            elif new_username in users_db:
                st.error("❌ Username already exists. Please choose another.")
            elif new_password != confirm_password:
                st.error("❌ Passwords do not match.")
            else:
                hashed_pw = make_hashes(new_password)
                save_user(new_username, hashed_pw, new_role)
                users_db[new_username] = {"password": hashed_pw, "role": new_role}
                st.success("✅ Account created! Please login now.")
                st.stop()  # stop here to refresh UI

    elif option == "Login":
        st.subheader("Please log in to continue")
        username = st.text_input("Username")
        password = st.text_input("Password", type="password")
        selected_role = st.selectbox("Select your role", roles)

        if st.button("Login"):
            if username in users_db:
                user = users_db[username]
                if check_hashes(password, user["password"]) and selected_role == user["role"]:
                    st.session_state.logged_in = True
                    st.session_state.username = username
                    st.session_state.role = selected_role
                    st.success(f"✅ Welcome back, {username} ({selected_role})!")
                    st.stop()  # stop here to refresh UI
                else:
                    st.error("❌ Invalid username, password, or role.")
            else:
                st.error("❌ Invalid username, password, or role.")

    st.stop()

# ---------------- LOGOUT ----------------
st.sidebar.success(f"Logged in as: {st.session_state.username} ({st.session_state.role})")
if st.sidebar.button("Logout"):
    st.session_state.logged_in = False
    st.session_state.username = ""
    st.session_state.role = ""
    st.experimental_rerun()  # reload app after logout


#----------initialize jamai----------
# Initialize JamAI
jamai = JamAI(
    api_key="jamai_sk_71649a8af74bfb898c7300a4874b9ce29e088635870937ca",
    project_id="proj_7aefcb72a62a7a9fc6dc9f4f"
)

def extract_text_from_pdf(pdf_file):
    pdf = PdfReader(pdf_file)
    text = ""
    for page in pdf.pages:
        page_text = page.extract_text()
        if page_text:
            text += page_text + "\n"
    return text

def generate_random_filename(extension=".docx"):
    random_str = ''.join(random.choices(string.ascii_letters + string.digits, k=10))
    return f"final_report_{random_str}{extension}"

# ---------------- MAIN APP ----------------
role = st.session_state.role

if role == "Analyst":
    st.title("🌟 5-H4WN.ai - Your Portable Intern ")


    # --- Safe extractor (define once) ---
    def safe_text(value):
        return value.text if value and hasattr(value, "text") else "N/A"


    # --- Dropdown for report selection ---
    report_type = st.selectbox(
        "📂 Choose which report to generate:",
        [
            "ExecutiveEdge™",
            "SituationIQ™",
            "CulturalIQ™",
            "LeaderStyle™",
            "AppliedPersonality™"
        ]
    )

    # --- ExecutiveEdge Report Generator ---
    if report_type == "ExecutiveEdge™":
        with st.container():
            st.header("📊 ExecutiveEdge™ Report Generator")
            st.write("Upload your assessment PDF to generate a professional development report.")

            uploaded_file = st.file_uploader("📂 Upload ExecutiveEdge PDF", type=["pdf"], key="exec_file")

            if uploaded_file is not None:
                pdf_reader = PdfReader(uploaded_file)
                text_content = "".join([page.extract_text() + "\n" for page in pdf_reader.pages])

                if st.button("⚡ Generate Analysis", use_container_width=True, key="exec_button"):
                    try:
                        completion = jamai.add_table_rows(
                            "action",
                            p.RowAddRequest(
                                table_id="executiveedge",
                                data=[{"result": text_content}],
                                stream=False
                            )
                        )
                        if completion.rows:
                            row = completion.rows[0].columns
                            analysis = safe_text(row.get("analysis"))
                            if analysis.strip():
                                formatted_text = analysis.replace('\n', '<br>')
                                st.subheader("📈 ExecutiveEdge™ Analysis")
                                st.markdown(f"<p>{formatted_text}</p>", unsafe_allow_html=True)

                                doc = Document()
                                doc.add_heading("ExecutiveEdge™ Development Report", level=1)
                                for line in analysis.split("\n"):
                                    doc.add_paragraph(line)
                                buffer = BytesIO()
                                doc.save(buffer)
                                buffer.seek(0)
                                st.download_button(
                                    "📄 Download Report (.docx)", buffer,
                                    "ExecutiveEdge_Report.docx",
                                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                    key="exec_download"
                                )
                            else:
                                st.warning("⚠ No analysis generated.")
                        else:
                            st.error("⚠ No rows returned from JamAI.")
                    except Exception as e:
                        st.error(f"❌ Error: {e}")

    # --- SituationIQ Report Generator ---
    elif report_type == "SituationIQ™":
        with st.container():
            st.header("🧠 SituationIQ™ Report Generator")
            st.write("Upload your assessment PDF to generate a tailored situational intelligence report.")

            uploaded_file = st.file_uploader("📂 Upload SituationIQ PDF", type=["pdf"], key="situationiq_file")

            if uploaded_file is not None:
                pdf_reader = PdfReader(uploaded_file)
                text_content = "".join([page.extract_text() + "\n" for page in pdf_reader.pages])

                if st.button("⚡ Generate Analysis", use_container_width=True, key="situationiq_button"):
                    try:
                        completion = jamai.add_table_rows(
                            "action",
                            p.RowAddRequest(
                                table_id="situationiq",
                                data=[{"resultstuationiq": text_content}],
                                stream=False
                            )
                        )
                        if completion.rows:
                            row = completion.rows[0].columns
                            analysis = safe_text(row.get("analysissituationiq"))
                            if analysis.strip():
                                formatted_text = analysis.replace('\n', '<br>')
                                st.subheader("📈 SituationIQ™ Analysis")
                                st.markdown(f"<p>{formatted_text}</p>", unsafe_allow_html=True)

                                doc = Document()
                                doc.add_heading("SituationIQ™ Development Report", level=1)
                                for line in analysis.split("\n"):
                                    doc.add_paragraph(line)
                                buffer = BytesIO()
                                doc.save(buffer)
                                buffer.seek(0)
                                st.download_button(
                                    "📄 Download Report (.docx)", buffer,
                                    "SituationIQ_Report.docx",
                                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                    key="situationiq_download"
                                )
                            else:
                                st.warning("⚠ No analysis generated.")
                        else:
                            st.error("⚠ No rows returned from JamAI.")
                    except Exception as e:
                        st.error(f"❌ Error: {e}")

    # --- CulturalIQ Report Generator ---
    elif report_type == "CulturalIQ™":
        with st.container():
            st.header("🌍 CulturalIQ™ Report Generator")
            st.write("Upload your assessment PDF to generate a cultural adaptability report.")

            uploaded_file = st.file_uploader("📂 Upload CulturalIQ PDF", type=["pdf"], key="culturaliq_file")

            if uploaded_file is not None:
                pdf_reader = PdfReader(uploaded_file)
                text_content = "".join([page.extract_text() + "\n" for page in pdf_reader.pages])

                if st.button("⚡ Generate Analysis", use_container_width=True, key="culturaliq_button"):
                    try:
                        completion = jamai.add_table_rows(
                            "action",
                            p.RowAddRequest(
                                table_id="culturaliq",
                                data=[{"resultculturaliq": text_content}],
                                stream=False
                            )
                        )
                        if completion.rows:
                            row = completion.rows[0].columns
                            analysis = safe_text(row.get("analysisculturaliq"))
                            if analysis.strip():
                                formatted_text = analysis.replace('\n', '<br>')
                                st.subheader("📈 CulturalIQ™ Analysis")
                                st.markdown(f"<p>{formatted_text}</p>", unsafe_allow_html=True)

                                doc = Document()
                                doc.add_heading("CulturalIQ™ Development Report", level=1)
                                for line in analysis.split("\n"):
                                    doc.add_paragraph(line)
                                buffer = BytesIO()
                                doc.save(buffer)
                                buffer.seek(0)
                                st.download_button(
                                    "📄 Download Report (.docx)", buffer,
                                    "CulturalIQ_Report.docx",
                                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                    key="culturaliq_download"
                                )
                            else:
                                st.warning("⚠ No analysis generated.")
                        else:
                            st.error("⚠ No rows returned from JamAI.")
                    except Exception as e:
                        st.error(f"❌ Error: {e}")

    # --- LeaderStyle Report Generator ---
    elif report_type == "LeaderStyle™":
        with st.container():
            st.header("👑 LeaderStyle™ Report Generator")
            st.write("Upload your assessment PDF to generate a leadership style report.")

            uploaded_file = st.file_uploader("📂 Upload LeaderStyle PDF", type=["pdf"], key="leaderstyle_file")

            if uploaded_file is not None:
                pdf_reader = PdfReader(uploaded_file)
                text_content = "".join([page.extract_text() + "\n" for page in pdf_reader.pages])

                if st.button("⚡ Generate Analysis", use_container_width=True, key="leaderstyle_button"):
                    try:
                        completion = jamai.add_table_rows(
                            "action",
                            p.RowAddRequest(
                                table_id="leaderstyle",
                                data=[{"resultleaderstyle": text_content}],
                                stream=False
                            )
                        )
                        if completion.rows:
                            row = completion.rows[0].columns
                            analysis = safe_text(row.get("analysisleaderstyle"))
                            if analysis.strip():
                                formatted_text = analysis.replace('\n', '<br>')
                                st.subheader("📈 LeaderStyle™ Analysis")
                                st.markdown(f"<p>{formatted_text}</p>", unsafe_allow_html=True)

                                doc = Document()
                                doc.add_heading("LeaderStyle™ Development Report", level=1)
                                for line in analysis.split("\n"):
                                    doc.add_paragraph(line)
                                buffer = BytesIO()
                                doc.save(buffer)
                                buffer.seek(0)
                                st.download_button(
                                    "📄 Download Report (.docx)", buffer,
                                    "LeaderStyle_Report.docx",
                                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                    key="leaderstyle_download"
                                )
                            else:
                                st.warning("⚠ No analysis generated.")
                        else:
                            st.error("⚠ No rows returned from JamAI.")
                    except Exception as e:
                        st.error(f"❌ Error: {e}")

    # --- AppliedPersonality Report Generator ---
    elif report_type == "AppliedPersonality™":
        with st.container():
            st.header("🧩 AppliedPersonality™ Report Generator")
            st.write("Upload your assessment PDF to generate a personality-based applied report.")

            uploaded_file = st.file_uploader("📂 Upload AppliedPersonality PDF", type=["pdf"],
                                             key="appliedpersonality_file")

            if uploaded_file is not None:
                pdf_reader = PdfReader(uploaded_file)
                text_content = "".join([page.extract_text() + "\n" for page in pdf_reader.pages])

                if st.button("⚡ Generate Analysis", use_container_width=True, key="appliedpersonality_button"):
                    try:
                        completion = jamai.add_table_rows(
                            "action",
                            p.RowAddRequest(
                                table_id="appliedpersonality",
                                data=[{"resultappliedpersonality": text_content}],
                                stream=False
                            )
                        )
                        if completion.rows:
                            row = completion.rows[0].columns
                            analysis = safe_text(row.get("analysisappliedpersonality"))
                            if analysis.strip():
                                formatted_text = analysis.replace('\n', '<br>')
                                st.subheader("📈 AppliedPersonality™ Analysis")
                                st.markdown(f"<p>{formatted_text}</p>", unsafe_allow_html=True)

                                doc = Document()
                                doc.add_heading("AppliedPersonality™ Development Report", level=1)
                                for line in analysis.split("\n"):
                                    doc.add_paragraph(line)
                                buffer = BytesIO()
                                doc.save(buffer)
                                buffer.seek(0)
                                st.download_button(
                                    "📄 Download Report (.docx)", buffer,
                                    "AppliedPersonality_Report.docx",
                                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                    key="appliedpersonality_download"
                                )
                            else:
                                st.warning("⚠ No analysis generated.")
                        else:
                            st.error("⚠ No rows returned from JamAI.")
                    except Exception as e:
                        st.error(f"❌ Error: {e}")