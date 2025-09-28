

# app.py
import streamlit as st
import pandas as pd
import numpy as np
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity
import plotly.express as px
from io import BytesIO
import pdfplumber
import docx
import os
import base64
from datetime import datetime

# ------------------------------
# Helper utilities
# ------------------------------
st.set_page_config(page_title="Smart Internship Allocation", layout="wide", initial_sidebar_state="expanded")

def ensure_session():
    if "internships" not in st.session_state:
        # default sample internships
        st.session_state.internships = pd.DataFrame([
            {"id": 101, "role": "Data Science Intern", "skills": "Python, Machine Learning, Statistics", "location": "Delhi", "capacity": 2},
            {"id": 102, "role": "Web Developer Intern", "skills": "HTML, CSS, JavaScript, React", "location": "Bangalore", "capacity": 2},
            {"id": 103, "role": "AI Research Intern", "skills": "Python, Deep Learning, Neural Networks", "location": "Mumbai", "capacity": 1},
            {"id": 104, "role": "Backend Intern", "skills": "Java, Spring Boot, SQL", "location": "Bihar", "capacity": 1},
        ])
    if "students" not in st.session_state:
        # stored uploaded resumes / profiles
        st.session_state.students = pd.DataFrame(columns=[
            "id","name","resume_file","resume_text","location","category","rural","past_internship","uploaded_at"
        ])
    if "allocations" not in st.session_state:
        st.session_state.allocations = pd.DataFrame(columns=[
            "student_id","student_name","internship_id","internship_role","match_score","explanation"
        ])

ensure_session()

# ------------------------------
# Text extraction from resume
# ------------------------------
def extract_text_from_pdf(file):
    text = ""
    try:
        with pdfplumber.open(file) as pdf:
            for p in pdf.pages:
                page_text = p.extract_text()
                if page_text:
                    text += page_text + " "
    except Exception as e:
        st.warning(f"PDF extraction issue: {e}")
    return text

def extract_text_from_docx(file):
    text = ""
    try:
        doc = docx.Document(file)
        for para in doc.paragraphs:
            text += para.text + " "
    except Exception as e:
        st.warning(f"DOCX extraction issue: {e}")
    return text

def extract_text(uploaded_file):
    # uploaded_file is an UploadedFile from streamlit
    fname = uploaded_file.name.lower()
    if fname.endswith(".pdf"):
        return extract_text_from_pdf(uploaded_file)
    elif fname.endswith(".docx"):
        return extract_text_from_docx(uploaded_file)
    elif fname.endswith(".txt"):
        return str(uploaded_file.read(), errors="ignore")
    else:
        return ""

# ------------------------------
# Scoring / matching logic
# ------------------------------
def calculate_match_score_from_resume(resume_text, student_meta, internship_row):
    """
    resume_text: full text of resume (lowercase)
    student_meta: dict with keys: location, category, rural (bool), past_internship (bool)
    internship_row: pandas Series containing 'skills', 'location', 'role', etc.
    Returns: (final_score_0_100, explanation_list)
    """
    required_skills = str(internship_row.get("skills", "")).lower()
    # compute TF-IDF similarity
    try:
        vectorizer = TfidfVectorizer()
        vectors = vectorizer.fit_transform([resume_text, required_skills])
        sim = float(cosine_similarity(vectors[0], vectors[1])[0][0])  # 0..1
    except Exception:
        sim = 0.0

    explanation = []
    score = 0.0

    # Skill match 60%
    skill_score = sim * 0.6 * 100
    score += skill_score
    explanation.append(f"Skill Match: {skill_score:.2f}")

    # Location bonus 20%
    if student_meta.get("location", "").strip().lower() and internship_row.get("location", "").strip().lower():
        if student_meta.get("location","").strip().lower() == internship_row.get("location","").strip().lower():
            score += 20
            explanation.append("Location Match: +20")
    # Fairness bonuses 15 total (split into rural and category)
    if student_meta.get("rural", False):
        score += 10
        explanation.append("Rural Bonus: +10")
    if student_meta.get("category","").strip().upper() in ["SC","ST","OBC","EWS"]:
        score += 5
        explanation.append(f"Category Bonus ({student_meta.get('category').upper()}): +5")

    # Past internship penalty (-5)
    if student_meta.get("past_internship", False):
        score -= 5
        explanation.append("Past Internship Penalty: -5")

    final = round(max(min(score, 100.0), 0.0), 2)
    return final, explanation

# ------------------------------
# Allocation (capacity-aware)
# ------------------------------
def allocate_all_students_to_internships():
    """
    For each student in session_state.students, compute score for each internship.
    Then select top students per internship respecting capacity.
    Stores in session_state.allocations (DataFrame).
    """
    interns = st.session_state.internships.copy().reset_index(drop=True)
    students = st.session_state.students.copy().reset_index(drop=True)

    # build list of all candidate scores
    candidates = []
    for _, s in students.iterrows():
        resume_text = str(s.get("resume_text","")).lower()
        meta = {
            "location": s.get("location",""),
            "category": s.get("category",""),
            "rural": bool(s.get("rural", False)),
            "past_internship": bool(s.get("past_internship", False))
        }
        for _, it in interns.iterrows():
            score, explanation = calculate_match_score_from_resume(resume_text, meta, it)
            candidates.append({
                "student_id": s["id"],
                "student_name": s["name"],
                "internship_id": it["id"],
                "internship_role": it["role"],
                "match_score": score,
                "explanation": "; ".join(explanation)
            })
    if not candidates:
        st.warning("No students or internships to allocate.")
        return

    cand_df = pd.DataFrame(candidates)
    allocations = []
    # allocate per internship by highest score respecting capacity
    for _, it in interns.iterrows():
        subset = cand_df[cand_df['internship_id'] == it['id']].sort_values(by="match_score", ascending=False)
        cap = int(it.get("capacity", 0))
        selected = subset.head(cap)
        allocations.append(selected)
    if allocations:
        alloc_df = pd.concat(allocations, ignore_index=True)
    else:
        alloc_df = pd.DataFrame(columns=["student_id","student_name","internship_id","internship_role","match_score","explanation"])

    st.session_state.allocations = alloc_df
    return alloc_df

# ------------------------------
# Utility: convert df to excel bytes
# ------------------------------
def to_excel_bytes(df: pd.DataFrame) -> bytes:
    output = BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        df.to_excel(writer, index=False, sheet_name="Allocations")
    return output.getvalue()

# ------------------------------
# Sidebar navigation
# ------------------------------
st.sidebar.title("Menu")
page = st.sidebar.radio("Go to", ["Home", "Apply (Upload Resume)", "Internship Catalog", "Recommendations", "Admin", "Analytics", "About PM Internship Scheme", "Help", "Download Allocations"])

# ------------------------------
# HOME
# ------------------------------
if page == "Home":
    st.header("🎓 Smart Internship Allocation — PM Internship Scheme (Prototype)")
    st.markdown("""
    This prototype demonstrates an **AI-based smart allocation engine** for the **PM Internship Scheme**.
    It helps students get relevant internships and helps administrators allocate seats fairly and transparently.
    """)
    st.markdown("**Quick Links:**")
    col1, col2, col3 = st.columns(3)
    col1.metric("Internships loaded", len(st.session_state.internships))
    col2.metric("Resumes uploaded", len(st.session_state.students))
    col3.metric("Allocations computed", len(st.session_state.allocations))
    st.markdown("---")
    st.markdown("**How to demo:**")
    st.markdown("""
    1. Go to **Internship Catalog** and upload or edit internships (CSV/XLSX).
    2. Go to **Apply** and upload a resume (PDF/DOCX/TXT) — provide optional metadata (location/category/rural).
    3. See instant recommendations in **Recommendations** page.
    4. As admin, bundle uploaded resumes and click **Run Allocation** in Admin to allocate respecting capacities.
    5. Check **Analytics** and **Download Allocations** to export results.
    """)
    st.markdown("---")
    st.markdown("**Why fairness & transparency matter:**")
    st.write("""
    The PM Internship Scheme aims to provide **inclusive** opportunities. This system applies fairness rules
    (e.g., rural bonus, reservation category bonus) and shows a transparent scoring breakdown for each match.
    """)

# ------------------------------
# APPLY / UPLOAD RESUME (Student)
# ------------------------------
elif page == "Apply (Upload Resume)":
    st.header("Apply: Upload Your Resume")
    st.markdown("Upload your resume (PDF/DOCX/TXT). Enter a few optional details to improve matching accuracy.")
    with st.form("resume_form"):
        uploaded_resume = st.file_uploader("Choose resume file", type=["pdf","docx","txt"])
        name = st.text_input("Full name")
        location = st.text_input("Preferred location (city/state)")
        category = st.selectbox("Social category (optional)", ["", "GEN", "OBC", "SC", "ST", "EWS"])
        rural = st.checkbox("From rural / aspirational district (check if yes)")
        past = st.checkbox("Had previous PM Internship (check if yes)")
        submit = st.form_submit_button("Upload & Analyze Resume")
    if submit:
        if uploaded_resume is None or not name.strip():
            st.error("Please provide both name and resume file.")
        else:
            # extract text
            resume_text = extract_text(uploaded_resume)
            if not resume_text.strip():
                st.error("Could not extract text from the resume. Please try another PDF/DOCX/TXT.")
            else:
                # save to session students DF
                sid = int(datetime.now().timestamp()*1000)  # unique id
                new_row = {
                    "id": sid,
                    "name": name.strip(),
                    "resume_file": uploaded_resume.name,
                    "resume_text": resume_text,
                    "location": location.strip(),
                    "category": category.strip(),
                    "rural": rural,
                    "past_internship": past,
                    "uploaded_at": datetime.now().isoformat()
                }
                st.session_state.students = pd.concat([st.session_state.students, pd.DataFrame([new_row])], ignore_index=True)
                st.success(f"Resume uploaded and analyzed for {name}.")
                # show top recommendations immediately using internship data
                if len(st.session_state.internships) == 0:
                    st.warning("No internships uploaded. Ask admin to upload internships in Admin page.")
                else:
                    scores = []
                    for _, it in st.session_state.internships.iterrows():
                        score, explanation = calculate_match_score_from_resume(resume_text.lower(), {
                            "location": location,
                            "category": category,
                            "rural": rural,
                            "past_internship": past
                        }, it)
                        scores.append({"internship_id": it["id"], "internship": it["role"], "location": it["location"], "score": score, "explanation": "; ".join(explanation)})
                    df_scores = pd.DataFrame(scores).sort_values(by="score", ascending=False)
                    st.subheader("Recommended Internships (Top 5)")
                    st.table(df_scores.head(5)[["internship","location","score"]].reset_index(drop=True))
                    # Show explanation for top 1
                    top = df_scores.iloc[0]
                    with st.expander(f"Why recommended: {top['internship']} (Score {top['score']})"):
                        st.write(top["explanation"])

# ------------------------------
# INTERNSHIP CATALOG (View & quick edit)
# ------------------------------
elif page == "Internship Catalog":
    st.header("Internship Catalog")
    st.markdown("View and manage current internship listings. Admins can upload a new dataset (CSV/XLSX).")
    uploaded = st.file_uploader("Upload Internship Dataset (CSV or XLSX)", type=["csv","xlsx"])
    if uploaded:
        try:
            if uploaded.name.lower().endswith(".csv"):
                df_new = pd.read_csv(uploaded)
            else:
                df_new = pd.read_excel(uploaded)
            # expected columns: id, role, skills, location, capacity (attempt to normalize)
            required_cols = ["id","role","skills","location","capacity"]
            missing = [c for c in required_cols if c not in [x.lower() for x in df_new.columns]]
            if missing:
                # try to adapt columns
                st.info("Uploaded file columns: " + ", ".join(df_new.columns.astype(str)))
                st.warning(f"Dataset should have columns: {required_cols}. Please rename columns appropriately.")
            else:
                # normalize column names lower->standard
                df_new.columns = [c.lower() for c in df_new.columns]
                df_new = df_new.rename(columns={"role":"role","skills":"skills","location":"location","capacity":"capacity","id":"id"})
                # ensure capacity numeric
                df_new["capacity"] = pd.to_numeric(df_new["capacity"], errors="coerce").fillna(0).astype(int)
                st.session_state.internships = df_new[["id","role","skills","location","capacity"]]
                st.success("Internship dataset uploaded.")
        except Exception as e:
            st.error(f"Error reading file: {e}")

    st.subheader("Current Internships")
    st.dataframe(st.session_state.internships.reset_index(drop=True))

    st.markdown("You can edit capacities inline (change the DataFrame) and press Update.")
    if st.button("Reset to sample internships"):
        ensure_session()
        st.success("Reset to default sample internships.")
    # Simple inline edit: download current as CSV, admin can edit offline and re-upload

# ------------------------------
# RECOMMENDATIONS (Student-level results)
# ------------------------------
elif page == "Recommendations":
    st.header("Recommendations & Single-Student Results")
    st.markdown("See recommendations for any uploaded student. Also shows explanation and allows download of the detailed report.")
    if st.session_state.students.empty:
        st.info("No resumes uploaded yet. Please upload via Apply page.")
    else:
        st.subheader("Uploaded Students")
        students_df = st.session_state.students[["id","name","resume_file","location","category","rural","uploaded_at"]].copy()
        st.dataframe(students_df.reset_index(drop=True))
        selected = st.selectbox("Select a student", students_df["name"].tolist())
        if selected:
            srow = st.session_state.students[st.session_state.students["name"] == selected].iloc[0]
            resume_text = srow["resume_text"]
            meta = {"location": srow["location"], "category": srow["category"], "rural": srow["rural"], "past_internship": srow["past_internship"]}
            scores = []
            for _, it in st.session_state.internships.iterrows():
                score, explanation = calculate_match_score_from_resume(str(resume_text).lower(), meta, it)
                scores.append({"Internship": it["role"], "Location": it["location"], "Score": score, "Explanation": "; ".join(explanation)})
            df_scores = pd.DataFrame(scores).sort_values(by="Score", ascending=False)
            st.subheader(f"Top recommendations for {selected}")
            st.table(df_scores.head(5)[["Internship","Location","Score"]].reset_index(drop=True))
            with st.expander("Show explanations for top recommendations"):
                st.write(df_scores.head(5)[["Internship","Score","Explanation"]].reset_index(drop=True))

# ------------------------------
# ADMIN (bulk allocation & download)
# ------------------------------
elif page == "Admin":
    st.header("Admin Panel — Allocation & Export")
    st.markdown("Run capacity-respecting allocation across all uploaded students and internships.")
    st.markdown(f"Students uploaded: **{len(st.session_state.students)}**  ·  Internships loaded: **{len(st.session_state.internships)}**")
    if st.button("Run Allocation (respect capacities)"):
        alloc_df = allocate_all_students_to_internships()
        st.success(f"Allocation complete. {len(alloc_df)} allocations created.")
        st.dataframe(alloc_df[["student_name","internship_role","match_score"]].reset_index(drop=True))
    if not st.session_state.allocations.empty:
        st.subheader("Current Allocations")
        st.dataframe(st.session_state.allocations.reset_index(drop=True))
        st.markdown("You can export allocations as CSV or Excel.")
        csv_bytes = st.session_state.allocations.to_csv(index=False).encode("utf-8")
        excel_bytes = to_excel_bytes(st.session_state.allocations)
        st.download_button("⬇ Download allocations (CSV)", data=csv_bytes, file_name="allocations.csv", mime="text/csv")
        st.download_button("⬇ Download allocations (Excel)", data=excel_bytes, file_name="allocations.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ------------------------------
# ANALYTICS
# ------------------------------
elif page == "Analytics":
    st.header("Fairness & Transparency Analytics")
    if st.session_state.allocations.empty:
        st.info("No allocations yet. Run allocation in Admin.")
    else:
        alloc = st.session_state.allocations.copy()
        # join with students to get category/rural if needed (some fields present)
        students = st.session_state.students.set_index("id")
        # create summary: rural vs urban
        # Note: allocations have student_id
        alloc = alloc.merge(st.session_state.students[["id","category","rural"]], left_on="student_id", right_on="id", how="left")
        rv = alloc["rural"].map({True:"Rural", False:"Urban"}).value_counts()
        fig_rural = px.pie(names=rv.index, values=rv.values, title="Rural vs Urban Students Placed")
        st.plotly_chart(fig_rural, use_container_width=True)

        # Category distribution
        cat = alloc["category"].fillna("Unknown").value_counts()
        fig_cat = px.bar(x=cat.index, y=cat.values, labels={'x':'Category','y':'Count'}, title="Placement by Social Category")
        st.plotly_chart(fig_cat, use_container_width=True)

        # Internship capacity utilization
        cap_used = st.session_state.allocations.groupby("internship_role").size().reset_index(name="selected")
        cap_df = st.session_state.internships.rename(columns={"role":"internship_role"})[["internship_role","capacity"]]
        cap_merge = cap_used.merge(cap_df, on="internship_role", how="left").fillna(0)
        if not cap_merge.empty:
            cap_merge["util_pct"] = (cap_merge["selected"] / cap_merge["capacity"].replace(0, np.nan)) * 100
            cap_merge["util_pct"] = cap_merge["util_pct"].fillna(0).round(2)
            fig_cap = px.bar(cap_merge, x="internship_role", y="util_pct", text="util_pct", title="Internship Capacity Utilization (%)")
            st.plotly_chart(fig_cap, use_container_width=True)
        else:
            st.info("No capacity usage info available yet.")

# ------------------------------
# ABOUT PM INTERNSHIP SCHEME
# ------------------------------
elif page == "About PM Internship Scheme":
    st.header("About: PM Internship Scheme — Context & Alignment")
    st.markdown("""
    **What is PM Internship Scheme?**
    - The PM Internship Scheme enables students to gain practical experience by working with industry, research organisations and government bodies. The scheme focuses on providing exposure, mentorship and skill development.

    **Challenges addressed by this prototype**
    - Manual allocation and lack of scalable matching.
    - Underrepresentation of students from rural/aspirational districts and specific social categories.
    - Lack of transparency and explainability in allocation decisions.

    **How this prototype aligns**
    - Uses AI-driven skill matching to recommend internships.
    - Integrates affirmative action / fairness rules (rural bonus, category bonus).
    - Provides transparent score breakdowns and allocation audit (downloadable reports).
    - Scalable to integrate with official PM Internship portals (future).
    """)
    st.markdown("**Impact:** Better placements, reduced manual effort, improved fairness and auditability.")

# ------------------------------
# HELP
# ------------------------------
elif page == "Help":
    st.header("Help & Troubleshooting")
    st.markdown("""
    **Common issues**
    - *Resume text extraction fails*: Try a different PDF or upload DOCX / TXT. Non-searchable scanned PDFs may not extract text.
    - *Internship file upload errors*: Make sure your file has columns: `id`, `role`, `skills`, `location`, `capacity` (case-insensitive).
    - *Packages missing*: Install required packages:
      `pip install streamlit pandas scikit-learn plotly pdfplumber python-docx xlsxwriter`
    """)
    st.markdown("**Contact / Demo tips**")
    st.markdown("""
    - For hackathon demo, prepare a few sample resumes and an internships CSV.
    - Run the demo flow: Upload internships → Students upload resumes → Admin runs allocation → Show Analytics → Download Excel.
    """)

# ------------------------------
# DOWNLOAD ALLOCATIONS (shortcut page)
# ------------------------------
elif page == "Download Allocations":
    st.header("Download allocations")
    if st.session_state.allocations.empty:
        st.info("No allocations yet. Run allocation in Admin.")
    else:
        csv_bytes = st.session_state.allocations.to_csv(index=False).encode("utf-8")
        excel_bytes = to_excel_bytes(st.session_state.allocations)
        st.download_button("⬇ Download allocations (CSV)", data=csv_bytes, file_name="allocations.csv", mime="text/csv")
        st.download_button("⬇ Download allocations (Excel)", data=excel_bytes, file_name="allocations.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


















