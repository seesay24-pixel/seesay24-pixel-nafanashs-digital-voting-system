import streamlit as st
import pandas as pd
import random
import string
import os
from datetime import datetime, timedelta
from io import BytesIO
from PIL import Image
import matplotlib.pyplot as plt

# =============================
# APP CONFIG
# =============================
st.set_page_config(page_title="Nafana Prefect Elections", layout="centered")
SCHOOL_COLOUR = "#0047AB"
st.markdown(f"<h1 style='color:{SCHOOL_COLOUR}'>Nafana Presby SHS Prefect Elections</h1>", unsafe_allow_html=True)
st.caption("Anonymous Digital Voting System")

# =============================
# FOLDERS & FILES
# =============================
os.makedirs("assets/candidate_images", exist_ok=True)
os.makedirs("assets/voting_codes", exist_ok=True)
os.makedirs("assets/votes", exist_ok=True)

codes_path = "assets/voting_codes/codes.xlsx"
used_codes_path = "assets/voting_codes/used_codes.xlsx"
votes_path = "assets/votes/votes.xlsx"
logo_path = "assets/school_logo.png"

# =============================
# CANDIDATES & CLASSES
# =============================
CANDIDATES = [
    {"post": "Boys Prefect", "candidates": [{"name": "John Mensah"}, {"name": "Kojo Appiah"}]},
    {"post": "Girls Prefect", "candidates": [{"name": "Mary Boateng"}, {"name": "Akua Mensah"}]},
    {"post": "Compound Overseer", "candidates": [{"name": "Kwame Adjei"}]},
    {"post": "Academic Prefect", "candidates": [{"name": "Esi Asante"}]},
    {"post": "Dining Hall Prefect", "candidates": [{"name": "Seesay Stephen"}]},
    {"post": "Library Prefect", "candidates": [{"name": "Ama Serwaa"}]},
    {"post": "Sports Prefect", "candidates": [{"name": "Kwabena Kofi"}]},
    {"post": "Entertainment Prefect", "candidates": [{"name": "Akua Yaa"}]},
    {"post": "Health Prefect", "candidates": [{"name": "Kofi Mensah"}]},
    {"post": "Discipline Prefect", "candidates": [{"name": "Adjoa Asante"}]}
]
CLASSES = ["SHS1", "SHS2", "SHS3"]

# =============================
# SESSION STATE INIT
# =============================
if "votes" not in st.session_state:
    if os.path.exists(votes_path):
        try:
            df_votes = pd.read_excel(votes_path)
            votes = {cls: {c["post"]: {cand["name"]: 0 for cand in c["candidates"]} for c in CANDIDATES} for cls in CLASSES}
            for _, row in df_votes.iterrows():
                votes.get(row.get("Class",""), {}).get(row.get("Post",""), {})[row.get("Candidate","")] = row.get("Votes",0)
            st.session_state.votes = votes
        except:
            st.session_state.votes = {cls: {c["post"]: {cand["name"]: 0 for cand in c["candidates"]} for c in CANDIDATES} for cls in CLASSES}
    else:
        st.session_state.votes = {cls: {c["post"]: {cand["name"]: 0 for cand in c["candidates"]} for c in CANDIDATES} for cls in CLASSES}

if "school_logo" not in st.session_state:
    st.session_state.school_logo = Image.open(logo_path) if os.path.exists(logo_path) else None

if "candidate_images" not in st.session_state:
    st.session_state.candidate_images = {}
    for file in os.listdir("assets/candidate_images"):
        name = file.replace("_", " ").replace(".png", "")
        st.session_state.candidate_images[name] = Image.open(os.path.join("assets/candidate_images", file))

# Load voting codes
if os.path.exists(codes_path):
    try:
        st.session_state.generated_codes = pd.read_excel(codes_path)
    except:
        st.session_state.generated_codes = pd.DataFrame(columns=["Voting Code", "Class"])
else:
    st.session_state.generated_codes = pd.DataFrame(columns=["Voting Code", "Class"])

# Load used codes
if os.path.exists(used_codes_path):
    try:
        df_used = pd.read_excel(used_codes_path)
        st.session_state.used_codes = {cls: set(df_used[df_used.get("Class","")==cls]["Voting Code"]) for cls in CLASSES}
    except:
        st.session_state.used_codes = {cls: set() for cls in CLASSES}
else:
    st.session_state.used_codes = {cls: set() for cls in CLASSES}

if "voting_start" not in st.session_state:
    st.session_state.voting_start = datetime.now()
if "voting_end" not in st.session_state:
    st.session_state.voting_end = datetime.now() + timedelta(hours=1)
if "finalized" not in st.session_state:
    st.session_state.finalized = False
if "current_vote" not in st.session_state:
    st.session_state.current_vote = {}

# =============================
# HELPER FUNCTIONS
# =============================
def download_excel(df):
    buffer = BytesIO()
    df.to_excel(buffer, index=False, engine="openpyxl")
    buffer.seek(0)
    return buffer

def save_votes():
    summary = []
    for cls in CLASSES:
        for post_dict in CANDIDATES:
            post = post_dict["post"]
            for cand in post_dict["candidates"]:
                summary.append({
                    "Class": cls,
                    "Post": post,
                    "Candidate": cand["name"],
                    "Votes": st.session_state.votes[cls][post][cand["name"]]
                })
    pd.DataFrame(summary).to_excel(votes_path, index=False)

def save_used_codes():
    rows = []
    for cls, codes in st.session_state.used_codes.items():
        for code in codes:
            rows.append({"Class": cls, "Voting Code": code})
    pd.DataFrame(rows).to_excel(used_codes_path, index=False)

def export_vote_summary_to_excel():
    summary = []
    for cls in CLASSES:
        for post_dict in CANDIDATES:
            post = post_dict["post"]
            for cand in post_dict["candidates"]:
                summary.append({
                    "Class": cls,
                    "Post": post,
                    "Candidate": cand["name"],
                    "Votes": st.session_state.votes[cls][post][cand["name"]]
                })
    return download_excel(pd.DataFrame(summary))

def export_code_stats_to_excel():
    df = st.session_state.generated_codes.copy()
    df["Used"] = df.apply(lambda row: row["Voting Code"] in st.session_state.used_codes.get(row["Class"], set()), axis=1)
    return download_excel(df)

# =============================
# ADMIN PANEL
# =============================
with st.sidebar:
    st.header("🔐 Admin Panel")
    admin_pin = st.text_input("Enter Admin PIN", type="password")
    if admin_pin == "admin123":
        st.success("Admin Access Granted")
        # Upload logo
        st.subheader("🖼️ Upload School Logo")
        logo_file = st.file_uploader("Upload Logo", type=["png", "jpg", "jpeg"])
        if logo_file:
            img = Image.open(logo_file)
            img.save(logo_path)
            st.session_state.school_logo = img
        # Candidate images
        st.subheader("Candidate Images")
        for post_dict in CANDIDATES:
            st.markdown(f"**{post_dict['post']}**")
            for cand in post_dict["candidates"]:
                f = st.file_uploader(cand["name"], type=["png", "jpg", "jpeg"], key=cand["name"])
                if f:
                    img = Image.open(f)
                    path = f"assets/candidate_images/{cand['name'].replace(' ','_')}.png"
                    img.save(path)
                    st.session_state.candidate_images[cand["name"]] = img
        # Voting period
        st.subheader("⏱️ Voting Period")
        start_time = st.time_input("Start Time", st.session_state.voting_start.time())
        end_time = st.time_input("End Time", st.session_state.voting_end.time())
        st.session_state.voting_start = datetime.combine(datetime.today(), start_time)
        st.session_state.voting_end = datetime.combine(datetime.today(), end_time)
        # Max voters per class
        st.subheader("👥 Max Voters per Class")
        voter_limits = {cls: st.number_input(cls, 1, 300, 20) for cls in CLASSES}
        # Generate codes
        if st.button("Generate Voting Codes"):
            codes = []
            for cls, n in voter_limits.items():
                for _ in range(n):
                    code = ''.join(random.choices(string.ascii_uppercase + string.digits, k=6))
                    codes.append({"Voting Code": code, "Class": cls})
            df = pd.DataFrame(codes)
            df.to_excel(codes_path, index=False)
            st.session_state.generated_codes = df
            st.success("✅ Voting codes generated & saved")
        if not st.session_state.generated_codes.empty:
            st.download_button("⬇ Download Voting Codes", download_excel(st.session_state.generated_codes), "voting_codes.xlsx")
        # Reset election
        if st.button("🔄 Reset Election"):
            st.session_state.votes = {cls: {c["post"]: {cand["name"]: 0 for cand in c["candidates"]} for c in CANDIDATES} for cls in CLASSES}
            st.session_state.used_codes = {cls: set() for cls in CLASSES}
            st.session_state.generated_codes = pd.DataFrame(columns=["Voting Code", "Class"])
            st.session_state.finalized = False
            st.session_state.current_vote = {}
            save_votes()
            save_used_codes()
            pd.DataFrame(columns=["Voting Code","Class"]).to_excel(codes_path,index=False)
            st.success("✅ Election reset successfully")
        # Finalize
        if st.button("🏁 Finalize Results"):
            st.session_state.finalized = True
            st.success("✅ Election finalized")
        # Export results
        if st.session_state.finalized and st.button("📊 Export Vote Summary to Excel"):
            st.download_button("⬇ Download Vote Summary", export_vote_summary_to_excel(), "vote_summary.xlsx")
        if st.session_state.finalized and st.button("📝 Export Voting Code Stats"):
            st.download_button("⬇ Download Code Stats", export_code_stats_to_excel(), "code_stats.xlsx")

# =============================
# DISPLAY LOGO
# =============================
if st.session_state.school_logo:
    st.image(st.session_state.school_logo, width=100)

# =============================
# VOTING SECTION
# =============================
st.subheader("🧾 Enter Your Voting Code")
voting_code = st.text_input("Enter your voting code").strip().upper()
student_class = st.selectbox("Select your class", CLASSES)

if st.session_state.finalized:
    st.error("⚠️ Voting finalized")
    st.stop()

now = datetime.now()
if now < st.session_state.voting_start:
    st.warning("Voting has not started")
    st.stop()
if now > st.session_state.voting_end:
    st.error("Voting ended")
    st.stop()

if voting_code:
    st.session_state.used_codes.setdefault(student_class, set())
    generated_codes = st.session_state.generated_codes
    class_codes = set(generated_codes[generated_codes["Class"]==student_class]["Voting Code"])
    if voting_code not in class_codes:
        st.error("❌ Invalid code")
        st.stop()
    if voting_code in st.session_state.used_codes[student_class]:
        st.error("❌ Code already used")
        st.stop()
    st.success("✅ Code accepted")

    # Candidate voting with summary
    vote_selection = {}
    for post_dict in CANDIDATES:
        post = post_dict["post"]
        st.markdown(f"### {post}")
        cols = st.columns(max(len(post_dict["candidates"]),1))
        for idx, cand in enumerate(post_dict["candidates"]):
            col = cols[idx]
            with col:
                img = st.session_state.candidate_images.get(cand["name"])
                if img:
                    st.image(img, width=120)
                st.markdown(f"**{cand['name']}**")
                choice = st.radio("Vote", ["", "Yes", "No"], key=f"{student_class}_{post}_{cand['name']}")
                if choice:
                    vote_selection.setdefault(post, {})[cand["name"]] = choice

    # Display summary before submission
    if vote_selection:
        st.markdown("### ✅ Your Selected Votes Summary")
        for post, votes in vote_selection.items():
            selected = [cand for cand, v in votes.items() if v=="Yes"]
            st.write(f"{post}: {', '.join(selected) if selected else 'No selection'}")

        if st.button("Submit Votes"):
            for post, votes in vote_selection.items():
                yes_votes = [cand for cand,v in votes.items() if v=="Yes"]
                if len(yes_votes)>1:
                    st.error(f"❌ Only one YES vote allowed for {post}")
                    st.stop()
                for cand in yes_votes:
                    st.session_state.votes[student_class][post][cand] += 1
            st.session_state.used_codes[student_class].add(voting_code)
            save_votes()
            save_used_codes()
            st.success("🎉 Your votes have been recorded!")
            st.balloons()

# =============================
# LIVE CHARTS
# =============================
st.subheader("📊 Live Vote Charts")
for post_dict in CANDIDATES:
    post = post_dict["post"]
    names = [c["name"] for c in post_dict["candidates"]]
    counts = [sum(st.session_state.votes[cls][post].get(name,0) for cls in CLASSES) for name in names]
    fig, ax = plt.subplots()
    ax.bar(names, counts, color="#0047AB")
    ax.set_title(post)
    ax.set_ylabel("Votes")
    ax.set_ylim(0, max(counts+[1])*1.2)
    st.pyplot(fig)

# =============================
# DEVELOPER CREDITS
# =============================
st.markdown("---")
st.markdown("""
**Developed by Stephen Seesay**  
📧 seesay24@gmail.com | 📞 +233249102912  
""")
st.caption("© Nafana Presby SHS | Anonymous Digital Voting System")
