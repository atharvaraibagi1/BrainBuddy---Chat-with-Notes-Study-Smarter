import streamlit as st
import os
from pathlib import Path
from typing import List
import uuid
from concurrent.futures import ThreadPoolExecutor
import time

from langchain_community.vectorstores import FAISS
from langchain_openai import ChatOpenAI
from langchain_text_splitters import RecursiveCharacterTextSplitter
from langchain_community.embeddings import HuggingFaceEmbeddings
from langchain_community.docstore.document import Document

from pptx import Presentation
import docx
from PyPDF2 import PdfReader

from dotenv import load_dotenv
load_dotenv()

# ---------- CONFIG ----------
BASE_FAISS_DIR = "faiss_db"
EMBED_MODEL = "sentence-transformers/all-MiniLM-L6-v2"
CHUNK_SIZE = 1000
CHUNK_OVERLAP = 200

# Page config with custom theme
st.set_page_config(
    page_title="BrainBuddy - Chat with Notes & Study Smarter",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Enhanced CSS with dark mode support
st.markdown("""
<style>
    /* Main header with gradient */
    .main-header {
        font-size: 3rem;
        font-weight: 700;
        background: linear-gradient(120deg, #667eea 0%, #764ba2 100%);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        text-align: center;
        margin-bottom: 0.5rem;
        animation: fadeIn 1s ease-in;
    }
    
    .sub-header {
        text-align: center;
        color: #6c757d;
        font-size: 1.1rem;
        margin-bottom: 2rem;
        animation: fadeIn 1.2s ease-in;
    }
    
    /* Animations */
    @keyframes fadeIn {
        from { opacity: 0; transform: translateY(-10px); }
        to { opacity: 1; transform: translateY(0); }
    }
    
    @keyframes slideIn {
        from { opacity: 0; transform: translateX(-20px); }
        to { opacity: 1; transform: translateX(0); }
    }
    
    /* Button styling */
    .stButton>button {
        width: 100%;
        background: linear-gradient(120deg, #667eea 0%, #764ba2 100%);
        color: white;
        border: none;
        padding: 0.75rem 1.5rem;
        font-size: 1rem;
        font-weight: 600;
        border-radius: 10px;
        transition: all 0.3s ease;
        box-shadow: 0 4px 15px rgba(102, 126, 234, 0.2);
    }
    
    .stButton>button:hover {
        transform: translateY(-2px);
        box-shadow: 0 6px 20px rgba(102, 126, 234, 0.4);
    }
    
    /* Upload box */
    .upload-box {
        border: 2px dashed #667eea;
        border-radius: 15px;
        padding: 3rem;
        text-align: center;
        background: linear-gradient(135deg, rgba(102, 126, 234, 0.05) 0%, rgba(118, 75, 162, 0.05) 100%);
        transition: all 0.3s ease;
    }
    
    .upload-box:hover {
        border-color: #764ba2;
        background: linear-gradient(135deg, rgba(102, 126, 234, 0.1) 0%, rgba(118, 75, 162, 0.1) 100%);
    }
    
    /* Stats boxes */
    .stats-box {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
        color: white;
        padding: 1.5rem;
        border-radius: 15px;
        text-align: center;
        margin: 0.5rem 0;
        box-shadow: 0 4px 15px rgba(102, 126, 234, 0.3);
        transition: all 0.3s ease;
    }
    
    .stats-box:hover {
        transform: translateY(-5px);
        box-shadow: 0 8px 25px rgba(102, 126, 234, 0.4);
    }
    
    .stats-box h3 {
        margin: 0;
        font-size: 2rem;
        font-weight: 700;
    }
    
    .stats-box p {
        margin: 0.5rem 0 0 0;
        opacity: 0.9;
    }
    
    /* Output container - FIXED FOR DARK MODE */
    .output-container {
        background: rgba(102, 126, 234, 0.05);
        backdrop-filter: blur(10px);
        padding: 2rem;
        border-radius: 15px;
        border-left: 4px solid #667eea;
        margin-top: 1rem;
        white-space: pre-wrap;
        box-shadow: 0 4px 15px rgba(0, 0, 0, 0.1);
        animation: slideIn 0.5s ease;
    }
    
    /* Dark mode support for output */
    [data-theme="dark"] .output-container {
        background: rgba(102, 126, 234, 0.1);
        color: #e0e0e0;
    }
    
    /* Info box */
    .info-box {
        background: linear-gradient(135deg, #e3f2fd 0%, #bbdefb 100%);
        padding: 1.5rem;
        border-radius: 12px;
        border-left: 4px solid #2196f3;
        margin: 1rem 0;
        box-shadow: 0 2px 10px rgba(33, 150, 243, 0.2);
    }
    
    /* Chat message styling */
    .stChatMessage {
        background: rgba(102, 126, 234, 0.05);
        border-radius: 15px;
        padding: 1rem;
        margin: 0.5rem 0;
        animation: slideIn 0.3s ease;
    }
    
    /* Sidebar styling */
    [data-testid="stSidebar"] {
        background: linear-gradient(180deg, rgba(102, 126, 234, 0.05) 0%, rgba(118, 75, 162, 0.05) 100%);
    }
    
    /* Radio buttons */
    .stRadio > label {
        background: rgba(102, 126, 234, 0.05);
        padding: 0.75rem 1rem;
        border-radius: 10px;
        margin: 0.25rem 0;
        transition: all 0.3s ease;
    }
    
    .stRadio > label:hover {
        background: rgba(102, 126, 234, 0.1);
        transform: translateX(5px);
    }
    
    /* Progress bar */
    .stProgress > div > div {
        background: linear-gradient(90deg, #667eea 0%, #764ba2 100%);
    }
    
    /* Text area */
    .stTextArea textarea {
        border-radius: 10px;
        border: 2px solid rgba(102, 126, 234, 0.3);
        transition: all 0.3s ease;
    }
    
    .stTextArea textarea:focus {
        border-color: #667eea;
        box-shadow: 0 0 15px rgba(102, 126, 234, 0.2);
    }
    
    /* File uploader */
    [data-testid="stFileUploader"] {
        border-radius: 15px;
        border: 2px dashed rgba(102, 126, 234, 0.3);
        padding: 2rem;
    }
    
    /* Spinner */
    .stSpinner > div {
        border-top-color: #667eea !important;
    }
    
    /* Markdown in output - ensure good contrast */
    .output-container p, .output-container li, .output-container span {
        color: inherit;
    }
    
    /* Chat input */
    .stChatInput textarea {
        border-radius: 25px;
        border: 2px solid rgba(102, 126, 234, 0.3);
    }
    
    /* Success message */
    .stSuccess {
        background: linear-gradient(135deg, #d4edda 0%, #c3e6cb 100%);
        border-radius: 10px;
    }
    
    /* Error message */
    .stError {
        background: linear-gradient(135deg, #f8d7da 0%, #f5c6cb 100%);
        border-radius: 10px;
    }
    
    /* Info message */
    .stInfo {
        background: linear-gradient(135deg, #d1ecf1 0%, #bee5eb 100%);
        border-radius: 10px;
    }
</style>
""", unsafe_allow_html=True)

# Header with animation
st.markdown('<h1 class="main-header">🎓 BrainBuddy - Chat with Notes & Study Smarter</h1>', unsafe_allow_html=True)
st.markdown('<p class="sub-header">Transform your study materials into interactive learning experiences with AI ✨</p>', unsafe_allow_html=True)

# Session states
if "db" not in st.session_state:
    st.session_state.db = None
if "llm" not in st.session_state:
    st.session_state.llm = None
if "docs_text" not in st.session_state:
    st.session_state.docs_text = ""
if "faiss_folder" not in st.session_state:
    st.session_state.faiss_folder = None
if "file_count" not in st.session_state:
    st.session_state.file_count = 0
if "embeddings" not in st.session_state:
    st.session_state.embeddings = None
if "chat_messages" not in st.session_state:
    st.session_state.chat_messages = []

# ---------- OPTIMIZED DOCUMENT LOADERS ----------
@st.cache_data(show_spinner=False)
def load_pdf_text(file_bytes, filename) -> str:
    """Cached PDF loader"""
    try:
        from io import BytesIO
        reader = PdfReader(BytesIO(file_bytes))
        return "\n\n".join([page.extract_text() or "" for page in reader.pages])
    except Exception as e:
        st.warning(f"Error reading {filename}: {str(e)}")
        return ""

@st.cache_data(show_spinner=False)
def load_docx(file_bytes, filename) -> str:
    """Cached DOCX loader"""
    try:
        from io import BytesIO
        doc = docx.Document(BytesIO(file_bytes))
        return "\n".join([p.text for p in doc.paragraphs])
    except Exception as e:
        st.warning(f"Error reading {filename}: {str(e)}")
        return ""

@st.cache_data(show_spinner=False)
def load_pptx(file_bytes, filename) -> str:
    """Cached PPTX loader"""
    try:
        from io import BytesIO
        prs = Presentation(BytesIO(file_bytes))
        texts = []
        for slide in prs.slides:
            for shape in slide.shapes:
                if hasattr(shape, "text"):
                    texts.append(shape.text)
        return "\n".join(texts)
    except Exception as e:
        st.warning(f"Error reading {filename}: {str(e)}")
        return ""

def process_single_file(file):
    """Process a single file and return text"""
    ext = file.name.lower().split(".")[-1]
    file_bytes = file.read()
    
    if ext == "pdf":
        return load_pdf_text(file_bytes, file.name)
    elif ext in ["docx", "doc"]:
        return load_docx(file_bytes, file.name)
    elif ext == "pptx":
        return load_pptx(file_bytes, file.name)
    else:
        return file_bytes.decode("utf-8", errors="ignore")

@st.cache_data(show_spinner=False)
def split_into_chunks(text: str):
    """Cached text splitter"""
    splitter = RecursiveCharacterTextSplitter(
        chunk_size=CHUNK_SIZE,
        chunk_overlap=CHUNK_OVERLAP,
        separators=["\n\n", "\n", ". ", " ", ""]
    )
    return [Document(page_content=chunk) for chunk in splitter.split_text(text)]

# ---------- OPTIMIZED FAISS VECTOR DB ----------
def get_embeddings():
    """Cache embeddings model"""
    if st.session_state.embeddings is None:
        st.session_state.embeddings = HuggingFaceEmbeddings(model_name=EMBED_MODEL)
    return st.session_state.embeddings

def create_vector_db(all_docs: List[Document]):
    """Create FAISS vector DB with local persistence"""
    embeddings = get_embeddings()
    
    folder_id = str(uuid.uuid4())
    faiss_dir = f"{BASE_FAISS_DIR}/{folder_id}"
    os.makedirs(faiss_dir, exist_ok=True)
    
    # Create FAISS index from documents
    db = FAISS.from_documents(
        all_docs,
        embedding=embeddings
    )
    
    # Save FAISS index locally
    db.save_local(faiss_dir)
    st.session_state.faiss_folder = faiss_dir
    return db

# ---------- OPENAI GPT-4O-MINI LLM ----------
@st.cache_resource
def get_llm():
    """Cached OpenAI GPT-4o-mini instance"""
    api_key = os.getenv("OPENAI_API_KEY")
    
    if not api_key:
        st.error("⚠️ OpenAI API key missing!")
        st.markdown("""
        <div class="info-box">
        <h4>🔑 How to get your OpenAI API Key:</h4>
        <ol>
            <li>Go to <a href="https://platform.openai.com/api-keys" target="_blank">https://platform.openai.com/api-keys</a></li>
            <li>Sign in or create an account</li>
            <li>Click "Create new secret key"</li>
            <li>Copy the key (starts with "sk-")</li>
            <li>Create file: <code>.env</code></li>
            <li>Add: <code>OPENAI_API_KEY=sk-your_key_here</code></li>
        </ol>
        <p><strong>Note:</strong> GPT-4o-mini is very affordable (~$0.15 per 1M tokens)</p>
        </div>
        """, unsafe_allow_html=True)
        st.stop()
    
    return ChatOpenAI(
        model="gpt-4o-mini",
        api_key=api_key,
        temperature=0.1,
        max_tokens=1000
    )

def llm_task(prompt: str) -> str:
    """Execute LLM task with OpenAI GPT-4o-mini"""
    if st.session_state.llm is None:
        st.session_state.llm = get_llm()
    
    try:
        response = st.session_state.llm.invoke(prompt)
        return response.content.strip()
    except Exception as e:
        st.error(f"❌ Error generating response: {str(e)}")
        return "Error: Unable to generate response. Please check your API key and try again."

# ---------- SIDEBAR ----------
with st.sidebar:
    st.markdown("### 📊 Dashboard")
    
    if st.session_state.db:
        col1, col2 = st.columns(2)
        with col1:
            st.markdown(f'<div class="stats-box"><h3>{st.session_state.file_count}</h3><p>📄 Files</p></div>', unsafe_allow_html=True)
        with col2:
            word_count = len(st.session_state.docs_text.split())
            st.markdown(f'<div class="stats-box"><h3>{word_count:,}</h3><p>📝 Words</p></div>', unsafe_allow_html=True)
        
        st.markdown("---")
        st.markdown("### 🎯 Study Mode")
        option = st.radio(
            "Select a feature:",
            [
                "💬 Ask Questions",
                "📝 Summary",
                "✨ Smart Notes",
                "🎯 MCQs",
                "📌 Glossary",
                "📇 Flashcards"
            ],
            label_visibility="collapsed"
        )
        
        st.session_state.option = option
        
        st.markdown("---")
        
        # Clear chat history button (only show in Ask Questions mode)
        if option == "💬 Ask Questions" and len(st.session_state.chat_messages) > 0:
            if st.button("🗑️ Clear Chat History", use_container_width=True):
                st.session_state.chat_messages = []
                st.rerun()
        
        if st.button("🔄 Clear All Data", use_container_width=True):
            # Clean up FAISS folder
            if st.session_state.faiss_folder and os.path.exists(st.session_state.faiss_folder):
                import shutil
                shutil.rmtree(st.session_state.faiss_folder)
            for key in list(st.session_state.keys()):
                del st.session_state[key]
            st.rerun()
    else:
        st.info("👆 Upload files to get started")
        st.markdown("### 📚 Supported Formats")
        st.markdown("""
        - 📄 PDF Documents
        - 📝 Word Documents (.docx)
        - 📊 PowerPoint (.pptx)
        - 📃 Text Files (.txt)
        """)
        
        st.markdown("---")
        st.markdown("### 🔧 Setup Required")
        st.markdown("""
        **OpenAI API Key:**
        1. Visit [platform.openai.com](https://platform.openai.com/api-keys)
        2. Create API key
        3. Add to `.env` file
        
        **💰 Cost:** ~$0.15 per 1M tokens
        """)

# ---------- MAIN CONTENT ----------
if not st.session_state.db:
    # Upload section
    st.markdown("### 📤 Upload Study Materials")
    
    uploaded_files = st.file_uploader(
        "Drag and drop files or click to browse",
        type=["pdf", "pptx", "docx", "txt"],
        accept_multiple_files=True,
        label_visibility="collapsed"
    )
    
    if uploaded_files:
        st.info(f"📁 {len(uploaded_files)} file(s) selected")
        
        col1, col2, col3 = st.columns([1, 2, 1])
        with col2:
            if st.button("🚀 Process Files", use_container_width=True):
                progress_bar = st.progress(0)
                status_text = st.empty()
                
                try:
                    # Step 1: Read files
                    status_text.text("📖 Reading files...")
                    progress_bar.progress(20)
                    
                    all_docs = []
                    full_text = ""
                    
                    # Process files in parallel for speed
                    with ThreadPoolExecutor(max_workers=4) as executor:
                        texts = list(executor.map(process_single_file, uploaded_files))
                    
                    progress_bar.progress(40)
                    
                    # Step 2: Chunk text
                    status_text.text("✂️ Splitting into chunks...")
                    for text in texts:
                        if text.strip():
                            full_text += text + "\n\n"
                            all_docs.extend(split_into_chunks(text))
                    
                    if not all_docs:
                        st.error("❌ No text content found in uploaded files!")
                        progress_bar.empty()
                        status_text.empty()
                    else:
                        progress_bar.progress(60)
                        
                        # Step 3: Store metadata
                        status_text.text("🧠 Preparing embeddings...")
                        st.session_state.docs_text = full_text
                        st.session_state.file_count = len(uploaded_files)
                        
                        progress_bar.progress(80)
                        
                        # Step 4: Build FAISS vector DB
                        status_text.text("💾 Building FAISS knowledge base...")
                        st.session_state.db = create_vector_db(all_docs)
                        
                        progress_bar.progress(100)
                        status_text.empty()
                        progress_bar.empty()
                        
                        st.success("✅ Documents processed successfully with FAISS!")
                        time.sleep(1)
                        st.rerun()
                    
                except Exception as e:
                    st.error(f"❌ Error processing files: {str(e)}")
                    progress_bar.empty()
                    status_text.empty()
    else:
        st.markdown("""
        <div class="upload-box">
            <h3>📚 Get Started</h3>
            <p>Upload your study materials to begin your AI-powered learning journey!</p>
            <p style="color: #6c757d; margin-top: 1rem;">Powered by OpenAI GPT-4o-mini 🚀</p>
        </div>
        """, unsafe_allow_html=True)

else:
    retriever = st.session_state.db.as_retriever(search_kwargs={"k": 4})
    option = st.session_state.get("option", "💬 Ask Questions")
    
    # ---------- CHATBOT MODE (Ask Questions) ----------
    if option == "💬 Ask Questions":
        st.markdown("### 💬 Chat with Your Documents")
        
        # Display chat history
        for message in st.session_state.chat_messages:
            with st.chat_message(message["role"]):
                st.markdown(message["content"])
        
        # Chat input
        if prompt := st.chat_input("Ask a question about your documents..."):
            # Add user message to chat history
            st.session_state.chat_messages.append({"role": "user", "content": prompt})
            
            # Display user message
            with st.chat_message("user"):
                st.markdown(prompt)
            
            # Generate assistant response
            with st.chat_message("assistant"):
                with st.spinner("Thinking..."):
                    try:
                        # Retrieve relevant documents
                        docs = retriever.invoke(prompt)
                        source_text = "\n\n".join([d.page_content for d in docs])
                        
                        # Limit source text
                        if len(source_text) > 3000:
                            source_text = source_text[:3000] + "..."
                        
                        # Build conversation context
                        chat_history = "\n".join([
                            f"{'User' if msg['role'] == 'user' else 'Assistant'}: {msg['content']}"
                            for msg in st.session_state.chat_messages[-6:]  # Last 3 exchanges
                        ])
                        
                        full_prompt = f"""You are a helpful AI assistant. Answer the question based on the context provided and the conversation history.

Context from documents:
{source_text}

Recent conversation:
{chat_history}

Answer the current question clearly and concisely."""
                        
                        response = llm_task(full_prompt)
                        st.markdown(response)
                        
                        # Add assistant response to chat history
                        st.session_state.chat_messages.append({"role": "assistant", "content": response})
                        
                    except Exception as e:
                        error_msg = f"❌ Error: {str(e)}"
                        st.error(error_msg)
                        st.session_state.chat_messages.append({"role": "assistant", "content": error_msg})
    
    # ---------- OTHER MODES (Single Query) ----------
    else:
        st.markdown("### 🤔 What would you like to learn?")
        
        user_query = st.text_area(
            "Enter your question or topic:",
            height=100,
            placeholder="e.g., Explain photosynthesis in simple terms..."
        )
        
        col1, col2, col3 = st.columns([1, 1, 1])
        with col2:
            go = st.button("✨ Generate", use_container_width=True)
        
        if go and user_query:
            with st.spinner("🤖 AI is thinking..."):
                try:
                    docs = retriever.invoke(user_query)
                    source_text = "\n\n".join([d.page_content for d in docs])
                    
                    if len(source_text) > 3000:
                        source_text = source_text[:3000] + "..."
                    
                    prompts = {
                        "📝 Summary": f"""Create a comprehensive summary of the following content in clear bullet points:

{source_text}

Summary:""",
                        
                        "✨ Smart Notes": f"""Create well-organized study notes with key concepts from this content:

{source_text}

Notes:""",
                        
                        "🎯 MCQs": f"""Generate 5 multiple-choice questions based on this content. For each question:
- Provide 4 options (A, B, C, D)
- Mark the correct answer
- Give a brief explanation

Content:
{source_text}

Questions:""",
                        
                        "📌 Glossary": f"""Extract and define 10 key terms from this content in the format:
Term: Definition

Content:
{source_text}

Glossary:""",
                        
                        "📇 Flashcards": f"""Create 10 flashcards in this format:
Q: [question]
A: [answer]

Content:
{source_text}

Flashcards:"""
                    }
                    
                    output = llm_task(prompts[option])
                    
                    st.markdown("---")
                    st.markdown("### ✅ Result")
                    st.markdown(f'<div class="output-container">{output}</div>', unsafe_allow_html=True)
                    
                except Exception as e:
                    st.error(f"❌ Error: {str(e)}")

# Footer
st.markdown("---")
st.markdown("""
<div style='text-align: center; color: #6c757d; padding: 1rem;'>
    <p>⚡ Powered by OpenAI GPT-4o-mini + LangChain + FAISS | Made with ❤️ for learners</p>
    <p style='font-size: 0.9rem;'>🎓 MSc Data Science Semester III - Deep Learning & Generative AI Project</p>
    <p style='font-size: 0.85rem; margin-top: 0.5rem;'>Atharva Raibagi | SAP ID: 86092400006</p>
    <p style='font-size: 0.85rem; margin-top: 0.5rem;'>Himansi Raval | SAP ID: 86092400014</p>
</div>
""", unsafe_allow_html=True)
