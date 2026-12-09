"""
NotebookLM-style AI Study Assistant
Run locally: streamlit run app.py
Designed for Google Colab + Streamlit Community Cloud.
"""
from __future__ import annotations

import os
import re
import io
import json
import time
import math
import hashlib
import tempfile
import textwrap
import subprocess
from pathlib import Path
from typing import Any

import streamlit as st
import numpy as np
from pypdf import PdfReader
from docx import Document
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.dml import MSO_THEME_COLOR
from google import genai
from google.genai import types

# ----------------------------- Configuration -----------------------------
APP_TITLE = "StudyPilot AI"
DEFAULT_MODEL = os.getenv("GEMINI_MODEL", "gemini-3.5-flash")
EMBED_MODEL = os.getenv("GEMINI_EMBED_MODEL", "gemini-embedding-001")
CHUNK_CHARS = 1800
CHUNK_OVERLAP = 250
TOP_K = 6
MAX_SOURCE_CHARS = 100_000

st.set_page_config(page_title=APP_TITLE, page_icon="📚", layout="wide",
                   initial_sidebar_state="expanded")

# Keep source state explicit for this browser session.
st.session_state.setdefault("sources", {})
st.session_state.setdefault("index", None)
st.session_state.setdefault("source_errors", [])
st.session_state.setdefault("source_status", "No sources added")
st.session_state.setdefault("chat_history", [])


# ----------------------------- Utilities ---------------------------------
def clean_text(value: str) -> str:
    value = value.replace("\x00", " ")
    value = re.sub(r"[ \t]+", " ", value)
    value = re.sub(r"\n{3,}", "\n\n", value)
    return value.strip()


def split_chunks(text: str, size: int = CHUNK_CHARS, overlap: int = CHUNK_OVERLAP):
    text = clean_text(text)
    if not text:
        return []
    chunks, start = [], 0
    while start < len(text):
        end = min(start + size, len(text))
        if end < len(text):
            boundary = max(text.rfind("\n", start, end), text.rfind(". ", start, end))
            if boundary > start + size * 0.55:
                end = boundary + 1
        piece = text[start:end].strip()
        if piece:
            chunks.append(piece)
        if end >= len(text):
            break
        start = max(end - overlap, start + 1)
    return chunks


def parse_subtitle_file(raw: bytes, suffix: str) -> str:
    """Extract readable caption text from SRT/VTT subtitle files."""
    text = raw.decode("utf-8-sig", errors="replace")
    lines = []
    for line in text.splitlines():
        line = line.strip()
        if not line or line.upper() == "WEBVTT" or line.startswith("NOTE"):
            continue
        if re.fullmatch(r"\d+", line):
            continue
        if re.match(r"^(?:\d{2}:)?\d{2}:\d{2}[,.]\d{3}\s+-->\s+", line):
            continue
        if line.startswith(("Kind:", "Language:")):
            continue
        line = re.sub(r"<[^>]+>", "", line)
        line = line.replace("&amp;", "&").replace("&lt;", "<").replace("&gt;", ">")
        if line:
            lines.append(line)
    return clean_text("\n".join(lines))


def extract_upload(upload) -> tuple[str, str]:
    name = upload.name
    raw = upload.getvalue()
    suffix = Path(name).suffix.lower()
    if suffix in (".srt", ".vtt"):
        text = parse_subtitle_file(raw, suffix)
        if not text:
            raise ValueError("No caption text was found in this subtitle file.")
        return text, name
    if suffix == ".pdf":
        reader = PdfReader(io.BytesIO(raw))
        pages = []
        for i, page in enumerate(reader.pages, 1):
            txt = page.extract_text() or ""
            if txt.strip():
                pages.append(f"[Page {i}]\n{txt}")
        return clean_text("\n\n".join(pages)), name
    if suffix == ".docx":
        doc = Document(io.BytesIO(raw))
        paragraphs = [p.text for p in doc.paragraphs if p.text.strip()]
        for ti, table in enumerate(doc.tables, 1):
            rows = [" | ".join(cell.text.strip() for cell in row.cells) for row in table.rows]
            paragraphs.append(f"[Table {ti}]\n" + "\n".join(rows))
        return clean_text("\n".join(paragraphs)), name
    if suffix in (".txt", ".md", ".csv"):
        return clean_text(raw.decode("utf-8", errors="replace")), name
    if suffix == ".doc":
        raise ValueError("Legacy .doc files are not supported. Save as .docx or .pdf.")
    raise ValueError(f"Unsupported file type: {suffix or 'unknown'}")


def fetch_url(url: str) -> tuple[str, str]:
    url = url.strip()
    if not re.match(r"^https?://", url, re.I):
        raise ValueError("Please enter a full URL beginning with http:// or https://.")
    if "youtube.com" in url or "youtu.be" in url:
        try:
            from youtube_transcript_api import YouTubeTranscriptApi
            match = re.search(r"(?:v=|youtu\.be/|shorts/)([A-Za-z0-9_-]{11})", url)
            if not match:
                raise ValueError("Could not identify the YouTube video ID.")
            video_id = match.group(1)
            api = YouTubeTranscriptApi()
            # youtube-transcript-api changed its public interface across releases.
            if hasattr(api, "fetch"):
                transcript = api.fetch(video_id)
            else:
                transcript = YouTubeTranscriptApi.get_transcript(video_id)
            text = " ".join(
                item.text if hasattr(item, "text") else item.get("text", "")
                for item in transcript
            )
            if not text.strip():
                raise ValueError("YouTube returned an empty transcript.")
            return clean_text(text), f"YouTube: {video_id}"
        except Exception as exc:
            detail = str(exc)
            lower = detail.lower()
            if any(term in lower for term in ("ipblocked", "requestblocked", "blocked", "cloud provider", "too many requests")):
                reason = ("YouTube is blocking transcript requests from this app's cloud-server IP. "
                          "This cannot reliably be fixed by changing the Gemini key or reinstalling the package. "
                          "Paste the transcript below or upload an .srt/.vtt captions file instead.")
            elif any(term in lower for term in ("transcriptsdisabled", "transcript is disabled", "no transcript")):
                reason = ("No accessible captions were found for this video. If captions are available in YouTube, "
                          "download/export them as .srt or .vtt and upload that file, or paste the transcript below.")
            else:
                reason = ("Automatic transcript retrieval failed. The video may be private, age-restricted, "
                          "unavailable, or inaccessible from the hosting server. You can still upload .srt/.vtt "
                          "captions or paste the transcript manually.")
            raise ValueError(reason + " Technical details: " + detail[:500])
    try:
        import trafilatura
        downloaded = trafilatura.fetch_url(url)
        extracted = trafilatura.extract(downloaded, include_comments=False,
                                       include_tables=True) if downloaded else None
        if not extracted:
            raise ValueError("No readable article text was found on this page.")
        return clean_text(extracted), url
    except Exception as exc:
        raise ValueError("Website extraction failed: " + str(exc))


def get_client(api_key: str):
    return genai.Client(api_key=api_key)


def generate(client, prompt: str, model: str, temperature: float = 0.35) -> str:
    response = client.models.generate_content(
        model=model,
        contents=prompt,
        config=types.GenerateContentConfig(
            temperature=temperature,
            max_output_tokens=8192,
        ),
    )
    return (response.text or "").strip()


def embed_texts(client, texts: list[str], model: str, task_type: str = "RETRIEVAL_DOCUMENT"):
    """Create normalized Gemini embeddings using the correct task type."""
    vectors = []
    for text in texts:
        result = client.models.embed_content(
            model=model,
            contents=text,
            config=types.EmbedContentConfig(task_type=task_type, output_dimensionality=768),
        )
        if not result.embeddings or not result.embeddings[0].values:
            raise ValueError("The embedding service returned an empty vector.")
        vector = np.asarray(result.embeddings[0].values, dtype=np.float32)
        norm = np.linalg.norm(vector)
        vectors.append(vector / norm if norm else vector)
    return np.vstack(vectors)


def build_index(client, sources: dict[str, str], embed_model: str):
    chunks, metadata = [], []
    for source_name, content in sources.items():
        source_chunks = split_chunks(content)
        for idx, chunk in enumerate(source_chunks):
            chunks.append(chunk)
            metadata.append({"source": source_name, "chunk": idx + 1})
    if not chunks:
        raise ValueError("No readable text found in the supplied sources.")
    try:
        vectors = embed_texts(client, chunks, embed_model, "RETRIEVAL_DOCUMENT")
        return {"chunks": chunks, "metadata": metadata, "vectors": vectors,
                "mode": f"Gemini embeddings ({embed_model})", "vectorizer": None}
    except Exception as exc:
        # Keep the app usable when Gemini's embedding endpoint/model is unavailable.
        try:
            from sklearn.feature_extraction.text import TfidfVectorizer
            vectorizer = TfidfVectorizer(max_features=50000, ngram_range=(1, 2),
                                         stop_words="english")
            matrix = vectorizer.fit_transform(chunks)
            if matrix.shape[1] == 0:
                raise ValueError("The source text did not contain searchable terms.")
            return {"chunks": chunks, "metadata": metadata, "vectors": matrix,
                    "mode": f"TF-IDF fallback (embedding issue: {str(exc)[:160]})",
                    "vectorizer": vectorizer}
        except Exception as fallback_exc:
            raise RuntimeError(f"Gemini embeddings failed ({exc}); TF-IDF fallback failed ({fallback_exc}).")


def retrieve(client, index, question: str, model: str, top_k: int = TOP_K):
    question = clean_text(question)
    if not question:
        return []
    if index.get("vectorizer") is not None:
        qv = index["vectorizer"].transform([question])
        scores = (index["vectors"] @ qv.T).toarray().ravel()
    else:
        # Queries must use RETRIEVAL_QUERY, not RETRIEVAL_DOCUMENT.
        qv = embed_texts(client, [question], model, "RETRIEVAL_QUERY")[0]
        scores = index["vectors"] @ qv
    chosen = np.argsort(scores)[::-1][:min(top_k, len(scores))]
    return [(float(scores[i]), index["metadata"][i], index["chunks"][i])
            for i in chosen if scores[i] > 0]


def parse_json_response(raw: str):
    """Parse JSON even when a model wraps it in markdown fences or prose."""
    raw = (raw or "").strip()
    raw = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw, flags=re.I)
    try:
        return json.loads(raw)
    except json.JSONDecodeError:
        # Recover the first JSON object/array from occasional leading/trailing text.
        for opener, closer in (("[", "]"), ("{", "}")):
            first, last = raw.find(opener), raw.rfind(closer)
            if first >= 0 and last > first:
                try:
                    return json.loads(raw[first:last + 1])
                except json.JSONDecodeError:
                    continue
        raise ValueError("The AI returned invalid JSON. Please try again.")


def context_for(results):
    if not results:
        return "No matching source passages were retrieved."
    parts = []
    for score, meta, chunk in results:
        parts.append(f"[Source: {meta['source']} | chunk {meta['chunk']} | relevance {score:.3f}]\n{chunk}")
    return "\n\n---\n\n".join(parts)


def require_sources():
    if not st.session_state.get("index"):
        st.warning("Add and index at least one source in the **Sources** section first.")
        return False
    return True


def source_prompt(task: str, context: str, extra: str = ""):
    return f"""You are an accurate, student-friendly study assistant.
Use the supplied source excerpts as the primary evidence. Do not invent facts or citations.
If the excerpts do not contain an answer, say so clearly and identify what is missing.
Cite factual claims inline using the exact source labels, for example [filename, chunk 2].
Explain technical terms in simple language and use examples when useful.

TASK:
{task}

ADDITIONAL INSTRUCTIONS:
{extra}

SOURCE EXCERPTS:
{context}
"""


# ----------------------------- Sidebar -----------------------------------
with st.sidebar:
    st.markdown("## 📚 StudyPilot AI")
    st.caption("Your source-grounded learning workspace")
    api_key = st.text_input("Gemini API key", type="password",
                            value=st.session_state.get("api_key", ""),
                            help="Stored only in this Streamlit session. For deployment, use Secrets.")
    if api_key:
        st.session_state.api_key = api_key
    model = st.text_input("Gemini Flash model", value=st.session_state.get("model", DEFAULT_MODEL))
    st.session_state.model = model.strip() or DEFAULT_MODEL
    embed_model = st.text_input("Embedding model", value=st.session_state.get("embed_model", EMBED_MODEL))
    st.session_state.embed_model = embed_model.strip() or EMBED_MODEL
    st.divider()
    st.markdown("**Privacy & usage**")
    st.caption("Files are processed in app memory for this session. Do not upload confidential or sensitive documents. Gemini API usage may incur charges and is subject to Google quotas.")
    st.caption("For Streamlit Cloud, add `GEMINI_API_KEY` under App → Settings → Secrets.")


# ----------------------------- Header ------------------------------------
st.title("📚 StudyPilot AI")
st.markdown("Upload your learning material, ask questions across sources, and turn it into exam-ready study resources.")
if not st.session_state.get("api_key") and not os.getenv("GEMINI_API_KEY"):
    st.info("Enter your Gemini API key in the sidebar to enable AI features.")
try:
    secret_key = st.secrets.get("GEMINI_API_KEY", "")
except Exception:
    secret_key = ""
key = st.session_state.get("api_key") or os.getenv("GEMINI_API_KEY") or secret_key
try:
    client = get_client(key) if key else None
except Exception as exc:
    client = None
    st.error(f"Could not initialize Gemini: {exc}")

tabs = st.tabs(["📂 Sources", "📖 PDF Explanation", "📝 Study Guides",
                "🧠 MCQs & Quizzes", "🎬 Video Overviews",
                "💬 Ask Questions", "📊 PowerPoint"])


# ----------------------------- Sources -----------------------------------
with tabs[0]:
    st.subheader("Knowledge sources")
    st.caption(f"Status: {st.session_state.get('source_status', 'No sources added')}")
    st.write("Add multiple PDFs, Word documents, text files, website pages, or YouTube videos with accessible captions.")
    uploads = st.file_uploader("Upload files", type=["pdf", "docx", "txt", "md", "csv", "srt", "vtt"],
                               accept_multiple_files=True,
                               help="You can also upload YouTube captions as .srt or .vtt files.")
    urls = st.text_area("Website / YouTube links (one URL per line)", height=90,
                        placeholder="https://example.com/article\nhttps://www.youtube.com/watch?v=...")
    with st.expander("YouTube transcript fallback (use if automatic import is blocked)"):
        st.caption("If Streamlit Cloud cannot access YouTube captions, paste the transcript text here. It will be indexed like any other source.")
        manual_video_url = st.text_input("YouTube video URL (optional)", key="manual_video_url")
        manual_transcript = st.text_area("Paste transcript text", height=160, key="manual_transcript",
                                         placeholder="Paste the video's transcript here...")
    col1, col2 = st.columns([1, 2])
    with col1:
        replace_sources = st.checkbox("Replace existing sources", value=False)
    with col2:
        st.caption("Scanned/image-only PDFs may need OCR before their text can be indexed.")

    has_manual_transcript = bool(st.session_state.get("manual_transcript", "").strip())
    if st.button("➕ Add sources and build knowledge index", type="primary",
                 disabled=not (uploads or urls.strip() or has_manual_transcript)):
        if not client:
            st.error("Add your Gemini API key in the sidebar first.")
        else:
            sources = {} if replace_sources else dict(st.session_state.get("sources", {}))
            if replace_sources:
                st.session_state.index = None
            errors = []
            progress = st.progress(0)
            items = list(uploads or []) + [u.strip() for u in urls.splitlines() if u.strip()]
            if has_manual_transcript:
                video_label = st.session_state.get("manual_video_url", "").strip()
                manual_name = f"YouTube transcript: {video_label}" if video_label else "Pasted YouTube transcript"
                sources[manual_name] = clean_text(st.session_state.manual_transcript)[:MAX_SOURCE_CHARS]
            total_items = max(1, len(items))
            for i, item in enumerate(items):
                try:
                    if isinstance(item, str):
                        content, name = fetch_url(item)
                    else:
                        content, name = extract_upload(item)
                    if not content.strip():
                        raise ValueError("No readable text could be extracted. This may be a scanned PDF requiring OCR.")
                    sources[name] = content[:MAX_SOURCE_CHARS]
                except Exception as exc:
                    errors.append(f"{getattr(item, 'name', item)}: {exc}")
                progress.progress((i + 1) / total_items)

            # Preserve successfully extracted text even if indexing needs to be retried.
            st.session_state.sources = sources
            st.session_state.source_errors = errors
            st.session_state.source_status = "Extracted; indexing pending" if sources else "Extraction failed"
            if sources:
                with st.spinner("Chunking sources and creating the search index…"):
                    try:
                        index = build_index(client, sources, st.session_state.embed_model)
                        st.session_state.index = index
                        st.session_state.source_status = "Indexed"
                        st.success(f"Indexed {len(sources)} source(s), {len(index['chunks'])} chunks. Search: {index['mode']}")
                    except Exception as exc:
                        st.session_state.index = None
                        st.session_state.source_status = "Indexing failed"
                        st.error(f"Indexing failed: {exc}")
            for err in errors:
                st.warning(err)

    # If extracted sources were saved but indexing did not complete, allow a retry
    # without requiring the user to upload the same documents again.
    if st.session_state.get("sources") and not st.session_state.get("index"):
        if st.button("🔄 Build index from saved sources", key="rebuild_source_index"):
            if not client:
                st.error("Add your Gemini API key in the sidebar first.")
            else:
                try:
                    with st.spinner("Building the knowledge index from saved sources…"):
                        index = build_index(client, st.session_state.sources, st.session_state.embed_model)
                        st.session_state.index = index
                    st.session_state.source_status = "Indexed"
                    st.success(f"Index ready: {len(index['chunks'])} chunks. Search: {index['mode']}")
                except Exception as exc:
                    st.session_state.index = None
                    st.session_state.source_status = "Indexing failed"
                    st.error(f"Indexing failed: {exc}")

    if st.session_state.get("sources"):
        st.markdown("#### Added sources")
        for name, content in st.session_state.sources.items():
            with st.expander(f"📄 {name} · {len(content):,} characters"):
                st.write(content[:1200] + ("…" if len(content) > 1200 else ""))
        if st.button("Clear all sources and index"):
            st.session_state.sources = {}
            st.session_state.index = None
            st.session_state.source_status = "No sources added"
            st.session_state.source_errors = []
            st.rerun()
    if st.session_state.get("index"):
        st.success(f"Knowledge base ready · {len(st.session_state.index['chunks'])} chunks · {st.session_state.index['mode']}")
    elif st.session_state.get("sources"):
        st.warning("Sources are saved in this session, but the search index is not ready yet. Use the rebuild button above.")
    else:
        st.info("No sources added yet. Upload a document and click 'Add sources and build knowledge index'.")


# ----------------------------- PDF Explanation ---------------------------
with tabs[1]:
    st.subheader("Chapter-wise / topic-wise explanation")
    st.caption("Works with any indexed source, including PDFs, DOCX files, text, websites, and transcripts.")
    scope = st.text_input("Chapter, topic, or section (optional)", placeholder="e.g. Chapter 3: Database Models")
    level = st.selectbox("Explanation level", ["Simple beginner-friendly", "University exam level", "Detailed advanced"])
    if st.button("Generate explanation", key="explain"):
        if require_sources() and client:
            query = scope or "Identify the main chapters, sections, and important topics in the sources."
            with st.spinner("Finding relevant passages and writing the explanation…"):
                try:
                    hits = retrieve(client, st.session_state.index, query, st.session_state.embed_model, 12)
                    if not hits:
                        st.warning("No relevant passages were found. Try a more specific topic or check that your document contains selectable text.")
                        st.stop()
                    prompt = source_prompt(
                        "Create a structured explanation of the requested topic. Include a clear definition, "
                        "step-by-step explanation, important subheadings, practical examples, key terms, "
                        "a short summary, and likely exam points. If the source has chapter/page labels, preserve them.",
                        context_for(hits),
                        f"Target: {query}\nLevel: {level}\nUse clear headings and avoid unsupported additions."
                    )
                    st.session_state.explanation = generate(client, prompt, st.session_state.model)
                except Exception as exc:
                    st.error(f"Generation failed: {exc}")
    if st.session_state.get("explanation"):
        st.markdown(st.session_state.explanation)
        st.download_button("Download explanation (.md)", st.session_state.explanation,
                           "explanation.md", "text/markdown")


# ----------------------------- Study Guides ------------------------------
with tabs[2]:
    st.subheader("Exam-ready study guide")
    guide_topic = st.text_input("Study guide topic / chapter", key="guide_topic")
    guide_type = st.multiselect("Include sections", ["Detailed notes", "Definitions",
        "Key points", "Examples", "Short questions", "Long questions",
        "Important terms", "Quick revision summary"],
        default=["Detailed notes", "Definitions", "Key points", "Examples",
                 "Short questions", "Long questions", "Quick revision summary"])
    if st.button("Create study guide", key="make_guide"):
        if require_sources() and client:
            if not guide_type:
                st.warning("Select at least one section for your study guide.")
            else:
                with st.spinner("Preparing your study guide…"):
                    try:
                        hits = retrieve(client, st.session_state.index,
                                        guide_topic or "main concepts and topics", st.session_state.embed_model, 12)
                        if not hits:
                            st.warning("No relevant passages were found. Try a broader topic or check your source text.")
                        else:
                            task = "Create a comprehensive but readable university study guide using these sections: " + ", ".join(guide_type)
                            st.session_state.guide = generate(
                                client, source_prompt(task, context_for(hits),
                                f"Topic: {guide_topic or 'All main topics'}. Use numbered headings, examples and exam-focused language."),
                                st.session_state.model)
                    except Exception as exc:
                        st.error(f"Generation failed: {exc}")
    if st.session_state.get("guide"):
        st.markdown(st.session_state.guide)
        st.download_button("Download study guide (.md)", st.session_state.guide,
                           "study_guide.md", "text/markdown")


# ----------------------------- MCQs & Quizzes ----------------------------
with tabs[3]:
    st.subheader("Generate an MCQ quiz")
    quiz_topic = st.text_input("Quiz topic", key="quiz_topic")
    num_q = st.slider("Number of questions", 5, 25, 10)
    difficulty = st.select_slider("Difficulty", options=["Easy", "Mixed", "Hard"], value="Mixed")
    if st.button("Generate quiz", key="gen_quiz"):
        if require_sources() and client:
            with st.spinner("Generating source-based questions…"):
                try:
                    hits = retrieve(client, st.session_state.index, quiz_topic or "important concepts",
                                    st.session_state.embed_model, 12)
                    if not hits:
                        st.warning("No relevant passages were found for this quiz topic.")
                        st.stop()
                    prompt = source_prompt(
                        f"""Create exactly {num_q} multiple-choice questions at {difficulty} difficulty.
Return ONLY valid JSON array. Each item must have keys:
question (string), options (object with A/B/C/D string values), answer (one of A/B/C/D),
explanation (string), citation (string with source and chunk).
Ensure exactly one correct answer and plausible distractors.""",
                        context_for(hits), "Do not wrap the JSON in markdown fences.")
                    raw = generate(client, prompt, st.session_state.model, 0.25)
                    quiz = parse_json_response(raw)
                    if not isinstance(quiz, list) or len(quiz) != num_q:
                        raise ValueError(f"Expected exactly {num_q} questions; received {len(quiz) if isinstance(quiz, list) else 'invalid data'}.")
                    for qn, item in enumerate(quiz, 1):
                        if not isinstance(item, dict) or not str(item.get("question", "")).strip():
                            raise ValueError(f"Question {qn} is missing its question text.")
                        options = item.get("options")
                        if not isinstance(options, dict) or not all(k in options for k in ("A", "B", "C", "D")):
                            raise ValueError(f"Question {qn} must contain options A, B, C and D.")
                        if item.get("answer") not in ("A", "B", "C", "D"):
                            raise ValueError(f"Question {qn} has an invalid correct answer.")
                    st.session_state.quiz = quiz
                    st.session_state.quiz_submitted = False
                except Exception as exc:
                    st.error(f"Quiz generation failed: {exc}")
    quiz = st.session_state.get("quiz")
    if quiz:
        st.markdown(f"**{len(quiz)} questions** · {difficulty}")
        with st.form("quiz_form"):
            answers = {}
            for i, q in enumerate(quiz):
                st.markdown(f"**Q{i+1}. {q['question']}**")
                opts = q.get("options", {})
                answers[str(i)] = st.radio("Choose one", list(opts.keys()),
                    format_func=lambda k, o=opts: f"{k}. {o[k]}",
                    key=f"quiz_{i}", index=None, label_visibility="collapsed")
            submitted = st.form_submit_button("Submit answers and calculate score")
        if submitted:
            st.session_state.quiz_answers = answers
            st.session_state.quiz_submitted = True
        if st.session_state.get("quiz_submitted"):
            answers = st.session_state.quiz_answers
            score = sum(1 for i, q in enumerate(quiz) if answers.get(str(i)) == q.get("answer"))
            st.metric("Your score", f"{score} / {len(quiz)}", f"{score/len(quiz)*100:.0f}%")
            for i, q in enumerate(quiz):
                selected, correct = answers.get(str(i)), q.get("answer")
                st.markdown(f"**Q{i+1}: {'✅ Correct' if selected == correct else '❌ Incorrect'}**")
                st.write(f"Correct answer: **{correct}. {q.get('options', {}).get(correct, '')}**")
                st.write(q.get("explanation", ""))
                st.caption(q.get("citation", "Source citation not supplied"))


# ----------------------------- Video Overview ----------------------------
with tabs[4]:
    st.subheader("Educational MP4 video overview")
    st.info("Creates a narrated lesson video from designed title/content slides, with subtitles and transitions. It does not generate photorealistic AI footage.")
    video_topic = st.text_input("Video topic", key="video_topic")
    duration = st.slider("Target duration (minutes)", 3, 15, 3)
    voice_lang = st.selectbox("Narration language", ["en", "ur", "hi"], format_func=lambda x: {"en":"English","ur":"Urdu","hi":"Hindi"}[x])
    if st.button("Generate narrated MP4", key="make_video"):
        if require_sources() and client:
            try:
                with st.spinner("Writing a narrated lesson script…"):
                    hits = retrieve(client, st.session_state.index,
                                    video_topic or "overview of the source material",
                                    st.session_state.embed_model, 12)
                    script_prompt = source_prompt(
                        f"""Write a teaching script for a {duration}-minute educational video.
Return JSON with a `title` string and `scenes` array. Each scene has `heading`, `narration`,
and `on_screen_points` (array of 2-4 short strings). Aim for about {duration*115} spoken words.
Make it coherent, introductory, explanatory, example-rich, and conclude with a recap.""",
                        context_for(hits), f"Topic: {video_topic or 'Source overview'}. Return valid JSON only.")
                    raw = generate(client, script_prompt, st.session_state.model, 0.4)
                    video_data = parse_json_response(raw)
                    if not isinstance(video_data, dict) or not isinstance(video_data.get("scenes"), list):
                        raise ValueError("The AI returned an invalid video script.")
                from gtts import gTTS
                from PIL import Image, ImageDraw, ImageFont
                from moviepy import ImageClip, AudioFileClip, concatenate_videoclips
                tmp = Path(tempfile.mkdtemp(prefix="studypilot_video_"))
                scenes = video_data.get("scenes", [])
                if not scenes:
                    raise ValueError("The model returned no scenes.")
                clips, srt_lines, cursor = [], [], 0.0
                font_path = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
                bold_path = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
                try:
                    title_font = ImageFont.truetype(bold_path, 52)
                    body_font = ImageFont.truetype(font_path, 31)
                    small_font = ImageFont.truetype(font_path, 22)
                except Exception:
                    title_font, body_font, small_font = ImageFont.load_default(), ImageFont.load_default(), ImageFont.load_default()
                for i, scene in enumerate(scenes):
                    narration = str(scene.get("narration", "")).strip()
                    if not narration:
                        continue
                    audio_path = tmp / f"scene_{i}.mp3"
                    gTTS(text=narration, lang=voice_lang, slow=False).save(str(audio_path))
                    audio = AudioFileClip(str(audio_path))
                    points = scene.get("on_screen_points", [])
                    img = Image.new("RGB", (1280, 720), (15, 23, 42))
                    draw = ImageDraw.Draw(img)
                    draw.rounded_rectangle((55, 45, 1225, 675), radius=28, fill=(25, 42, 70), outline=(65, 100, 145), width=3)
                    draw.text((95, 85), video_data.get("title", "StudyPilot AI"), font=small_font, fill=(140, 200, 255))
                    heading = str(scene.get("heading", f"Lesson {i+1}"))
                    draw.multiline_text((95, 150), textwrap.fill(heading, 38), font=title_font, fill="white", spacing=8)
                    y = 285
                    for point in points[:4]:
                        wrapped = textwrap.wrap("• " + str(point), width=62)
                        draw.multiline_text((110, y), "\n".join(wrapped), font=body_font, fill=(225, 235, 248), spacing=9)
                        y += max(65, 45 * len(wrapped) + 15)
                    draw.text((95, 625), "StudyPilot AI  •  Source-based lesson", font=small_font, fill=(150, 170, 195))
                    frame_path = tmp / f"frame_{i}.png"
                    img.save(frame_path)
                    clip = ImageClip(str(frame_path)).with_duration(audio.duration).with_audio(audio)
                    clips.append(clip)
                    start, end = cursor, cursor + audio.duration
                    def stamp(sec):
                        h = int(sec // 3600); m = int((sec % 3600) // 60); s = sec % 60
                        return f"{h:02}:{m:02}:{s:06.3f}".replace(".", ",")
                    subtitle = textwrap.fill(narration, 88)
                    srt_lines.append(f"{i+1}\n{stamp(start)} --> {stamp(end)}\n{subtitle}\n")
                    cursor = end
                if not clips:
                    raise ValueError("No narration scenes could be created.")
                final_clip = concatenate_videoclips(clips, method="compose")
                mp4_path = tmp / "study_overview.mp4"
                final_clip.write_videofile(str(mp4_path), fps=24, codec="libx264",
                    audio_codec="aac", logger=None, preset="ultrafast")
                final_clip.close()
                for c in clips:
                    c.close()
                srt_path = tmp / "subtitles.srt"
                srt_path.write_text("\n".join(srt_lines), encoding="utf-8")
                st.session_state.video_path = str(mp4_path)
                st.session_state.video_srt = str(srt_path)
                st.success(f"Video created: {cursor/60:.1f} minutes (requested: {duration} minutes). Actual duration depends on the generated narration.")
            except Exception as exc:
                st.error("Video generation failed: " + str(exc))
                st.caption("Check that FFmpeg is available and that the narration service can access the internet.")
    if st.session_state.get("video_path") and Path(st.session_state.video_path).exists():
        video_bytes = Path(st.session_state.video_path).read_bytes()
        st.video(video_bytes)
        st.download_button("Download MP4 video", video_bytes, "study_overview.mp4", "video/mp4")
        if st.session_state.get("video_srt") and Path(st.session_state.video_srt).exists():
            st.download_button("Download subtitles (.srt)",
                Path(st.session_state.video_srt).read_bytes(), "subtitles.srt", "text/plain")


# ----------------------------- Question Answering ------------------------
with tabs[5]:
    st.subheader("Ask questions across all your sources")
    question = st.text_area("Ask a question", height=110,
        placeholder="Explain the difference between a primary key and a foreign key using my uploaded notes.")
    if st.button("Ask StudyPilot", type="primary", key="ask"):
        if require_sources() and client and question.strip():
            with st.spinner("Searching your sources and preparing an answer…"):
                try:
                    hits = retrieve(client, st.session_state.index, question,
                                    st.session_state.embed_model, TOP_K)
                    if not hits:
                        st.warning("No relevant passages were found in your indexed sources. Try rephrasing the question or adding more material.")
                        st.stop()
                    answer = generate(client, source_prompt(
                        "Answer the user's question accurately and clearly. Use headings or bullets where helpful. "
                        "Cite every important factual claim with source filename and chunk. If evidence is insufficient, "
                        "say what is missing rather than guessing.",
                        context_for(hits), f"USER QUESTION: {question}"), st.session_state.model)
                    st.session_state.last_answer = answer
                    st.session_state.last_hits = hits
                except Exception as exc:
                    st.error(f"Question answering failed: {exc}")
    if st.session_state.get("last_answer"):
        st.markdown(st.session_state.last_answer)
        st.download_button("Download answer (.md)", st.session_state.last_answer,
                           "answer.md", "text/markdown")
        with st.expander("Retrieved source passages"):
            for score, meta, chunk in st.session_state.get("last_hits", []):
                st.markdown(f"**{meta['source']} · chunk {meta['chunk']} · score {score:.3f}**")
                st.write(chunk)


# ----------------------------- PowerPoint --------------------------------
with tabs[6]:
    st.subheader("Create a PowerPoint presentation")
    ppt_topic = st.text_input("Presentation topic", key="ppt_topic")
    slide_count = st.slider("Number of slides", 4, 15, 8)
    audience = st.selectbox("Audience", ["University students", "Beginners", "Professional"])
    if st.button("Generate PowerPoint (.pptx)", key="make_ppt"):
        if require_sources() and client:
            try:
                with st.spinner("Planning slides and writing speaker notes…"):
                    hits = retrieve(client, st.session_state.index,
                                    ppt_topic or "overview of all sources",
                                    st.session_state.embed_model, 12)
                    prompt = source_prompt(
                        f"""Create exactly {slide_count} presentation slides for {audience}.
Return ONLY valid JSON array. Each slide: title (short), bullets (3-5 concise strings),
speaker_notes (a detailed paragraph a presenter can read), and citation (source/chunk).
Start with a title slide and end with a conclusion/review slide. Avoid overcrowding.""",
                        context_for(hits), f"Topic: {ppt_topic or 'Source overview'}. JSON only.")
                    raw = generate(client, prompt, st.session_state.model, 0.35)
                    slides = parse_json_response(raw)
                    if not isinstance(slides, list) or len(slides) != slide_count:
                        raise ValueError(f"Expected {slide_count} slides; received {len(slides) if isinstance(slides, list) else 'invalid data'}.")
                    for sn, slide_data in enumerate(slides, 1):
                        if not isinstance(slide_data, dict) or not str(slide_data.get("title", "")).strip():
                            raise ValueError(f"Slide {sn} is missing a title.")
                        if not isinstance(slide_data.get("bullets", []), list):
                            raise ValueError(f"Slide {sn} has invalid bullet points.")
                prs = Presentation()
                prs.slide_width = Inches(13.333)
                prs.slide_height = Inches(7.5)
                blank = prs.slide_layouts[6]
                for i, data in enumerate(slides):
                    slide = prs.slides.add_slide(blank)
                    bg = slide.background.fill
                    bg.solid()
                    bg.fore_color.rgb = RGBColor(15, 23, 42)
                    accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.18), prs.slide_height)
                    accent.fill.solid(); accent.fill.fore_color.rgb = RGBColor(56, 189, 248)
                    accent.line.fill.background()
                    title_box = slide.shapes.add_textbox(Inches(0.75), Inches(0.55), Inches(11.8), Inches(1.1))
                    tf = title_box.text_frame; tf.word_wrap = True
                    p = tf.paragraphs[0]; p.text = str(data.get("title", f"Slide {i+1}"))
                    p.font.size = Pt(30); p.font.bold = True; p.font.color.rgb = RGBColor(255,255,255)
                    body = slide.shapes.add_textbox(Inches(1.0), Inches(1.9), Inches(11.2), Inches(4.7))
                    tf = body.text_frame; tf.clear(); tf.word_wrap = True
                    for j, bullet in enumerate(data.get("bullets", [])[:6]):
                        p = tf.paragraphs[0] if j == 0 else tf.add_paragraph()
                        p.text = str(bullet); p.level = 0
                        p.font.size = Pt(21); p.font.color.rgb = RGBColor(222,232,245)
                        p.space_after = Pt(18)
                    foot = slide.shapes.add_textbox(Inches(0.8), Inches(7.05), Inches(11.8), Inches(0.25))
                    fp = foot.text_frame.paragraphs[0]
                    fp.text = f"StudyPilot AI  •  {data.get('citation', '')}  •  {i+1}/{len(slides)}"
                    fp.font.size = Pt(9); fp.font.color.rgb = RGBColor(140,160,185)
                    try:
                        notes = slide.notes_slide.notes_text_frame
                        notes.text = str(data.get("speaker_notes", "")) + "\n\nSource: " + str(data.get("citation", ""))
                    except Exception:
                        pass
                out = io.BytesIO()
                prs.save(out); out.seek(0)
                st.session_state.ppt_bytes = out.getvalue()
                st.session_state.ppt_slides = slides
                st.success(f"Presentation created with {len(slides)} slides.")
            except Exception as exc:
                st.error(f"PowerPoint generation failed: {exc}")
    if st.session_state.get("ppt_bytes"):
        st.download_button("⬇️ Download PowerPoint", st.session_state.ppt_bytes,
                           "study_presentation.pptx",
                           "application/vnd.openxmlformats-officedocument.presentationml.presentation")
        with st.expander("Preview slide outline"):
            for i, slide in enumerate(st.session_state.ppt_slides, 1):
                st.markdown(f"**{i}. {slide.get('title','')}**")
                for bullet in slide.get("bullets", []):
                    st.write("• " + str(bullet))
                st.caption("Speaker notes: " + str(slide.get("speaker_notes", ""))[:500])


st.divider()
st.caption("StudyPilot AI · Answers are generated by AI and should be checked against your original course material.")
