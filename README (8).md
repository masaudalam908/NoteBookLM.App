# StudyPilot AI — NotebookLM-style Study Assistant

A Streamlit application built with Python and the Gemini API. It turns uploaded learning materials and public web/YouTube sources into explanations, study guides, quizzes, source-grounded answers, narrated MP4 lesson videos, and PowerPoint presentations.

## Features

- **Multiple knowledge sources:** PDF, DOCX, TXT, Markdown, CSV, public website URLs, and YouTube URLs with accessible captions.
- **PDF / source explanations:** topic-wise explanations with definitions, examples, summaries, and exam-focused points.
- **Study guides:** notes, definitions, key points, examples, short/long questions, and revision summaries.
- **MCQs & quizzes:** source-grounded multiple-choice questions, interactive answer selection, automatic scoring, and explanations.
- **Video overviews:** generates a lesson script, slide-style visuals, AI text-to-speech narration, and an SRT subtitle file; exports an MP4.
- **Question answering:** retrieval-augmented generation (RAG), source excerpts, and filename/chunk citations.
- **PowerPoint:** downloadable PPTX with slide content and speaker notes, plus an outline preview.

## Important implementation notes

1. The default generation model is `gemini-3.8-flash`; change it in the sidebar or set `GEMINI_MODEL`. Model availability and names can vary by Google AI Studio project and account. If your project does not have access, choose a currently enabled Gemini Flash model in AI Studio.
2. The default embedding model is `gemini-embedding-2`; change it in the sidebar or set `GEMINI_EMBED_MODEL` if your project exposes a different embedding model. The app uses Gemini embeddings for semantic retrieval. If embedding calls fail, it automatically falls back to local TF-IDF retrieval so the rest of the RAG workflow can still be tested.
3. Video overviews are narrated educational slide videos, not generated live-action or cinematic footage. gTTS requires internet access. MoviePy requires FFmpeg; Google Colab usually includes FFmpeg. On a fresh Linux machine install it with `apt-get install ffmpeg`.
4. Website extraction works best on public, text-based pages. YouTube transcript retrieval requires captions that are accessible to the transcript library. Private, age-restricted, blocked, or captionless videos may fail.
5. Scanned PDFs do not contain selectable text; OCR them first (for example, export searchable PDF using an OCR tool) before uploading.
6. The app creates citations from retrieved source names and chunk numbers. It does not guarantee page-precise citations for DOCX, websites, or transcripts. PDF page labels are retained in extracted text where available.
7. Python-pptx supports adding speaker notes in supported versions; if notes are unavailable in a particular environment, the deck still contains all slide content.

## 1. Get a Gemini API key

1. Open [Google AI Studio](https://aistudio.google.com/app/apikey).
2. Create an API key for a project with Gemini API access.
3. Never paste the key into source code or commit it to GitHub.

## 2. Run in Google Colab

Upload `app.py` and `requirements.txt` to a Colab notebook, then run:

```python
!pip -q install -r requirements.txt
!streamlit run app.py &>/content/streamlit.log &
```

To expose Streamlit from Colab, use a tunnel such as localtunnel or cloudflared. Example with localtunnel:

```python
!npm -q install -g localtunnel
!lt --port 8501
```

Open the public URL printed by localtunnel. Do not share the URL publicly if your app contains private study documents.

Alternatively, for local testing:

```bash
pip install -r requirements.txt
streamlit run app.py
```

## 3. Configure secrets

### Streamlit Community Cloud (recommended)

In your app's **Settings → Secrets**, add:

```toml
GEMINI_API_KEY = "paste-your-key-here"
GEMINI_MODEL = "gemini-3.8-flash"
GEMINI_EMBED_MODEL = "gemini-embedding-2"
```

The app also provides a password field in the sidebar. A key entered there is held in the current Streamlit session only. Do not put keys in `app.py`, notebooks, Git commits, or screenshots.

### Environment variables

```bash
export GEMINI_API_KEY="your-key"
export GEMINI_MODEL="gemini-3.8-flash"
export GEMINI_EMBED_MODEL="gemini-embedding-2"
streamlit run app.py
```

## 4. Deploy to Streamlit Community Cloud

1. Create a GitHub repository.
2. Upload exactly these project files: `app.py`, `requirements.txt`, and `README.md`.
3. In [Streamlit Community Cloud](https://share.streamlit.io/), create an app and select the repository and `app.py`.
4. Add the Gemini key as a Streamlit secret (see above).
5. Deploy. For MP4 generation, verify FFmpeg availability in the deployment environment; if it is absent, install it through the platform's supported system-package mechanism or run video generation in Colab.

## 5. How to use

1. Enter the Gemini API key in the sidebar (or configure Streamlit Secrets).
2. Open **Sources**, upload one or more supported files and/or paste URLs.
3. Click **Add sources and build knowledge index**.
4. Use the other tabs to generate explanations, guides, quizzes, videos, answers, or presentations.
5. Preview results and download the generated Markdown, MP4, SRT, or PPTX files.

## Troubleshooting

- **401 / 403 / model not found:** check that the key is valid, Gemini API is enabled for its project, and the selected model is available to that project. Try a model currently listed in Google AI Studio.
- **Quota / rate limit:** reduce the number and size of documents, wait for quota reset, or review the project's usage and billing limits. Embeddings are requested per chunk; large collections can consume quota.
- **Embedding failure:** the app automatically uses TF-IDF for local retrieval. Select a valid embedding model to restore Gemini semantic embeddings.
- **YouTube transcript unavailable:** use a video with public captions or upload a transcript text file.
- **PDF appears empty:** it may be scanned; OCR it and upload the searchable result.
- **MP4 export fails:** ensure FFmpeg is installed and that outbound access to the text-to-speech service is allowed.
- **Memory on Streamlit Cloud:** uploaded documents and indexes live in the app process memory and may be lost on restart/redeploy. This version does not provide persistent user accounts or a database-backed workspace.

## Security, privacy, and cost

- Do not upload sensitive, confidential, or regulated documents unless you have verified that your organization's policies permit it.
- Source text is sent to the Gemini API for generation and embedding. Review Google's applicable API data-use terms and your organization's requirements.
- The API key is not saved to disk by this application, but Streamlit hosting and session behavior should still be considered when deploying.
- Gemini API calls, embeddings, and text-to-speech may be subject to quotas, pricing, and availability. Check current provider pricing before production use.
- This is a starter application, not a hardened multi-user production service. Add authentication, per-user storage isolation, rate limiting, upload limits, monitoring, and retention controls before exposing it broadly.

## Testing performed / limitations

The source is structured as a single-file Streamlit app and uses defensive error handling around parsing, retrieval, API calls, and generation. This delivery environment cannot authenticate to your Gemini project, verify your account's model entitlements, or validate a complete MP4 render against your deployment's FFmpeg setup. Run the setup and smoke-test steps above with your own API key before relying on generated study material.
