from flask import Flask, request, render_template_string, jsonify
import os
import requests
import json

try:
    import PyPDF2
except ImportError:
    PyPDF2 = None

try:
    import docx
except ImportError:
    docx = None

app = Flask(__name__)

OPENROUTER_API_KEY = os.environ.get('OPENROUTER_API_KEY')
OPENROUTER_API_URL = 'https://openrouter.ai/api/v1/chat/completions'
OPENROUTER_MODEL = '~openai/gpt-latest'
TECH_KEYWORDS = [
    'Python', 'Java', 'JavaScript', 'TypeScript', 'React', 'Angular', 'Vue', 'Django', 'Flask',
    'FastAPI', 'Node.js', 'Express', 'Spring', 'SQL', 'PostgreSQL', 'MySQL', 'MongoDB', 'AWS',
    'Azure', 'GCP', 'Docker', 'Kubernetes', 'CI/CD', 'Terraform', 'GraphQL', 'REST', 'API',
    'HTML', 'CSS', 'Sass', 'Bootstrap', 'Tailwind', 'Linux', 'Unix', 'Git', 'GitHub', 'Jenkins',
    'Ansible', 'Puppet', 'Scala', 'Go', 'C#', '.NET', 'Rust', 'C++', 'Machine Learning',
    'TensorFlow', 'PyTorch', 'Keras', 'Pandas', 'NumPy', 'Spark', 'Hadoop', 'Data Engineering',
    'Agile', 'Scrum', 'JIRA', 'Figma', 'UI/UX', 'Cybersecurity'
]

HTML_TEMPLATE = """<!doctype html>
<html lang="en">
  <head>
    <meta charset="utf-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1" />
    <title>Resume ATS Scorer</title>
    <style>
      body { font-family: Arial, sans-serif; margin: 0; padding: 0; background: #f4f6f8; color: #202124; }
      .container { max-width: 840px; margin: 36px auto; padding: 24px; background: white; border-radius: 14px; box-shadow: 0 12px 28px rgba(15, 23, 42, 0.08); }
      h1 { margin-top: 0; }
      .status { display: inline-flex; align-items: center; gap: 10px; margin-bottom: 18px; }
      .indicator { width: 16px; height: 16px; border-radius: 50%; background: #d32f2f; display: inline-block; }
      .indicator.connected { background: #2e7d32; }
      .button { background: #1a73e8; color: white; border: none; border-radius: 8px; padding: 12px 18px; cursor: pointer; font-size: 15px; }
      .button:hover { opacity: 0.95; }
      .card { margin-top: 22px; padding: 20px; border: 1px solid #e8eaed; border-radius: 12px; background: #fafafa; }
      pre { white-space: pre-wrap; word-wrap: break-word; background: #f1f3f4; padding: 16px; border-radius: 10px; }
      .tech-list { display: flex; flex-wrap: wrap; gap: 8px; margin-top: 8px; }
      .tech-item { background: #e8f0fe; color: #1967d2; padding: 6px 10px; border-radius: 999px; font-size: 14px; }
      label { display: block; margin-bottom: 10px; font-weight: 600; }
      input[type=file] { margin-bottom: 16px; }
      .notes { margin-top: 12px; color: #555; font-size: 14px; }
    </style>
  </head>
  <body>
    <div class="container">
      <h1>Resume ATS Score & Tech Stack Analyzer</h1>
      <div class="status">
        <span id="indicator" class="indicator"></span>
        <span id="status-text">Checking AI connection...</span>
      </div>
      <form id="upload-form" enctype="multipart/form-data">
        <label for="resume-file">Upload your resume (.pdf, .txt, .docx)</label>
        <input id="resume-file" name="resume" type="file" accept=".pdf,.txt,.docx" required />
        <button type="submit" class="button">Analyze Resume</button>
      </form>
      <div class="notes">
        AI status indicator is green when the model connection succeeds, red when it fails.
      </div>
      <div id="results" class="card" style="display:none;"></div>
    </div>
    <script>
      const indicator = document.getElementById('indicator');
      const statusText = document.getElementById('status-text');
      const results = document.getElementById('results');
      const form = document.getElementById('upload-form');

      async function checkConnection() {
        try {
          const response = await fetch('/check_connection');
          const data = await response.json();
          if (data.connected) {
            indicator.classList.add('connected');
            statusText.textContent = 'AI model connected';
          } else {
            indicator.classList.remove('connected');
            statusText.textContent = 'AI model not connected';
          }
        } catch (error) {
          indicator.classList.remove('connected');
          statusText.textContent = 'AI model not connected';
        }
      }

      form.addEventListener('submit', async (event) => {
        event.preventDefault();
        results.style.display = 'none';
        const fileInput = document.getElementById('resume-file');
        if (!fileInput.files.length) return;

        const formData = new FormData();
        formData.append('resume', fileInput.files[0]);

        const response = await fetch('/analyze', {
          method: 'POST',
          body: formData,
        });

        const data = await response.json();
        results.style.display = 'block';
        results.innerHTML = '';

        if (!response.ok) {
          results.innerHTML = `<strong>Error:</strong> ${data.error || 'Unable to analyze resume.'}`;
          return;
        }

        results.innerHTML = `
          <h2>Results</h2>
          <p><strong>ATS Score:</strong> ${data.ats_score}</p>
          <p><strong>Important Tech Stack:</strong></p>
          <div class="tech-list">${data.important_tech_stack.map(item => `<span class="tech-item">${item}</span>`).join('')}</div>
          <p><strong>Summary:</strong></p>
          <pre>${data.summary || 'No summary available.'}</pre>
          <p><strong>Resume text preview:</strong></p>
          <pre>${data.resume_preview}</pre>
        `;
      });

      checkConnection();
    </script>
  </body>
</html>
"""


def extract_text_from_pdf(file_stream):
    if PyPDF2 is None:
        return ''
    reader = PyPDF2.PdfReader(file_stream)
    text = []
    for page in reader.pages:
        page_text = page.extract_text()
        if page_text:
            text.append(page_text)
    return '\n'.join(text)


def extract_text_from_docx(file_stream):
    if docx is None:
        return ''
    document = docx.Document(file_stream)
    paragraphs = [paragraph.text for paragraph in document.paragraphs if paragraph.text]
    return '\n'.join(paragraphs)


def extract_text(file_storage):
    filename = file_storage.filename.lower()
    if filename.endswith('.pdf'):
        return extract_text_from_pdf(file_storage.stream)
    if filename.endswith('.docx'):
        return extract_text_from_docx(file_storage.stream)
    if filename.endswith('.txt'):
        return file_storage.stream.read().decode('utf-8', errors='ignore')
    return ''


def parse_resume_text(text):
    normalized = text.lower()
    found = []
    for keyword in TECH_KEYWORDS:
        if keyword.lower() in normalized:
            found.append(keyword)
    found = sorted(set(found), key=lambda item: TECH_KEYWORDS.index(item))

    word_count = len(text.split())
    match_count = len(found)
    ats_score = min(100, max(10, int(match_count * 6 + min(word_count, 1200) / 15)))
    preview = ' '.join(text.split()[:220])

    return {
        'important_tech_stack': found,
        'ats_score': ats_score,
        'resume_preview': preview,
    }


def call_openrouter(prompt):
    if not OPENROUTER_API_KEY:
        raise ValueError('OpenRouter API key is missing.')

    payload = {
        'model': OPENROUTER_MODEL,
        'messages': [
            {'role': 'user', 'content': prompt}
        ],
    }
    headers = {
        'Authorization': f'Bearer {OPENROUTER_API_KEY}',
        'Content-Type': 'application/json',
    }

    response = requests.post(OPENROUTER_API_URL, headers=headers, data=json.dumps(payload), timeout=30)
    response.raise_for_status()
    return response.json()


def extract_summary_with_ai(text, ats_score, tech_stack):
    tech_list = ', '.join(tech_stack) if tech_stack else 'none'
    prompt = (
        'You are a resume analyst. Provide a concise summary of the resume content. '
        'Include the likely ATS score and the most important technology stack mentioned. '
        'Reply with a short paragraph only.\n\n'
        f'Resume text:\n{text[:1800]}\n\n'
        f'Calculated ATS score: {ats_score}\n'
        f'Important tech stack: {tech_list}'
    )
    response = call_openrouter(prompt)
    if 'choices' in response and response['choices']:
        return response['choices'][0].get('message', {}).get('content', '').strip()
    return ''


@app.route('/')
def index():
    return render_template_string(HTML_TEMPLATE)


@app.route('/check_connection')
def check_connection():
    try:
        response = call_openrouter('Reply only with OK if you can connect successfully to the OpenRouter API.')
        if 'choices' in response and response['choices']:
            text = response['choices'][0].get('message', {}).get('content', '')
            return jsonify({'connected': 'ok' in text.lower()})
    except Exception:
        pass
    return jsonify({'connected': False})


@app.route('/analyze', methods=['POST'])
def analyze():
    uploaded = request.files.get('resume')
    if uploaded is None:
        return jsonify({'error': 'No resume file provided.'}), 400

    text = extract_text(uploaded)
    if not text.strip():
        return jsonify({'error': 'Unable to extract text from the resume.'}), 400

    parsed = parse_resume_text(text)
    try:
        summary = extract_summary_with_ai(text, parsed['ats_score'], parsed['important_tech_stack'])
    except Exception:
        summary = 'AI model summary unavailable; only local ATS score and tech stack analysis is shown.'

    return jsonify({
        'ats_score': parsed['ats_score'],
        'important_tech_stack': parsed['important_tech_stack'],
        'summary': summary,
        'resume_preview': parsed['resume_preview'],
    })


if __name__ == '__main__':
    app.run(debug=True, port=5000)
