from flask import Flask, request, render_template_string, send_file, redirect, url_for, jsonify
from pathlib import Path
import subprocess
import sys
import shutil
import uuid
import time

APP_ROOT = Path(__file__).parent
PPTX_INPUT = APP_ROOT / 'pptx_input'
PPTX_JSON = APP_ROOT / 'pptx_json'
PPTX_TXT = APP_ROOT / 'pptx_txt'
TXT_DIR = APP_ROOT / 'TXT'
JSON_DIR = APP_ROOT / 'json'
PPTX_OUT = APP_ROOT / 'pptx'

for d in (PPTX_INPUT, PPTX_JSON, PPTX_TXT, TXT_DIR, JSON_DIR, PPTX_OUT):
	d.mkdir(exist_ok=True)

app = Flask(__name__)

PAGE = """
<!doctype html>
<html>
<head>
<meta charset="utf-8">
<title>PPTX 文本与公式编辑器</title>
<style>
:root {
  --bg: #ffffff;
  --pink: #fde2e4;
  --blue: #d7ecff;
  --accent: #a6c8ff;
  --text: #333;
}
body { margin:0; background: var(--bg); color: var(--text); font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, 'Noto Sans', 'PingFang SC', 'Hiragino Sans GB', 'Microsoft YaHei', sans-serif; }
.header { padding: 12px 16px; background: linear-gradient(90deg, var(--pink), var(--blue)); display:flex; align-items:center; justify-content: space-between; }
.header h1 { margin: 0; font-size: 18px; }
.pill { background:#fff; border:1px solid #eee; border-radius:999px; padding:6px 10px; display:inline-flex; align-items:center; gap:8px; }
.pill .x { color:#999; text-decoration:none; font-weight:700; }
.container { display:flex; height: calc(100vh - 56px); }
.left, .right { flex:1; padding:16px; box-sizing: border-box; }
.left { border-right: 1px solid #eee; background: #fff; }
.right { background: #fff; }
.card { background: #fff; border: 1px solid #eee; border-radius: 10px; padding: 14px; box-shadow: 0 2px 8px rgba(0,0,0,0.04); }
label { display:block; margin-bottom: 8px; font-weight: 600; }
input[type=file] { width:100%; padding:10px; background: var(--blue); border-radius:8px; border: 1px solid #cfe5ff; }
button { background: var(--accent); border: none; color:#113; padding: 10px 16px; border-radius: 8px; cursor: pointer; }
button:hover { filter: brightness(0.95); }
textarea { width: 100%; height: calc(100vh - 220px); resize: vertical; border-radius: 10px; border:1px solid #eee; padding:12px; background: #f9fbff; }
.actions { display:flex; gap:8px; margin-top: 10px; }
.notice { margin-top: 8px; font-size: 12px; color: #666; }
hr.sep { border: none; border-top: 1px solid #f0f0f0; margin: 12px 0; }
</style>
</head>
<body>
<div class="header">
  <h1>课件 PPTX 文本与公式编辑器</h1>
  {% if stem %}
  <div class="pill">
    <span>当前文件：<strong>{{ stem }}</strong></span>
    <a class="x" title="清除当前文件" href="{{ url_for('clear') }}">×</a>
  </div>
  {% endif %}
</div>
<div class="container">
  <div class="left">
    <div class="card">
      <form method="post" action="{{ url_for('upload') }}" enctype="multipart/form-data">
        <label>上传 PPTX（左侧上传，右侧编辑 TXT）：</label>
        <input type="file" name="pptx" accept=".pptx" required>
        <div class="actions">
          <button type="submit">上传并解析</button>
        </div>
        <div class="notice">解析后会生成结构（pptx_json/）与可编辑 TXT（pptx_txt/ → TXT/）。</div>
      </form>
      <hr class="sep"/>
      <form method="post" action="{{ url_for('apply') }}" onsubmit="return applyPptx(event);">
        <input type="hidden" name="stem" value="{{ stem or '' }}" />
        <div class="actions">
          <button type="submit" {% if not stem %}disabled{% endif %}>应用到 PPTX</button>
        </div>
        <div class="notice">会从 TXT/{stem}_pptx_plan.txt 生成 json/{stem}_plan.json，并写入 pptx_input/{stem}.pptx，输出到 pptx/。</div>
        <div class="notice" id="result_link">{% if result_link %}<a href="{{ result_link }}">下载 {{ stem }}.pptx</a>{% endif %}</div>
      </form>
    </div>
  </div>
  <div class="right">
    <div class="card">
      <form method="post" action="{{ url_for('save_txt') }}" onsubmit="return saveTxt(event);">
        <label>编辑 TXT（[页-序] 段落格式）：</label>
        <textarea id="editor" name="content" placeholder="[1-1]\n标题\n\n[1-2]\n副标题 ..." onkeydown="window.__kc=(window.__kc||{});window.__kc[this.id]=true;">{{ (content or '') }}</textarea>
        <input type="hidden" name="stem" value="{{ stem or '' }}" />
        <div class="actions">
          <button type="submit">保存 TXT</button>
          {% if stem %}<a href="{{ url_for('download_txt', stem=stem) }}" class="btn"><button type="button">下载 TXT</button></a>{% endif %}
        </div>
      </form>
    </div>
  </div>
</div>
<script>
async function saveTxt(e){
	e.preventDefault();
	const stem = {{ (('"'+stem+'"') if stem else '""')|safe }};
	if(!stem) return false;
	const content = document.getElementById('editor').value;
	await fetch('{{ url_for('api_save_txt') }}?stem='+encodeURIComponent(stem), {
		method: 'POST',
		headers: {'Content-Type':'text/plain; charset=UTF-8'},
		body: content
	});
	return false;
}
async function applyPptx(e){
	e.preventDefault();
	const stem = {{ (('"'+stem+'"') if stem else '""')|safe }};
	if(!stem) return false;
	const content = document.getElementById('editor').value;
	const res = await fetch('{{ url_for('api_apply') }}?stem='+encodeURIComponent(stem), {
		method: 'POST',
		headers: {'Content-Type':'text/plain; charset=UTF-8'},
		body: content
	});
	if(res.ok){
		try{
			const data = await res.json();
			if(data && data.result_link){
				document.getElementById('result_link').innerHTML = '<a href="'+data.result_link+'">下载 '+stem+'.pptx</a>';
			}
		}catch(_){ }
	}
	return false;
}
</script>
</body>
</html>
"""


def _clear_temp():
	# 清空中间目录，防止旧文件干扰
	for d in (PPTX_JSON, PPTX_TXT):
		try:
			for p in d.iterdir():
				if p.is_file():
					p.unlink(missing_ok=True)
				elif p.is_dir():
					shutil.rmtree(p, ignore_errors=True)
		except Exception:
			pass


def _parse_pptx(pptx_path: Path):
	_clear_temp()
	# 调用解析器
	subprocess.run([sys.executable, str(APP_ROOT / 'parse_pptx_to_plan.py'), str(pptx_path)], check=False)
	# 将生成的 pptx_txt/{stem}_pptx_plan.txt 拷贝至 TXT/ 方便编辑
	stem = pptx_path.stem
	src = PPTX_TXT / f"{stem}_pptx_plan.txt"
	if src.exists():
		shutil.copy2(src, TXT_DIR / src.name)


@app.route('/', methods=['GET'])
def index():
	return render_template_string(PAGE, stem='', content='', result_link=None)


@app.route('/upload', methods=['POST'])
def upload():
	f = request.files.get('pptx')
	if not f:
		return redirect(url_for('index'))
	stem = Path(f.filename).stem or f"upload_{uuid.uuid4().hex[:8]}"
	target = PPTX_INPUT / f"{stem}.pptx"
	f.save(str(target))
	_parse_pptx(target)
	# 读取 TXT 内容回显
	txt_path = TXT_DIR / f"{stem}_pptx_plan.txt"
	content = txt_path.read_text(encoding='utf-8') if txt_path.exists() else ''
	return render_template_string(PAGE, stem=stem, content=content, result_link=None)


@app.route('/save_txt', methods=['POST'])
def save_txt():
	stem = (request.form.get('stem') or '').strip()
	# 保留用户原始内容，不做任何换行规范化或裁剪
	# 注意：某些浏览器会在空的 <textarea> 中提交一个单独的 "\r\n"；这里兼容并去除这种空白
	content = request.form.get('content')
	if content is None:
		content = ''
	if content == '\r\n' or content == '\n' or content == '\r':
		content = ''
	if not stem:
		return redirect(url_for('index'))
	# 写入主文件，并保存时间戳副本，避免重复文件覆盖
	main_txt = TXT_DIR / f"{stem}_pptx_plan.txt"
	main_txt.write_text(content, encoding='utf-8')
	try:
		ts = time.strftime('%Y%m%d_%H%M%S')
		backup = TXT_DIR / f"{stem}_{ts}_pptx_plan.txt"
		shutil.copy2(main_txt, backup)
	except Exception:
		pass
	return render_template_string(PAGE, stem=stem, content=content, result_link=None)


@app.route('/download_txt')
def download_txt():
	stem = (request.args.get('stem') or '').strip()
	txt_path = TXT_DIR / f"{stem}_pptx_plan.txt"
	if not stem or not txt_path.exists():
		return redirect(url_for('index'))
	return send_file(str(txt_path), as_attachment=True, download_name=txt_path.name)


@app.route('/download_pptx')
def download_pptx():
	stem = (request.args.get('stem') or '').strip()
	# 返回最新的时间戳版本，若不存在则退回基础文件名
	candidates = sorted(PPTX_OUT.glob(f"{stem}_*.pptx"), reverse=True)
	path = candidates[0] if candidates else (PPTX_OUT / f"{stem}.pptx")
	if not stem or not path.exists():
		return redirect(url_for('index'))
	return send_file(str(path), as_attachment=True, download_name=path.name)


@app.route('/api/save_txt', methods=['POST'])
def api_save_txt():
	stem = (request.args.get('stem') or '').strip()
	if not stem:
		return ('Missing stem', 400)
	raw = request.get_data() or b''
	main_txt = TXT_DIR / f"{stem}_pptx_plan.txt"
	# 先原样写入，再调用 make_plan_from_txt 进行 transform + 生成 plan
	with open(main_txt, 'wb') as f:
		f.write(raw)
	try:
		from make_plan_from_txt import build_plan_for_txt as _build
		_build(str(main_txt), output_dir=str(JSON_DIR))
	except Exception:
		# 回退执行脚本
		subprocess.run([sys.executable, str(APP_ROOT / 'make_plan_from_txt.py'), str(main_txt)], check=False)
	try:
		ts = time.strftime('%Y%m%d_%H%M%S')
		backup = TXT_DIR / f"{stem}_{ts}_pptx_plan.txt"
		shutil.copy2(main_txt, backup)
	except Exception:
		pass
	return ('OK', 200)


@app.route('/api/apply', methods=['POST'])
def api_apply():
	stem = (request.args.get('stem') or '').strip()
	if not stem:
		return jsonify({'ok': False, 'error': 'Missing stem'}), 400
	# 先原样保存提交内容
	raw = request.get_data() or b''
	main_txt = TXT_DIR / f"{stem}_pptx_plan.txt"
	with open(main_txt, 'wb') as f:
		f.write(raw)
	# 生成 plan
	try:
		from make_plan_from_txt import build_plan_for_txt as _build
		_build(str(main_txt), output_dir=str(JSON_DIR))
	except Exception:
		subprocess.run([sys.executable, str(APP_ROOT / 'make_plan_from_txt.py'), str(main_txt)], check=False)
	# 应用到 pptx
	plan_path = JSON_DIR / f"{stem}_plan.json"
	pptx_path = PPTX_INPUT / f"{stem}.pptx"
	result_link = None
	if plan_path.exists() and pptx_path.exists():
		subprocess.run([sys.executable, str(APP_ROOT / 'apply_plan_to_template.py'), str(plan_path), str(pptx_path), str(PPTX_OUT)], check=False)
		base_out = PPTX_OUT / f"{stem}.pptx"
		if base_out.exists():
			try:
				ts = time.strftime('%Y%m%d_%H%M%S')
				stamped = PPTX_OUT / f"{stem}_{ts}.pptx"
				shutil.copy2(base_out, stamped)
			except Exception:
				pass
		result_link = url_for('download_pptx', stem=stem)
	return jsonify({'ok': True, 'result_link': result_link})


@app.route('/apply', methods=['POST'])
def apply():
	stem = (request.form.get('stem') or '').strip()
	if not stem:
		return redirect(url_for('index'))
	# 如传入了编辑器内容，优先原样写入 TXT 主文件，避免任何换行变动
	posted_content = request.form.get('content')
	if posted_content is not None:
		# 去除某些浏览器在未更改 textarea 时提交的单独 CRLF
		if posted_content == '\r\n' or posted_content == '\n' or posted_content == '\r':
			posted_content = ''
		try:
			(TXT_DIR / f"{stem}_pptx_plan.txt").write_text(posted_content, encoding='utf-8')
		except Exception:
			pass
	# 1) 由 TXT 生成 json 计划（直接调用函数以确保输出到 json/）
	try:
		from make_plan_from_txt import build_plan_for_txt as _build
		_build(str(TXT_DIR / f"{stem}_pptx_plan.txt"), output_dir=str(JSON_DIR))
	except Exception:
		# 退回脚本方式
		subprocess.run([sys.executable, str(APP_ROOT / 'make_plan_from_txt.py'), str(TXT_DIR / f"{stem}_pptx_plan.txt")], check=False)
	# 2) 应用至 pptx_input/{stem}.pptx -> pptx/{stem}.pptx
	plan_path = JSON_DIR / f"{stem}_plan.json"
	pptx_path = PPTX_INPUT / f"{stem}.pptx"
	result_link = None
	if plan_path.exists() and pptx_path.exists():
		# 生成基础文件后复制时间戳版本，避免重复
		subprocess.run([sys.executable, str(APP_ROOT / 'apply_plan_to_template.py'), str(plan_path), str(pptx_path), str(PPTX_OUT)], check=False)
		base_out = PPTX_OUT / f"{stem}.pptx"
		if base_out.exists():
			try:
				ts = time.strftime('%Y%m%d_%H%M%S')
				stamped = PPTX_OUT / f"{stem}_{ts}.pptx"
				shutil.copy2(base_out, stamped)
				result_link = url_for('download_pptx', stem=stem)
			except Exception:
				result_link = url_for('download_pptx', stem=stem)
	# 回显最新 TXT
	if posted_content is not None:
		content = posted_content
	else:
		txt_path = TXT_DIR / f"{stem}_pptx_plan.txt"
		content = txt_path.read_text(encoding='utf-8') if txt_path.exists() else ''
	return render_template_string(PAGE, stem=stem, content=content, result_link=result_link)


@app.route('/clear')
def clear():
	# 清空当前选中文件，仅重置界面（不删除任何文件）
	return render_template_string(PAGE, stem='', content='', result_link=None)


if __name__ == '__main__':
	app.run(host='0.0.0.0', port=7860, debug=True)
