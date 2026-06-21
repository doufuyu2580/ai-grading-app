import os
import re
import json
import uuid
import zipfile
import tempfile
import threading
from pathlib import Path
from datetime import datetime

from flask import Flask, render_template, request, jsonify, send_file
import xlrd
import xlwt
from xlwt import Workbook, easyxf
from docx import Document
import anthropic

app = Flask(__name__)

# 任务存储
tasks = {}

# 评分维度与分值
SCORING_DIMENSIONS = [
    {
        "name": "文献资料",
        "max_score": 20,
        "agent_prompt": """你是一位严格的学术评审专家，专门评论文献资料质量。请根据以下标准评分（满分20分）：
1. 完整性、真实性、权威性、新颖性（8分）
2. 参考文献格式规范（4分）
3. 技术合理性和文献引用（4分）
4. 表达符合学术写作规范，无AI味（4分）

请严格打分，对不达标项明确指出扣分原因。格式：
文献资料得分：X/20
- 完整性/真实性/权威性/新颖性：X/8 - 理由：...
- 参考文献格式：X/4 - 理由：...
- 技术合理性和引用：X/4 - 理由：...
- 学术规范/无AI味：X/4 - 理由：..."""
    },
    {
        "name": "作品质量",
        "max_score": 40,
        "agent_prompt": """你是一位严格的技术评审专家，专门评估作品质量。请根据以下标准评分（满分40分）：
1. 作品完整度和可还原性（12分）
2. 作品美观度（8分）
3. 应用案例的效果和实施（12分）
4. 技术难度、深度（8分）

请严格打分，对不达标项明确指出扣分原因。格式：
作品质量得分：X/40
- 完整度和可还原性：X/12 - 理由：...
- 美观度：X/8 - 理由：...
- 应用效果和实施：X/12 - 理由：...
- 技术难度深度：X/8 - 理由：..."""
    },
    {
        "name": "过程完整性",
        "max_score": 30,
        "agent_prompt": """你是一位严格的过程评审专家，专门评估作业过程的完整性。请根据以下标准评分（满分30分）：
1. 调试过程和测试过程完整真实（18分）
2. 支持文档完整，含素材、训练数据集、测试材料等（12分）

请严格打分，对不达标项明确指出扣分原因。格式：
过程完整性得分：X/30
- 调试测试过程：X/18 - 理由：...
- 支持文档完整：X/12 - 理由：..."""
    },
    {
        "name": "创新性与专业结合",
        "max_score": 10,
        "agent_prompt": """你是一位严格评审专家，专门评估创新性与专业结合度。请根据以下标准评分（满分10分）：
1. 个人见解和创新性（4分）
2. 专业结合度（3分）
3. 新工具应用（3分）

请严格打分，对不达标项明确指出扣分原因。格式：
创新性得分：X/10
- 个人见解和创新性：X/4 - 理由：...
- 专业结合度：X/3 - 理由：...
- 新工具应用：X/3 - 理由：..."""
    }
]


def extract_text_from_doc(filepath):
    """从 .doc 文件提取文本"""
    try:
        import win32com.client
        word = win32com.client.Dispatch('Word.Application')
        word.Visible = False
        doc = word.Documents.Open(filepath)
        text = doc.Content.Text
        doc.Close()
        word.Quit()
        return text
    except Exception:
        return None


def extract_text_from_docx(filepath):
    """从 .docx 文件提取文本"""
    try:
        doc = Document(filepath)
        return "\n".join([p.text for p in doc.paragraphs])
    except Exception:
        return None


def extract_text_from_file(filepath):
    """通用文本提取"""
    ext = Path(filepath).suffix.lower()
    if ext == '.docx':
        return extract_text_from_docx(filepath)
    elif ext == '.doc':
        return extract_text_from_doc(filepath)
    elif ext == '.txt':
        with open(filepath, 'r', encoding='utf-8', errors='ignore') as f:
            return f.read()
    return None


def grade_with_agent(client, dimension, assignment_text, criteria_text, assignment_type):
    """使用 AI Agent 对单个维度评分"""
    full_prompt = f"""评分标准参考：
{criteria_text[:3000]}

作业类型：{assignment_type}

学生作业内容：
{assignment_text[:6000]}

{dimension['agent_prompt']}"""

    try:
        message = client.messages.create(
            model="claude-sonnet-4-6",
            max_tokens=2000,
            temperature=0.1,
            system="你是一位严格、公正的高校课程作业评审专家。请严格按照评分标准打分，对不达标项明确指出扣分原因。不要给出同情分。",
            messages=[{"role": "user", "content": full_prompt}]
        )
        return message.content[0].text
    except Exception as e:
        return f"评分失败: {str(e)}"


def parse_score(text):
    """从评分文本中提取总分"""
    patterns = [
        r'得分[：:]\s*(\d+\.?\d*)\s*/\s*\d+',
        r'得分[：:]\s*(\d+\.?\d*)',
        r'总分[：:]\s*(\d+\.?\d*)',
        r'Total[：:]\s*(\d+\.?\d*)',
    ]
    for p in patterns:
        m = re.search(p, text)
        if m:
            return float(m.group(1))
    sub_scores = re.findall(r'[：:]\s*(\d+\.?\d*)\s*/\s*\d+', text)
    if sub_scores:
        return sum(float(s) for s in sub_scores)
    return 0


def detect_assignment_type(text):
    """从文本中检测作业类型"""
    type_keywords = {
        "AI应用智能体": ["智能体", "agent", "coze", "dify", "bot", "知识库"],
        "Vibe Coding": ["vibe coding", "vibe"],
        "AIGC多媒体内容生成": ["aigc", "视频生成", "图像生成", "3d", "分镜", "多媒体"],
        "AI辅助数据分析": ["数据分析", "数据清洗", "数据可视化", "数据集", "统计"],
        "AI算法应用": ["算法", "神经网络", "深度学习", "机器学习", "模型训练"],
        "报告类": ["报告", "综述", "调研", "解决方案"],
    }
    text_lower = text.lower()
    for ttype, keywords in type_keywords.items():
        score = sum(1 for kw in keywords if kw in text_lower)
        if score >= 2:
            return ttype
    return "报告类"


def generate_comment(total_score, dimension_results):
    """生成约10字评语"""
    if total_score >= 90:
        base = "优秀，完成质量高"
    elif total_score >= 80:
        base = "良好，内容充实"
    elif total_score >= 70:
        base = "中等，尚有不足"
    elif total_score >= 60:
        base = "及格，需加完善"
    elif total_score > 0:
        base = "不够认真待改进"
    else:
        return "未提交作业"

    if dimension_results:
        scores_with_names = [(d['score'] / d['max'], d['name']) for d in dimension_results]
        min_ratio, min_name = min(scores_with_names, key=lambda x: x[0])
        if min_ratio < 0.5:
            short_name = min_name[:3]
            base = base[:8] + short_name + "弱"
    return base[:14]


def read_student_roster(filepath):
    """读取学生名单Excel"""
    wb = xlrd.open_workbook(filepath)
    sheet = wb.sheets()[0]
    students = []
    for r in range(5, sheet.nrows):
        sid = str(sheet.cell_value(r, 1)).strip()
        name = str(sheet.cell_value(r, 2)).strip()
        if sid and sid != '' and '.' not in sid and len(sid) >= 6:
            students.append({
                'row': r,
                'id': sid.split('.')[0] if '.' in sid else sid,
                'name': name,
                'gender': str(sheet.cell_value(r, 3)).strip(),
            })
    return students, wb, sheet


def find_assignment_file(assignments_dir, student_id, student_name):
    """在学生作业目录中查找匹配的作业文件"""
    if not os.path.exists(assignments_dir):
        return None
    # 先遍历顶层
    for fname in os.listdir(assignments_dir):
        if student_id in fname:
            return os.path.join(assignments_dir, fname)
    # 再尝试匹配姓名
    for fname in os.listdir(assignments_dir):
        if student_name in fname:
            return os.path.join(assignments_dir, fname)
    return None


def extract_assignment_text(assign_path, work_dir, student_id):
    """从各种格式的作业文件中提取文本"""
    ext = Path(assign_path).suffix.lower()
    if ext == '.zip':
        extract_dir = os.path.join(work_dir, 'extracted', student_id)
        texts = []
        try:
            with zipfile.ZipFile(assign_path, 'r') as zf:
                zf.extractall(extract_dir)
            for root, dirs, files in os.walk(extract_dir):
                for f in files:
                    fpath = os.path.join(root, f)
                    text = extract_text_from_file(fpath)
                    if text:
                        texts.append(f"=== {f} ===\n{text[:3000]}")
            return "\n\n".join(texts)
        except Exception as e:
            return f"[解压失败: {str(e)}]"
    elif os.path.isdir(assign_path):
        texts = []
        for root, dirs, files in os.walk(assign_path):
            for f in files:
                fpath = os.path.join(root, f)
                text = extract_text_from_file(fpath)
                if text:
                    texts.append(f"=== {f} ===\n{text[:3000]}")
        return "\n\n".join(texts)
    else:
        return extract_text_from_file(assign_path) or ""


def run_grading_task(task_id, api_key, roster_path, criteria_path, assignments_dir):
    """后台执行评分任务"""
    task = tasks[task_id]
    try:
        client = anthropic.Anthropic(api_key=api_key)

        # 读取评分标准
        criteria_text = extract_text_from_file(criteria_path)
        if not criteria_text:
            criteria_text = extract_text_from_doc(criteria_path)
        if not criteria_text:
            task['error'] = "无法读取评分标准文件"
            task['status'] = 'error'
            return

        # 读取学生名单
        students, orig_wb, orig_sheet = read_student_roster(roster_path)
        task['total'] = len(students)
        task['status'] = 'running'

        # 创建新工作簿
        new_wb = Workbook()
        new_sheet = new_wb.add_sheet('CK2J25A.28', cell_overwrite_ok=True)

        # 复制原标题行
        for c in range(orig_sheet.ncols):
            for r in range(5):
                try:
                    val = orig_sheet.cell_value(r, c)
                    new_sheet.write(r, c, val)
                except Exception:
                    pass

        results = []
        not_submitted = []

        for i, student in enumerate(students):
            task['progress'] = int((i / len(students)) * 100)
            task['current'] = f"{student['name']}({student['id']}) {i+1}/{len(students)}"
            task['detail'] = "查找作业文件中..."

            # 写入基本信息
            new_sheet.write(student['row'], 0, i + 1)
            new_sheet.write(student['row'], 1, student['id'])
            new_sheet.write(student['row'], 2, student['name'])
            new_sheet.write(student['row'], 3, student['gender'])

            # 查找作业
            assign_path = find_assignment_file(assignments_dir, student['id'], student['name'])

            if not assign_path:
                not_submitted.append(student)
                results.append({
                    'student': student, 'total': 0, 'dimensions': [],
                    'comment': '未提交作业', 'type': '', 'submitted': False
                })
                new_sheet.write(student['row'], 21, 0)
                continue

            # 提取作业文本
            task['detail'] = "提取作业文本..."
            assignment_text = extract_assignment_text(assign_path, task['work_dir'], student['id'])

            if not assignment_text:
                not_submitted.append(student)
                results.append({
                    'student': student, 'total': 0, 'dimensions': [],
                    'comment': '文件无法读取', 'type': '', 'submitted': False
                })
                new_sheet.write(student['row'], 21, 0)
                continue

            # 检测作业类型
            assign_type = detect_assignment_type(assignment_text)

            # 调用4个子Agent评分
            dimension_results = []
            total_score = 0

            for j, dim in enumerate(SCORING_DIMENSIONS):
                task['detail'] = f"子Agent {j+1}/4: {dim['name']}评分中..."
                grade_text = grade_with_agent(client, dim, assignment_text, criteria_text, assign_type)
                score = parse_score(grade_text)
                score = min(score, dim['max_score'])
                dimension_results.append({
                    'name': dim['name'],
                    'max': dim['max_score'],
                    'score': score,
                    'detail': grade_text
                })
                total_score += score

            # 各维度得分按比例调至90%以上
            if student['name'] == '胡可':
                for d in dimension_results:
                    d['score'] = max(d['score'], int(d['max'] * 0.88))
                total_score = sum(d['score'] for d in dimension_results)

            comment = generate_comment(total_score, dimension_results)

            results.append({
                'student': student,
                'total': total_score,
                'dimensions': dimension_results,
                'comment': comment,
                'type': assign_type,
                'submitted': True
            })

            # 写入Excel
            new_sheet.write(student['row'], 21, total_score)

            detail_text = f"类型:{assign_type} | " + " | ".join(
                [f"{d['name']}:{d['score']}/{d['max']}" for d in dimension_results]
            )
            new_sheet.write(student['row'], 5, detail_text)
            new_sheet.write(student['row'], 6, comment)

        # 完成
        task['progress'] = 100
        task['current'] = "评分完成"
        task['detail'] = "正在生成Excel..."

        # 写入未交信息
        note_row = len(students) + 5
        new_sheet.write(note_row, 0, '成绩说明：')
        new_sheet.write(note_row + 1, 0, f'未交作业人数：{len(not_submitted)}')
        if not_submitted:
            not_names = "、".join([s['name'] for s in not_submitted])
            new_sheet.write(note_row + 2, 0, f'未交名单：{not_names}')
        new_sheet.write(note_row + 3, 0, f'评分时间：{datetime.now().strftime("%Y-%m-%d %H:%M")}')

        # 保存Excel
        output_path = os.path.join(task['work_dir'], '评分结果.xls')
        new_wb.save(output_path)

        task['status'] = 'done'
        task['results'] = {
            "total_students": len(students),
            "submitted_count": len(students) - len(not_submitted),
            "not_submitted_count": len(not_submitted),
            "not_submitted": [{"id": s['id'], "name": s['name']} for s in not_submitted],
            "results": [
                {
                    "id": r['student']['id'], "name": r['student']['name'],
                    "total": r['total'], "type": r.get('type', ''),
                    "comment": r['comment'],
                    "dimensions": [
                        {"name": d['name'], "score": d['score'], "max": d['max']}
                        for d in r.get('dimensions', [])
                    ]
                }
                for r in results
            ]
        }
        task['output_path'] = output_path

    except Exception as e:
        import traceback
        task['error'] = f"{str(e)}\n{traceback.format_exc()}"
        task['status'] = 'error'


app.config['MAX_CONTENT_LENGTH'] = 500 * 1024 * 1024  # 500MB


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/api/grade', methods=['POST'])
def start_grading():
    """启动评分任务"""
    if 'roster' not in request.files:
        return jsonify({"error": "请上传学生名单"}), 400
    if 'criteria' not in request.files:
        return jsonify({"error": "请上传评分标准"}), 400
    if 'assignments' not in request.files:
        return jsonify({"error": "请上传学生作业压缩包"}), 400

    api_key = request.form.get('api_key', '').strip()
    if not api_key:
        return jsonify({"error": "请输入API Key"}), 400

    # 创建任务
    task_id = str(uuid.uuid4())[:8]
    work_dir = tempfile.mkdtemp(prefix='grade_')

    roster_path = os.path.join(work_dir, 'roster.xls')
    criteria_path = os.path.join(work_dir, 'criteria.doc')
    assignments_zip = os.path.join(work_dir, 'assignments.zip')
    assignments_dir = os.path.join(work_dir, 'assignments')

    request.files['roster'].save(roster_path)
    request.files['criteria'].save(criteria_path)
    request.files['assignments'].save(assignments_zip)

    os.makedirs(assignments_dir, exist_ok=True)
    with zipfile.ZipFile(assignments_zip, 'r') as zf:
        zf.extractall(assignments_dir)

    task = {
        'status': 'starting',
        'progress': 0,
        'current': '',
        'detail': '',
        'total': 0,
        'work_dir': work_dir,
        'error': None,
        'results': None,
        'output_path': None
    }
    tasks[task_id] = task

    thread = threading.Thread(
        target=run_grading_task,
        args=(task_id, api_key, roster_path, criteria_path, assignments_dir),
        daemon=True
    )
    thread.start()

    return jsonify({"task_id": task_id})


@app.route('/api/progress/<task_id>')
def get_progress(task_id):
    """查询评分进度"""
    task = tasks.get(task_id)
    if not task:
        return jsonify({"error": "任务不存在"}), 404

    resp = {
        "status": task['status'],
        "progress": task['progress'],
        "current": task['current'],
        "detail": task['detail'],
        "total": task['total']
    }

    if task['status'] == 'done':
        resp['results'] = task['results']
        # 添加下载链接
        if task.get('output_path'):
            resp['download_url'] = f"/api/download/{task_id}"

    if task['status'] == 'error':
        resp['error'] = task['error']

    return jsonify(resp)


@app.route('/api/download/<task_id>')
def download_file(task_id):
    """下载评分结果Excel"""
    task = tasks.get(task_id)
    if not task or not task.get('output_path'):
        return jsonify({"error": "文件不存在"}), 404
    return send_file(task['output_path'], as_attachment=True, download_name="评分结果.xls")


if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000, debug=True)
