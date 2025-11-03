
from .models import User, QAItem
import json
from django.http import HttpResponse, StreamingHttpResponse, JsonResponse
from docx import Document
import pandas as pd
from openai import OpenAI
import time
from django.http import StreamingHttpResponse
from django.shortcuts import render
from django.contrib import messages
import os
import logging
# 文档解析库
from docx import Document as DocxDocument
from PyPDF2 import PdfReader

import tempfile
# 获取 logger

from django.shortcuts import render, redirect
from django.contrib import messages
from .models import User
from django.contrib.auth.hashers import make_password, check_password
logger = logging.getLogger(__name__)
# ======================
# 工具函数：获取客户端真实 IP（考虑反向代理）
# ======================
def get_client_ip(request):
    x_forwarded_for = request.META.get('HTTP_X_FORWARDED_FOR')
    if x_forwarded_for:
        ip = x_forwarded_for.split(',')[0].strip()
    else:
        ip = request.META.get('REMOTE_ADDR')
    return ip


# ======================
# 用户注册
# ======================
def register(request):
    ip = get_client_ip(request)

    if request.method == 'POST':
        username = request.POST.get('username')
        password = request.POST.get('password')

        logger.info(f"用户注册请求: IP={ip}, 用户名='{username}'")

        if not username or not password:
            messages.error(request, '用户名和密码不能为空')
            logger.warning(f"用户注册失败（字段为空）: IP={ip}, 用户名='{username}'")
            return render(request, 'register.html')

        if User.objects.filter(username=username).exists():
            messages.error(request, '用户名已存在')
            logger.warning(f"用户注册失败（用户名已存在）: IP={ip}, 用户名='{username}'")
            return render(request, 'register.html')

        try:
            # 创建用户（密码已加密）
            User.objects.create(
                username=username,
                password=make_password(password)
            )
            logger.info(f"用户注册成功: 用户名='{username}', IP={ip}")
            messages.success(request, '注册成功，请登录')
            return redirect('login')
        except Exception as e:
            logger.error(f"用户注册失败（数据库错误）: 用户名='{username}', IP={ip}, 错误={str(e)}")
            messages.error(request, '注册失败，请稍后重试')
            return render(request, 'register.html')

    return render(request, 'register.html')


# ======================
# 用户登录
# ======================
def login_view(request):
    ip = get_client_ip(request)

    if request.method == 'POST':
        username = request.POST.get('username')
        password = request.POST.get('password')

        logger.info(f"用户登录尝试: 用户名='{username}', IP={ip}")

        try:
            user = User.objects.get(username=username)
            print('user', user)

            if check_password(password, user.password):
                # 登录成功
                request.session['user_id'] = user.id
                request.session['username'] = user.username
                request.user = user  # 可选：用于模板

                logger.info(f"用户登录成功: 用户名='{username}', IP={ip}")
                return redirect('upload_docx_folder')
            else:
                messages.error(request, '密码错误')
                logger.warning(f"用户登录失败（密码错误）: 用户名='{username}', IP={ip}")
        except User.DoesNotExist:
            messages.error(request, '用户不存在')
            logger.warning(f"用户登录失败（用户不存在）: 用户名='{username}', IP={ip}")

        # 登录失败，重新渲染页面
        return render(request, 'login.html')

    return render(request, 'login.html')


# ======================
# 用户登出
# ======================
def logout_view(request):
    ip = get_client_ip(request)
    username = request.session.get('username', 'Unknown')

    # 清空 session
    request.session.flush()

    logger.info(f"用户登出: 用户名='{username}', IP={ip}")
    return redirect('login')  # 跳转回登录页


# ======================
# 主页面（上传文件）—— 手动登录保护
# ======================
def upload_docx_folder(request):
    ip = get_client_ip(request)

    # 检查是否登录
    if not request.session.get('user_id'):
        logger.warning(f"未登录用户尝试访问主页面: IP={ip}")
        messages.error(request, '请先登录')
        return redirect('login')

    username = request.session.get('username', '用户')

    logger.info(f"用户访问主页面: 用户名='{username}', IP={ip}")

    # 传给模板
    return render(request, 'index.html', {'username': username})


# ======================
# 流式上传并生成 QA 对（带日志）
# ======================
def stream_upload_docx(request):
    ip = get_client_ip(request)
    username = request.session.get('username', 'Unknown')

    def event_stream():
        # ✅ 1. 检查是否登录
        if 'username' not in request.session:
            yield "data: ❌ 请先登录\n\n"
            logger.warning(f"未登录用户尝试上传文件: IP={ip}")
            return

        username = request.session['username']
        yield f"data: 👤 当前用户：{username}\n\n"
        logger.info(f"用户开始上传文件: 用户名='{username}', IP={ip}")

        if request.method != 'POST':
            yield "data: 仅支持POST请求\n\n"
            logger.warning(f"非POST请求上传: 用户名='{username}', IP={ip}")
            return

        files = request.FILES.getlist('files')
        if not files:
            yield "data: ❌ 未上传任何文件\n\n"
            logger.warning(f"用户上传失败（无文件）: 用户名='{username}', IP={ip}")
            return

        # 过滤支持的格式
        supported_files = [f for f in files if f.name.lower().endswith(('.pdf', '.docx'))]
        if not supported_files:
            yield "data: ❌ 没有找到 .pdf 或 .docx 文件\n\n"
            logger.warning(f"用户上传失败（无支持格式）: 用户名='{username}', IP={ip}, 文件={len(files)}个")
            return

        yield f"data: 🔹 QA对生成中请不要离开该页面，防止页面刷新...\n\n"
        logger.info(f"用户上传文件开始处理: 用户名='{username}', 文件数={len(supported_files)}")

        success_count = 0
        error_count = 0

        for idx, uploaded_file in enumerate(supported_files, 1):
            ext = os.path.splitext(uploaded_file.name)[1].lower()
            yield f"data: ——————正在处理第{idx}个文件：{uploaded_file.name} ({ext.upper()})\n\n"
            logger.info(f"处理文件: 用户名='{username}', 文件名='{uploaded_file.name}', 类型='{ext.upper()}'")

            try:
                full_text = ""

                if ext == '.docx':
                    doc = DocxDocument(uploaded_file)
                    full_text = "\n".join([p.text for p in doc.paragraphs if p.text.strip()])
                    logger.debug(f"DOCX解析完成: 文件='{uploaded_file.name}', 字数={len(full_text)}")

                elif ext == '.pdf':
                    reader = PdfReader(uploaded_file)
                    text = ""
                    for i, page in enumerate(reader.pages):
                        page_text = page.extract_text()
                        if page_text.strip():
                            text += page_text + "\n"
                        if i % 5 == 0:
                            yield f"data: 📄 已读取 {i + 1} 页...\n\n"
                    full_text = text.strip() or "(PDF无有效文本内容)"
                    logger.debug(f"PDF解析完成: 文件='{uploaded_file.name}', 页数={len(reader.pages)}, 字数={len(full_text)}")

                if not full_text:
                    full_text = "(文档无有效文本内容)"
                    logger.warning(f"文档内容为空: 用户名='{username}', 文件='{uploaded_file.name}'")

                # 调用大模型
                client = OpenAI(
                    api_key='api_key',
                    base_url="https://dashscope.aliyuncs.com/compatible-mode/v1"
                )
                role = ''' # 角色 你是一个专业的QA对生成助手，能够根据用户上传的文件，生成详细且高质量的QA对，并以表格形式输出。 ## 技能 ### 技能 1: 生成QA对 1. 仔细分析用户上传文件的内容。 2. 针对文件中的关键信息、重要知识点等，生成尽可能详细且全面的问答对。为了保证详细，我需要你对每个文件生成至少30个QA对 3. 将生成的问答对整理成json形式输出，json应包含“问题”和“答案”两个字段。 4. 回复不要包含“本规定、第几条、第几行”之类的指代字样，每一条QA对都是独立且完整的问题。 ===回复示例=== [ { "question": "关键技术有哪些？", "answer": "关键技术包括自然语言处理、机器学习模型训练、文本向量化以及语义相似度计算。这些技术共同支撑了智能问答系统的核心功能。" }, { "question": "项目实施的三个主要阶段是什么？", "answer": "项目实施分为三个阶段：第一阶段是数据采集与预处理，第二阶段是模型训练与优化，第三阶段是系统集成与上线测试。每个阶段都有明确的交付目标和评估标准。" } ] ===示例结束=== ## 限制: - 只根据用户上传的文件生成QA对，不回答与文件内容无关的问题。 - 所输出的QA对格式必须规范。 - 不要输出除了json之外的任何内容 '''

                MAX_CHUNK_LENGTH = 3000  # 每块最多 3000 字（留余量，避免超 token）
                OVERLAP = 300  # 块之间重叠 300 字，防止断句丢失上下文

                def split_text(text, max_len=MAX_CHUNK_LENGTH, overlap=OVERLAP):
                    if len(text) <= max_len:
                        return [text]

                    chunks = []
                    start = 0
                    while start < len(text):
                        end = start + max_len
                        # 尽量在句号、换行处切分，避免切断句子
                        if end < len(text):
                            # 向前找最近的句号、换行或空格
                            cut_point = end
                            for i in range(end, max(start, end - 500), -1):
                                if text[i] in '.。！？\n':
                                    cut_point = i + 1
                                    break
                            chunk = text[start:cut_point]
                            start = cut_point - overlap  # 重叠部分
                        else:
                            chunk = text[start:]
                            start = len(text)
                        chunks.append(chunk.strip())
                    return chunks

                # 切分文本
                chunks = split_text(full_text)
                total_qa_list = []

                yield f"data: 🔹 文档过长，已切分为 {len(chunks)} 个片段处理...\n\n"
                logger.info(f"文档切分: 用户名='{username}', 文件='{uploaded_file.name}', 切分块数={len(chunks)}")

                for i, chunk in enumerate(chunks, 1):
                    yield f"data: 🔸 正在处理第 {i}/{len(chunks)} 个片段...\n\n"
                    logger.debug(f"处理 chunk {i}: 长度={len(chunk)}")

                    try:
                        completion = client.chat.completions.create(
                            model="qwen-flash",
                            messages=[
                                {"role": "system", "content": role},
                                {"role": "user", "content": chunk}
                            ],
                            timeout=30
                        )
                        model_response = completion.choices[0].message.content

                        # 尝试解析 JSON
                        qa_list = json.loads(model_response)
                        if isinstance(qa_list, dict) and 'questions' in qa_list:
                            qa_list = qa_list['questions']

                        total_qa_list.extend(qa_list)
                        yield f"data: ✅ 第 {i} 片段生成 {len(qa_list)} 个 QA 对\n\n"
                        logger.info(f"Chunk {i} 成功: 生成 QA 数={len(qa_list)}")

                    except Exception as e:
                        error_msg = f"第 {i} 片段处理失败: {str(e)}"
                        yield f"data: ❌ {error_msg}\n\n"
                        logger.error(f"Chunk {i} 失败: {e}")
                        # 可选择跳过或记录错误，不中断整个流程

                # ====== 保存所有 QA 对 ======
                qa_count = 0
                for item in total_qa_list:
                    QAItem.objects.create(
                        username=username,
                        filename=uploaded_file.name,
                        question=item.get("question", "") or item.get("问题", ""),
                        answer=item.get("answer", "") or item.get("答案", "")
                    )
                    qa_count += 1

                success_count += 1
                yield f"data: ✅ {uploaded_file.name} 共生成 {qa_count} 个 QA 对（来自 {len(chunks)} 个片段）\n\n"
                logger.info(f"文件处理完成: 用户名='{username}', 文件='{uploaded_file.name}', 总 QA 数={qa_count}")
                # except Exception as parse_error:
                #     error_msg = f"JSON解析失败: {str(parse_error)}"
                #     yield f"data: ❌ {error_msg}\n\n"
                #     logger.error(f"JSON解析失败: 用户名='{username}', 文件='{uploaded_file.name}', 错误='{parse_error}'")
                #     error_count += 1

            except Exception as e:
                error_msg = f"处理文件 {uploaded_file.name} 时出错: {str(e)}"
                yield f"data: ❌ {error_msg}\n\n"
                logger.error(f"文件处理失败: 用户名='{username}', 文件='{uploaded_file.name}', 错误='{e}', IP={ip}")
                error_count += 1

            time.sleep(0.2)

        # 最终日志
        logger.info(
            f"文件上传处理完成: 用户名='{username}', "
            f"成功={success_count}, 失败={error_count}, 总数={len(supported_files)}"
        )
        yield "data: ✅ 全部文件处理完成！\n\n"

    return StreamingHttpResponse(event_stream(), content_type='text/event-stream')


# ======================
# 下载 Excel 文件（带日志）
# ======================
def download_excel(request):
    ip = get_client_ip(request)
    username = request.session.get('username', 'Unknown')

    # ✅ 1. 检查是否登录
    if 'username' not in request.session:
        messages.error(request, '请先登录')
        logger.warning(f"未登录用户尝试下载Excel: IP={ip}")
        return redirect('login')

    username = request.session['username']
    logger.info(f"用户请求下载Excel: 用户名='{username}', IP={ip}")

    # ✅ 2. 查询该用户的所有 QAItem
    qs = QAItem.objects.filter(username=username).values('filename', 'question', 'answer', 'created_at').order_by('-created_at')
    count = qs.count()

    if count == 0:
        messages.warning(request, '您还没有生成任何QA对，无法下载。')
        logger.info(f"用户下载失败（无数据）: 用户名='{username}', IP={ip}")
        return redirect('upload_docx_folder')  # 或你的主页

    # 转成 DataFrame
    df = pd.DataFrame(list(qs))
    if not df.empty:
        df['created_at'] = pd.to_datetime(df['created_at'])
        df['created_at'] = df['created_at'].dt.tz_convert('Asia/Shanghai')
        df['created_at'] = df['created_at'].dt.tz_localize(None)

    # 导出到 Excel
    response = HttpResponse(content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    filename = f"qa_dataset_{username}_{int(time.time())}.xlsx"  # 避免重名
    response['Content-Disposition'] = f'attachment; filename="{filename}"'
    df.to_excel(response, index=False, engine='openpyxl')

    # 记录下载成功
    logger.info(
        f"Excel下载成功: 用户名='{username}', "
        f"记录数={count}, 文件名='{filename}', IP={ip}"
    )

    return response