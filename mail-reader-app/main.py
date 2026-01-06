from flask import Flask, request, jsonify, render_template, session
from flask_cors import CORS
from flask_session import Session
import imaplib
import email
import requests
import json
import re
import os
import sys
import traceback
from email.utils import parsedate_to_datetime
from email.header import decode_header, make_header
from datetime import datetime

# 创建 Flask 应用
app = Flask(__name__, static_folder=None, template_folder='templates')

# 配置 Flask-Session 使用文件系统（服务器端存储）
app.config['SECRET_KEY'] = os.environ.get('SECRET_KEY', 'dev-secret-key-change-in-production')
app.config['SESSION_TYPE'] = 'filesystem'
app.config['SESSION_FILE_DIR'] = '/tmp/flask_sessions'  # Zeabur 可写的临时目录
app.config['SESSION_FILE_THRESHOLD'] = 100  # 最多100个session文件
app.config['SESSION_PERMANENT'] = False  # 不永久保存session
app.config['SESSION_USE_SIGNER'] = True  # 对session id进行签名
app.config['SESSION_COOKIE_NAME'] = 'mail_reader_session'
app.config['SESSION_COOKIE_SAMESITE'] = 'Lax'
app.config['SESSION_COOKIE_SECURE'] = os.environ.get('ZEABUR_ENV') == 'production'
app.config['SESSION_COOKIE_HTTPONLY'] = True
app.config['SESSION_COOKIE_PATH'] = '/'
app.config['PERMANENT_SESSION_LIFETIME'] = 86400  # 24小时
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB限制

# 配置 CORS
CORS(app,
     supports_credentials=True,
     resources={r"/*": {"origins": "*"}},
     allow_headers=["Content-Type", "Authorization"],
     methods=["GET", "POST", "PUT", "DELETE", "OPTIONS"])

# 初始化 Session
Session(app)

# 限制每个用户的邮箱数量
MAX_EMAILS_PER_USER = 20


# 确保目录存在
def create_dirs():
    """创建必要的目录"""
    directories = [
        app.config['SESSION_FILE_DIR'],
        '/tmp/uploads'
    ]
    for directory in directories:
        if not os.path.exists(directory):
            os.makedirs(directory, exist_ok=True)


create_dirs()


def get_user_mail_configs():
    """获取当前用户的邮箱配置"""
    if 'mail_configs' not in session:
        session['mail_configs'] = {}
    return session['mail_configs']


def get_access_token(client_id, refresh_token):
    """获取访问令牌"""
    try:
        url = 'https://login.microsoftonline.com/common/oauth2/v2.0/token'
        data = {
            'client_id': client_id,
            'grant_type': 'refresh_token',
            'refresh_token': refresh_token,
        }
        response = requests.post(url, data=data, timeout=10)
        result = response.json()

        if 'error' in result:
            return {
                "success": False,
                "message": f"邮箱状态异常：{result.get('error')}",
                "error": result.get('error')
            }
        else:
            new_access_token = result['access_token']
            return {
                "success": True,
                "access_token": new_access_token
            }
    except Exception as e:
        return {
            "success": False,
            "message": f"获取访问令牌失败：{str(e)}"
        }


def generate_auth_string(email_name, access_token):
    """生成认证字符串"""
    auth_string = f"user={email_name}\1auth=Bearer {access_token}\1\1"
    return auth_string


def parse_token_string(token_string):
    """解析邮件令牌字符串"""
    try:
        # 新格式：email----password----client_id----refresh_token
        parts = re.split(r'----+', token_string.strip())

        if len(parts) < 4:
            return {
                "success": False,
                "message": "令牌格式不正确，需要至少4个部分：email----password----client_id----refresh_token"
            }

        return {
            "success": True,
            "email_name": parts[0].strip(),
            "mail_password": parts[1].strip(),
            "client_id": parts[2].strip(),
            "refresh_token": parts[3].strip()
        }
    except Exception as e:
        return {
            "success": False,
            "message": f"解析令牌失败：{str(e)}"
        }


def get_mail_info(email_name, access_token, limit=2):
    """获取邮件信息"""
    result_list = []

    try:
        # 连接邮件服务器
        mail = imaplib.IMAP4_SSL('outlook.live.com', 993)

        # 使用XOAUTH2认证
        auth_string = generate_auth_string(email_name, access_token)
        mail.authenticate('XOAUTH2', lambda x: auth_string.encode('utf-8'))

        # 选择收件箱
        mail.select('inbox')

        # 搜索所有邮件
        result, data = mail.search(None, 'ALL')

        if result != "OK":
            return {
                "success": False,
                "message": "无法搜索邮件"
            }

        # 获取邮件ID列表
        mail_ids = data[0].split()
        mail_ids = [int(id.decode('utf-8')) for id in mail_ids]
        mail_ids.sort(reverse=True)

        if limit == 0:
            last_mail_id_list = mail_ids[:100]  # 限制最多100封
        else:
            last_mail_id_list = mail_ids[:limit]

        for mail_id in last_mail_id_list:
            try:
                result, msg_data = mail.fetch(str(mail_id).encode(), "(RFC822)")

                if result != 'OK':
                    continue

                raw_email = msg_data[0][1]
                email_message = email.message_from_bytes(raw_email)

                # 解码邮件头信息
                subject = str(make_header(decode_header(email_message['SUBJECT']))) if email_message[
                    'SUBJECT'] else "无主题"

                mail_from = email_message['From']
                if mail_from:
                    mail_from = str(make_header(decode_header(mail_from)))

                mail_to = email_message['To']
                if mail_to:
                    mail_to = str(make_header(decode_header(mail_to)))

                mail_date = email_message['Date']
                if mail_date:
                    try:
                        mail_dt = parsedate_to_datetime(mail_date).strftime("%Y-%m-%d %H:%M:%S")
                    except:
                        mail_dt = mail_date
                else:
                    mail_dt = "未知时间"

                # 解析邮件正文
                html_body = ""
                text_body = ""

                if email_message.is_multipart():
                    for part in email_message.walk():
                        content_type = part.get_content_type()
                        content_disposition = str(part.get("Content-Disposition", ""))

                        if "attachment" in content_disposition:
                            continue

                        if content_type == "text/html":
                            try:
                                payload = part.get_payload(decode=True)
                                if payload:
                                    charset = part.get_content_charset() or 'utf-8'
                                    html_body = payload.decode(charset, errors='ignore')
                            except:
                                pass
                        elif content_type == "text/plain":
                            try:
                                payload = part.get_payload(decode=True)
                                if payload:
                                    charset = part.get_content_charset() or 'utf-8'
                                    text_body = payload.decode(charset, errors='ignore')
                            except:
                                pass
                else:
                    try:
                        payload = email_message.get_payload(decode=True)
                        if payload:
                            charset = email_message.get_content_charset() or 'utf-8'
                            body_content = payload.decode(charset, errors='ignore')
                            if email_message.get_content_type() == "text/html":
                                html_body = body_content
                            else:
                                text_body = body_content
                    except:
                        pass

                if html_body:
                    body = html_body
                else:
                    body = f"<pre>{text_body}</pre>" if text_body else "<p>邮件内容为空</p>"

                if not body.strip().startswith('<'):
                    body = f"<pre>{body}</pre>"

                res_dict = {
                    "mail_id": str(mail_id),
                    "subject": subject,
                    "mail_from": mail_from or "未知发件人",
                    "mail_to": mail_to or "未知收件人",
                    "mail_dt": mail_dt,
                    "body": body,
                    "has_html": bool(html_body)
                }
                result_list.append(res_dict)

            except Exception as e:
                print(f"处理邮件 {mail_id} 时出错: {str(e)}")
                continue

        mail.logout()

        return {
            "success": True,
            "emails": result_list,
            "count": len(result_list),
            "email_name": email_name
        }

    except imaplib.IMAP4.error as e:
        error_msg = str(e)
        if "AUTHENTICATE" in error_msg or "Invalid credentials" in error_msg:
            return {
                "success": False,
                "message": "认证失败，请检查令牌是否有效"
            }
        return {
            "success": False,
            "message": f"IMAP错误：{error_msg}"
        }
    except Exception as e:
        return {
            "success": False,
            "message": f"获取邮件失败：{str(e)}"
        }


@app.route('/')
def index():
    """渲染主页"""
    try:
        if 'initialized' not in session:
            session['initialized'] = True
            session['mail_configs'] = {}
        return render_template('index.html')
    except Exception as e:
        return f"模板渲染错误: {str(e)}", 500


@app.route('/api/health', methods=['GET'])
def health_check():
    """健康检查端点"""
    return jsonify({
        "status": "healthy",
        "service": "mail-reader",
        "timestamp": datetime.now().isoformat(),
        "python_version": sys.version,
        "flask_version": "2.3.3"
    }), 200


@app.route('/api/parse_tokens', methods=['POST'])
def parse_tokens():
    """解析多个令牌"""
    try:
        data = request.get_json()
        token_text = data.get('token_text', '').strip()

        if not token_text:
            return jsonify({
                "success": False,
                "message": "请输入令牌内容"
            })

        # 按行分割令牌
        token_lines = [line.strip() for line in token_text.split('\n') if line.strip()]
        valid_tokens = []
        invalid_tokens = []

        # 获取当前用户的邮箱配置
        user_mail_configs = get_user_mail_configs()

        # 检查是否超过限制
        current_count = len(user_mail_configs)
        remaining_slots = MAX_EMAILS_PER_USER - current_count

        if remaining_slots <= 0:
            return jsonify({
                "success": False,
                "message": f"已达到邮箱数量限制（最多{MAX_EMAILS_PER_USER}个），请删除一些邮箱后再添加"
            })

        # 限制本次添加的数量
        available_slots = min(remaining_slots, len(token_lines))

        processed_count = 0
        for line_num, line in enumerate(token_lines, 1):
            if processed_count >= available_slots:
                break

            line = line.strip()
            if not line:
                continue

            parse_result = parse_token_string(line)
            if parse_result["success"]:
                # 测试令牌有效性
                token_result = get_access_token(
                    parse_result["client_id"],
                    parse_result["refresh_token"]
                )

                if token_result["success"]:
                    email_name = parse_result["email_name"]

                    # 存储配置信息到当前用户的session
                    user_mail_configs[email_name] = {
                        "client_id": parse_result["client_id"],
                        "refresh_token": parse_result["refresh_token"],
                        "import_time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        "status": "valid"
                    }

                    valid_tokens.append({
                        "email_name": email_name,
                        "line_num": line_num
                    })
                    processed_count += 1
                else:
                    invalid_tokens.append({
                        "line": line[:50] + "..." if len(line) > 50 else line,
                        "line_num": line_num,
                        "reason": "令牌无效或已过期"
                    })
            else:
                invalid_tokens.append({
                    "line": line[:50] + "..." if len(line) > 50 else line,
                    "line_num": line_num,
                    "reason": parse_result["message"]
                })

        # 保存更新后的配置回session
        session['mail_configs'] = user_mail_configs

        # 手动标记session已修改（对于Flask-Session很重要）
        session.modified = True

        return jsonify({
            "success": True,
            "message": f"解析完成，成功: {len(valid_tokens)}，失败: {len(invalid_tokens)}",
            "valid_tokens": valid_tokens,
            "invalid_tokens": invalid_tokens,
            "total_parsed": len(token_lines),
            "current_total": current_count + len(valid_tokens),
            "max_allowed": MAX_EMAILS_PER_USER,
            "available_slots": remaining_slots - len(valid_tokens)
        })

    except Exception as e:
        return jsonify({
            "success": False,
            "message": f"解析令牌失败：{str(e)}"
        })


@app.route('/api/upload_tokens_file', methods=['POST'])
def upload_tokens_file():
    """上传令牌文件"""
    try:
        if 'file' not in request.files:
            return jsonify({
                "success": False,
                "message": "未找到文件"
            })

        file = request.files['file']

        if file.filename == '':
            return jsonify({
                "success": False,
                "message": "未选择文件"
            })

        # 读取文件内容
        content = file.read().decode('utf-8', errors='ignore')

        return jsonify({
            "success": True,
            "content": content,
            "filename": file.filename,
            "size": len(content)
        })

    except Exception as e:
        return jsonify({
            "success": False,
            "message": f"上传文件失败：{str(e)}"
        })


@app.route('/api/get_mail_list', methods=['GET'])
def get_mail_list():
    """获取已导入的邮箱列表"""
    try:
        user_mail_configs = get_user_mail_configs()

        email_list = [
            {
                "email_name": email_name,
                "import_time": config["import_time"],
                "status": config.get("status", "unknown")
            }
            for email_name, config in user_mail_configs.items()
        ]

        return jsonify({
            "success": True,
            "email_list": email_list,
            "total_count": len(email_list),
            "max_allowed": MAX_EMAILS_PER_USER
        })
    except Exception as e:
        return jsonify({
            "success": False,
            "message": f"获取邮箱列表失败：{str(e)}"
        })


@app.route('/api/read_emails', methods=['POST'])
def read_emails():
    """读取指定邮箱的邮件"""
    try:
        data = request.get_json()
        email_name = data.get('email_name', '')
        limit = data.get('limit', 2)  # 默认读取2封

        if limit == 0:  # 0表示读取全部
            limit = 100  # 设置一个上限

        if not email_name:
            return jsonify({
                "success": False,
                "message": "邮箱名不能为空"
            })

        user_mail_configs = get_user_mail_configs()

        if email_name not in user_mail_configs:
            return jsonify({
                "success": False,
                "message": "邮箱未找到，请先导入令牌"
            })

        # 获取配置
        config = user_mail_configs[email_name]
        client_id = config["client_id"]
        refresh_token = config["refresh_token"]

        # 获取访问令牌
        token_result = get_access_token(client_id, refresh_token)
        if not token_result["success"]:
            # 更新状态
            user_mail_configs[email_name]["status"] = "invalid"
            session['mail_configs'] = user_mail_configs
            session.modified = True
            return jsonify(token_result)

        access_token = token_result["access_token"]

        # 获取邮件
        mail_result = get_mail_info(email_name, access_token, limit)

        if mail_result["success"]:
            user_mail_configs[email_name]["status"] = "valid"
        else:
            user_mail_configs[email_name]["status"] = "error"

        # 保存更新后的状态回session
        session['mail_configs'] = user_mail_configs
        session.modified = True

        return jsonify(mail_result)

    except Exception as e:
        return jsonify({
            "success": False,
            "message": f"读取邮件失败：{str(e)}"
        })


@app.route('/api/delete_email', methods=['POST'])
def delete_email():
    """删除已导入的邮箱"""
    try:
        data = request.get_json()
        email_name = data.get('email_name', '')

        user_mail_configs = get_user_mail_configs()

        if email_name in user_mail_configs:
            del user_mail_configs[email_name]
            session['mail_configs'] = user_mail_configs
            session.modified = True
            return jsonify({
                "success": True,
                "message": f"邮箱 {email_name} 已删除"
            })
        else:
            return jsonify({
                "success": False,
                "message": "邮箱未找到"
            })

    except Exception as e:
        return jsonify({
            "success": False,
            "message": f"删除邮箱失败：{str(e)}"
        })


@app.route('/api/clear_all', methods=['POST'])
def clear_all():
    """清空所有邮箱"""
    try:
        user_mail_configs = get_user_mail_configs()
        count = len(user_mail_configs)

        session['mail_configs'] = {}
        session.modified = True

        return jsonify({
            "success": True,
            "message": f"已清空所有邮箱（{count}个）"
        })
    except Exception as e:
        return jsonify({
            "success": False,
            "message": f"清空失败：{str(e)}"
        })


# @app.route('/api/debug_session', methods=['GET'])
# def debug_session():
#     """调试session信息"""
#     user_mail_configs = get_user_mail_configs()
#
#     return jsonify({
#         "success": True,
#         "session_id": session.sid if hasattr(session, 'sid') else 'unknown',
#         "session_keys": list(session.keys()),
#         "mail_configs_count": len(user_mail_configs),
#         "mail_configs_keys": list(user_mail_configs.keys()),
#         "session_modified": session.modified,
#         "max_allowed": MAX_EMAILS_PER_USER
#     })


@app.route('/api/cleanup_session', methods=['POST'])
def cleanup_session():
    """清理session，减少存储空间"""
    try:
        # 只保留必要的键
        mail_configs = session.get('mail_configs', {})

        # 获取所有键
        all_keys = list(session.keys())

        # 要保留的键
        keep_keys = ['mail_configs', '_id', '_fresh']

        # 删除不需要的键
        removed_keys = []
        for key in all_keys:
            if key not in keep_keys:
                session.pop(key, None)
                removed_keys.append(key)

        session.modified = True

        return jsonify({
            "success": True,
            "message": f"清理完成，删除了{len(removed_keys)}个键",
            "removed_keys": removed_keys,
            "mail_configs_count": len(mail_configs)
        })
    except Exception as e:
        return jsonify({
            "success": False,
            "message": f"清理session失败：{str(e)}"
        })


@app.errorhandler(404)
def not_found(error):
    return jsonify({
        "success": False,
        "message": "请求的资源不存在"
    }), 404


@app.errorhandler(500)
def internal_error(error):
    return jsonify({
        "success": False,
        "message": "服务器内部错误",
        "error": str(error) if app.debug else None
    }), 500


@app.after_request
def after_request(response):
    """添加必要的响应头"""
    # 添加 CORS 头
    response.headers.add('Access-Control-Allow-Credentials', 'true')

    # 安全头
    response.headers.add('X-Content-Type-Options', 'nosniff')
    response.headers.add('X-Frame-Options', 'DENY')
    response.headers.add('X-XSS-Protection', '1; mode=block')

    return response


if __name__ == '__main__':
    # 创建必要的目录
    create_dirs()

    # Zeabur 使用 PORT 环境变量
    port = int(os.environ.get('PORT', 8080))

    # 判断是否为生产环境
    is_production = os.environ.get('ZEABUR_ENV') == 'production'

    # 设置调试模式
    debug = not is_production

    print(f"Starting Mail Reader Application on port {port}")
    print(f"Environment: {'production' if is_production else 'development'}")
    print(f"Python version: {sys.version}")
    print(f"Session directory: {app.config['SESSION_FILE_DIR']}")
    print(f"Max emails per user: {MAX_EMAILS_PER_USER}")

    try:
        app.run(
            host='0.0.0.0',
            port=port,
            debug=debug,
            use_reloader=False,  # 在生产环境中禁用重新加载
            threaded=True
        )
    except Exception as e:
        print(f"Failed to start application: {str(e)}")
        print(traceback.format_exc())
        sys.exit(1)