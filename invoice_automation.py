#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
飞书审批 - 发票开具自动化脚本

功能流程：
  1. 查询飞书审批【用户开具发票(Invoice)申请】流程的实例
  2. 在实例详情中，通过 tax_open_id 匹配待审批任务的审批人，
     筛选出当前处于税务人员审批节点的实例
  3. 根据表单【品牌】字段选择 Word 模板（Lingostar / PollyEnglish）
  4. 替换模板占位符，生成 docx
  5. 用 Microsoft Word COM 转换为 PDF
  6. 上传 PDF 到飞书审批系统
  7. 在审批实例下创建评论并附上 PDF 文件
  8. 记录处理状态，避免重复处理

使用方式：
  python invoice_automation.py              # 处理所有待办
  python invoice_automation.py --dry-run    # 只查询和打印，不实际处理
  python invoice_automation.py --verbose    # 显示详细日志
  python invoice_automation.py --days 5     # 查询最近5天的实例（默认5天）

前置条件：
  - config.json 已正确填写（app_id, app_secret, approval_code, tax_open_id 等）
  - 飞书应用已开通审批相关权限
  - 本机已安装 Microsoft Word（用于 docx->PDF 转换）
  - Python 依赖：requests, pywin32
"""

import os
import sys
import json
import time
import shutil
import zipfile
import tempfile
import datetime
import argparse
import logging
import traceback
from xml.sax.saxutils import escape

import requests

# ============================================================
# 日志配置
# ============================================================
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger("invoice_auto")


# ============================================================
# 配置加载
# ============================================================
def load_config():
    """从 config.json 加载配置"""
    config_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.json")
    if not os.path.exists(config_path):
        logger.error(f"配置文件不存在: {config_path}")
        sys.exit(1)

    with open(config_path, "r", encoding="utf-8") as f:
        config = json.load(f)

    # 校验必填字段
    required = ["app_id", "app_secret", "approval_code", "tax_open_id"]
    for field in required:
        val = config.get(field, "")
        if not val or val.startswith("cli_xxx") or val.startswith("xxxx") or val.startswith("XXXX"):
            logger.error(f"配置项 [{field}] 尚未填写，请编辑 config.json")
            sys.exit(1)

    # 默认值
    config.setdefault("template_dir", "templates")
    config.setdefault("output_dir", "output")
    config.setdefault("comment_text", "已自动生成发票PDF")
    config.setdefault("user_id_type", "open_id")

    # 确保输出目录存在
    os.makedirs(config["output_dir"], exist_ok=True)

    return config


# ============================================================
# 飞书 API 封装
# ============================================================
class FeishuApproval:
    """飞书审批 API 封装，使用应用身份 (tenant_access_token)"""

    BASE_URL = "https://open.feishu.cn"
    RATE_LIMIT_SLEEP = 0.5  # 每次 API 调用间隔（秒），避免触发频率限制
    MAX_RETRY = 3  # 限流时最大重试次数

    def __init__(self, app_id, app_secret, user_id_type="open_id"):
        self.app_id = app_id
        self.app_secret = app_secret
        self.user_id_type = user_id_type
        self._token = None
        self._token_expire = 0
        self._brand_option_map = {}  # 品牌 option value -> text 映射

    def _get_token(self):
        """获取 tenant_access_token，带缓存"""
        if self._token and time.time() < self._token_expire:
            return self._token

        url = f"{self.BASE_URL}/open-apis/auth/v3/tenant_access_token/internal"
        resp = requests.post(url, json={
            "app_id": self.app_id,
            "app_secret": self.app_secret,
        })
        data = resp.json()
        if data.get("code") != 0:
            raise RuntimeError(f"获取 tenant_access_token 失败: {data}")
        self._token = data["tenant_access_token"]
        self._token_expire = time.time() + data.get("expire", 7200) - 300
        logger.info("获取 tenant_access_token 成功")
        return self._token

    def _headers(self):
        return {"Authorization": f"Bearer {self._get_token()}"}

    def _api_get(self, url, params=None):
        """带限流重试的 GET 请求"""
        for attempt in range(self.MAX_RETRY):
            resp = requests.get(url, headers=self._headers(), params=params)
            data = resp.json()
            if data.get("code") == 99991400:
                # 频率限制，等待后重试
                wait = 2 * (attempt + 1)
                logger.warning(f"  触发频率限制，等待 {wait}s 后重试 (attempt {attempt+1}/{self.MAX_RETRY})")
                time.sleep(wait)
                continue
            return data
        return data  # 返回最后一次的结果

    def _api_post(self, url, json_data=None, files=None, data=None):
        """带限流重试的 POST 请求"""
        for attempt in range(self.MAX_RETRY):
            if files:
                resp = requests.post(url, headers=self._headers(), files=files, data=data)
            else:
                resp = requests.post(url, headers={**self._headers(), "Content-Type": "application/json"},
                                     json=json_data)
            data_resp = resp.json()
            if data_resp.get("code") == 99991400:
                wait = 2 * (attempt + 1)
                logger.warning(f"  触发频率限制，等待 {wait}s 后重试 (attempt {attempt+1}/{self.MAX_RETRY})")
                time.sleep(wait)
                continue
            return data_resp
        return data_resp

    # ---- 审批定义 ----

    def get_approval_definition(self, approval_code):
        """获取审批定义，包含表单结构"""
        url = f"{self.BASE_URL}/open-apis/approval/v4/approvals/{approval_code}"
        data = self._api_get(url, {"locale": "zh-CN"})
        if data.get("code") != 0:
            raise RuntimeError(f"获取审批定义失败: {data}")
        return data.get("data", {})

    def build_brand_option_map(self, approval_code):
        """
        从审批定义中解析品牌字段的 option value -> text 映射
        品牌字段是 radioV2 类型，实例中 value 可能存储的是 option 的 value 而非 text
        """
        defn = self.get_approval_definition(approval_code)
        form_str = defn.get("form", "")
        if not form_str:
            return

        try:
            form_list = json.loads(form_str) if isinstance(form_str, str) else form_str
        except json.JSONDecodeError:
            return

        for item in form_list:
            name = item.get("name", "")
            if "品牌" in name or "brand" in name.lower():
                options = item.get("option") or []
                for opt in options:
                    val = opt.get("value", "")
                    text = opt.get("text", "")
                    if val and text:
                        self._brand_option_map[val] = text
                        logger.info(f"  品牌选项: {val} -> {text}")

    # ---- 实例列表 ----

    def list_instance_codes(self, approval_code, days=5):
        """
        批量获取审批实例 ID 列表（GET 方法）
        API 限制：单次查询时间范围不超过 10 小时，需分批查询
        每批之间加延迟，避免触发频率限制
        :return: instance_code 字符串列表
        """
        url = f"{self.BASE_URL}/open-apis/approval/v4/instances"
        now_ms = int(time.time() * 1000)
        batch_ms = 9 * 3600 * 1000  # 9小时一批（安全余量）
        total_ms = days * 24 * 3600 * 1000

        all_codes = []
        batch_num = 0

        for offset_ms in range(0, total_ms, batch_ms):
            start_ms = now_ms - offset_ms - batch_ms
            end_ms = now_ms - offset_ms
            if start_ms < 0:
                start_ms = 0
            if end_ms <= 0:
                break

            batch_num += 1
            page_token = ""
            while True:
                params = {
                    "approval_code": approval_code,
                    "start_time": str(start_ms),
                    "end_time": str(end_ms),
                    "page_size": 100,
                }
                if page_token:
                    params["page_token"] = page_token

                data = self._api_get(url, params)
                if data.get("code") != 0:
                    logger.warning(f"  查询批次 {batch_num} 失败: {data.get('msg')}")
                    break

                page_data = data.get("data", {})
                # 飞书 API 返回字段名是 instance_code_list
                codes = page_data.get("instance_code_list") or page_data.get("instance_codes") or []
                if codes:
                    all_codes.extend(codes)
                    start_dt = datetime.datetime.fromtimestamp(start_ms / 1000)
                    end_dt = datetime.datetime.fromtimestamp(end_ms / 1000)
                    logger.info(f"  批次 {batch_num} ({start_dt:%m-%d %H:%M} ~ {end_dt:%m-%d %H:%M}): {len(codes)} 个")

                page_token_info = page_data.get("page_token", {})
                if isinstance(page_token_info, dict):
                    page_token = page_token_info.get("next", "")
                else:
                    page_token = page_token_info or ""

                if not page_token or not page_data.get("has_more"):
                    break

            # 每批之间加延迟，避免触发频率限制
            time.sleep(self.RATE_LIMIT_SLEEP)

        logger.info(f"共查询到 {len(all_codes)} 个审批实例")
        return all_codes

    # ---- 实例详情 ----

    def get_instance_detail(self, instance_id):
        """获取审批实例详情"""
        url = f"{self.BASE_URL}/open-apis/approval/v4/instances/{instance_id}"
        data = self._api_get(url, {"locale": "zh-CN"})
        if data.get("code") != 0:
            raise RuntimeError(f"获取实例详情失败 [{instance_id}]: {data}")
        time.sleep(self.RATE_LIMIT_SLEEP)
        return data.get("data", {})

    # ---- 文件上传 ----

    def upload_file(self, approval_code, file_path):
        """
        上传文件到飞书审批系统，返回 (file_code, file_url)
        使用飞书审批文件上传 API: https://www.feishu.cn/approval/openapi/v2/file/upload
        """
        url = "https://www.feishu.cn/approval/openapi/v2/file/upload"
        with open(file_path, "rb") as f:
            files = {"content": (os.path.basename(file_path), f, "application/pdf")}
            form_data = {
                "name": os.path.basename(file_path),
                "type": "attachment",
            }
            resp = requests.post(url, headers=self._headers(), files=files, data=form_data)

        data = resp.json()
        if data.get("code") != 0:
            raise RuntimeError(f"上传文件失败: {data}")
        file_code = data.get("data", {}).get("code")
        file_url = data.get("data", {}).get("url")
        logger.info(f"  文件上传成功: {os.path.basename(file_path)} -> code={file_code}")
        return file_code, file_url

    # ---- 创建评论 ----

    def add_comment(self, instance_id, content_text, file_url=None, file_name=None, file_size=None, user_id=None):
        """
        在审批实例下创建评论（带附件）
        content 参数是 JSON 字符串，包含 text 和 files 数组
        user_id 必须作为 query parameter 传递（使用 tenant_access_token 时必填）
        """
        url = f"{self.BASE_URL}/open-apis/approval/v4/instances/{instance_id}/comments"

        # 构建 content JSON
        content_obj = {"text": content_text}
        if file_url:
            content_obj["files"] = [{
                "url": file_url,
                "title": file_name or "invoice.pdf",
                "fileSize": file_size or 0,
            }]

        payload = {
            "content": json.dumps(content_obj, ensure_ascii=False),
            "disable_bot": False,
        }

        # user_id 作为 query parameter 传递，不是放在 body 中
        params = {"user_id_type": self.user_id_type}
        if user_id:
            params["user_id"] = user_id

        # 构建带 query params 的 URL
        from urllib.parse import urlencode
        full_url = f"{url}?{urlencode(params)}"
        data = self._api_post(full_url, json_data=payload)
        if data.get("code") != 0:
            raise RuntimeError(f"创建评论失败 [{instance_id}]: {data}")
        logger.info(f"  评论创建成功: comment_id={data.get('data', {}).get('comment_id')}")
        return data.get("data", {})

    def delete_comment(self, instance_id, comment_id, user_id=None):
        """
        删除审批实例下的评论
        """
        url = f"{self.BASE_URL}/open-apis/approval/v4/instances/{instance_id}/comments/{comment_id}"
        params = {"user_id_type": self.user_id_type}
        if user_id:
            params["user_id"] = user_id
        from urllib.parse import urlencode
        full_url = f"{url}?{urlencode(params)}"
        for attempt in range(self.MAX_RETRY):
            resp = requests.delete(full_url, headers=self._headers())
            data_resp = resp.json()
            if data_resp.get("code") == 99991400:
                wait = 2 * (attempt + 1)
                logger.warning(f"  触发频率限制，等待 {wait}s 后重试 (attempt {attempt+1}/{self.MAX_RETRY})")
                time.sleep(wait)
                continue
            if data_resp.get("code") != 0:
                raise RuntimeError(f"删除评论失败 [{instance_id}/{comment_id}]: {data_resp}")
            logger.info(f"  评论删除成功: comment_id={comment_id}")
            return data_resp.get("data", {})
        return data_resp


# ============================================================
# Word 模板处理
# ============================================================
def remove_word_field_codes(xml_content):
    """
    从 Word XML 中移除字段代码运行（<w:r> 包含 <w:fldChar> 或 <w:instrText>）。
    这些字段代码会导致 "错误!未定义书签。" 的渲染错误。
    只移除纯字段代码的运行（不含普通文本 <w:t> 的运行）。
    """
    import re

    def should_remove_run(match):
        run = match.group(0)
        has_fldchar = '<w:fldChar' in run
        has_instrtext = '<w:instrText' in run
        has_regular_text = '<w:t>' in run or '<w:t ' in run
        # 只移除纯字段代码的运行，保留包含普通文本的运行
        return (has_fldchar or has_instrtext) and not has_regular_text

    pattern = r'<w:r(?:\s[^>]*)?>.*?</w:r>'

    def replacer(match):
        return '' if should_remove_run(match) else match.group(0)

    return re.sub(pattern, replacer, xml_content, flags=re.DOTALL)


def replace_placeholders_in_docx(template_path, replacements, output_path):
    """
    在 docx 文件中替换占位符（直接操作 XML，避免 run 分割问题）
    同时移除 Word 字段代码，防止出现 "错误!未定义书签。"
    """
    tmpdir = tempfile.mkdtemp(prefix="docx_edit_")
    try:
        # 1. 解压 docx
        with zipfile.ZipFile(template_path, "r") as z:
            z.extractall(tmpdir)

        # 2. 替换 document.xml 中的占位符，并清理字段代码
        doc_xml_path = os.path.join(tmpdir, "word", "document.xml")
        with open(doc_xml_path, "r", encoding="utf-8") as f:
            content = f.read()

        # 2a. 先移除 Word 字段代码（防止替换后字段引用失效产生错误）
        content = remove_word_field_codes(content)

        # 2b. 替换占位符（值需 XML 转义，防止 & < > 等字符破坏 document.xml）
        for placeholder, value in replacements.items():
            old_count = content.count(placeholder)
            content = content.replace(placeholder, escape(str(value)))
            logger.info(f"  替换 {placeholder} -> {value}  (共 {old_count} 处)")

        with open(doc_xml_path, "w", encoding="utf-8") as f:
            f.write(content)

        # 3. 替换 header/footer 中的占位符（如果有）
        for subdir in ["header", "footer"]:
            subdir_path = os.path.join(tmpdir, "word", subdir)
            if os.path.isdir(subdir_path):
                for fname in os.listdir(subdir_path):
                    if fname.endswith(".xml"):
                        fpath = os.path.join(subdir_path, fname)
                        with open(fpath, "r", encoding="utf-8") as f:
                            fcontent = f.read()
                        # 同样清理字段代码
                        fcontent = remove_word_field_codes(fcontent)
                        for placeholder, value in replacements.items():
                            fcontent = fcontent.replace(placeholder, escape(str(value)))
                        with open(fpath, "w", encoding="utf-8") as f:
                            f.write(fcontent)

        # 4. 重新打包 docx
        with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for root, dirs, files in os.walk(tmpdir):
                for fname in files:
                    fpath = os.path.join(root, fname)
                    arcname = os.path.relpath(fpath, tmpdir)
                    zout.write(fpath, arcname)

        logger.info(f"  docx 生成: {output_path}")
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


def docx_to_pdf(docx_path, pdf_path):
    """用 Microsoft Word COM 将 docx 转换为 PDF，同时删除所有字段代码防止错误"""
    import win32com.client
    import pythoncom

    pythoncom.CoInitialize()
    word_app = None
    doc = None
    try:
        word_app = win32com.client.Dispatch("Word.Application")
        word_app.Visible = False
        word_app.DisplayAlerts = 0

        abs_docx = os.path.abspath(docx_path)
        abs_pdf = os.path.abspath(pdf_path)

        doc = word_app.Documents.Open(abs_docx)

        # 删除所有 Word 字段，防止 "错误!未定义书签。" 等字段错误出现在 PDF 中
        # 字段和普通文本是独立的 run，删除字段不会影响已替换的文本
        try:
            while doc.Fields.Count > 0:
                doc.Fields(1).Delete()
            logger.info(f"  已清理 {doc.Fields.Count} 个 Word 字段")
        except Exception as e:
            logger.warning(f"  清理字段时出错: {e}")

        doc.SaveAs(abs_pdf, FileFormat=17)  # 17 = wdFormatPDF
        logger.info(f"  PDF 生成: {abs_pdf}")
        return True
    except Exception as e:
        logger.error(f"  Word COM 转 PDF 失败: {e}")
        return False
    finally:
        if doc:
            try:
                doc.Close(False)
            except Exception:
                pass
        if word_app:
            try:
                word_app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


# ============================================================
# 表单解析
# ============================================================
def parse_form_fields(form_str, brand_option_map=None):
    """
    解析飞书审批实例的 form 字段（JSON 字符串）
    :param brand_option_map: 品牌 option value -> text 映射
    :return: {字段名: 值} 字典
    """
    if not form_str:
        return {}

    try:
        form_list = json.loads(form_str) if isinstance(form_str, str) else form_str
    except json.JSONDecodeError:
        logger.warning(f"  form 解析失败，原始内容: {form_str[:200]}")
        return {}

    fields = {}
    if isinstance(form_list, list):
        for item in form_list:
            name = item.get("name", "")
            value = item.get("value", "")
            field_type = item.get("type", "")

            # 处理复杂值类型
            if isinstance(value, dict):
                value = value.get("text") or value.get("value") or str(value)
            elif isinstance(value, list):
                texts = []
                for v in value:
                    if isinstance(v, dict):
                        texts.append(v.get("text") or v.get("value") or str(v))
                    else:
                        texts.append(str(v))
                value = " ".join(texts)

            value = str(value) if value is not None else ""

            # 品牌字段特殊处理：如果 value 是 option ID，映射为 text
            if brand_option_map and value in brand_option_map:
                value = brand_option_map[value]

            if name:
                fields[name] = value

    elif isinstance(form_list, dict):
        for key, item in form_list.items():
            if isinstance(item, dict):
                name = item.get("name", key)
                value = item.get("value", "")
            else:
                name = key
                value = item
            fields[name] = str(value) if value is not None else ""

    return fields


def get_field(fields, *possible_names, default=""):
    """从字段字典中按多个可能名称获取值"""
    for name in possible_names:
        for key, val in fields.items():
            if name.lower() in key.lower():
                return val
    return default


# ============================================================
# 判断实例是否在税务人员审批节点（通过 open_id 匹配）
# ============================================================
def is_at_tax_node(instance_detail, tax_open_id):
    """
    判断审批实例当前是否处于税务人员的待审批节点。
    通过匹配待审批任务（PENDING）的审批人 open_id 来判断，不依赖节点名称。
    飞书审批实例详情的 task_list 中，每个 task 的审批人存储在 open_id 字段中。
    """
    if not tax_open_id:
        logger.warning("  tax_open_id 未配置，无法匹配税务节点")
        return False

    task_list = instance_detail.get("task_list") or []
    for task in task_list:
        status = task.get("status", "")
        # 飞书 task status: PENDING=待审批, APPROVED=已通过, REJECTED=已驳回, CANCELED=已撤销
        is_pending = str(status).upper() in ("PENDING", "PROCESSING", "TODO", "IN_PROGRESS", "1")

        if not is_pending:
            continue

        title = task.get("node_name") or task.get("title") or "未知节点"

        # 飞书审批 task_list 中审批人直接存储在 open_id 字段
        task_open_id = task.get("open_id", "")
        if task_open_id and tax_open_id in str(task_open_id):
            logger.info(f"  匹配到税务人员待审批节点: {title} (open_id={task_open_id})")
            return True

        # 兼容 persons 字段（新版格式）
        persons = task.get("persons") or []
        for person in persons:
            pid = ""
            if isinstance(person, dict):
                pid = (person.get("id") or person.get("open_id")
                       or person.get("person_id") or person.get("user_id") or "")
            elif isinstance(person, str):
                pid = person
            if pid and tax_open_id in str(pid):
                logger.info(f"  匹配到税务人员待审批节点: {title} (审批人 open_id={tax_open_id})")
                return True

        # 兼容 person_id 字段（旧版格式）
        person_ids = task.get("person_id") or []
        if isinstance(person_ids, str):
            person_ids = [person_ids]
        for pid in person_ids:
            if isinstance(pid, dict):
                pid = (pid.get("id") or pid.get("open_id")
                       or pid.get("person_id") or pid.get("user_id") or "")
            if pid and tax_open_id in str(pid):
                logger.info(f"  匹配到税务人员待审批节点: {title} (审批人 open_id={tax_open_id})")
                return True

    return False


# ============================================================
# 序号管理
# ============================================================
def load_processed(log_file):
    """加载已处理记录"""
    if os.path.exists(log_file):
        try:
            with open(log_file, "r", encoding="utf-8") as f:
                return json.load(f)
        except (json.JSONDecodeError, IOError):
            pass
    return {}


def save_processed(log_file, processed):
    """保存已处理记录"""
    with open(log_file, "w", encoding="utf-8") as f:
        json.dump(processed, f, ensure_ascii=False, indent=2)


def generate_sequence_number(processed, today_str):
    """生成序号: YYYYMMDD + 3位递增序号"""
    today_count = sum(
        1 for p in processed.values()
        if p.get("date") == today_str
    )
    return f"{today_str}{today_count + 1:03d}"


# ============================================================
# 主处理逻辑
# ============================================================
def process_instance(feishu, instance_id, config, processed, dry_run=False):
    """
    处理单个审批实例
    :return: True 表示成功处理
    """
    # 跳过已处理的
    if instance_id in processed:
        logger.info(f"  跳过已处理: {instance_id}")
        return False

    # 获取实例详情
    detail = feishu.get_instance_detail(instance_id)

    # 打印实例状态和详情关键字段（调试用）
    status = detail.get("status", "UNKNOWN")
    logger.info(f"  实例状态: {status}")

    # 解析表单
    form_str = detail.get("form", "")
    fields = parse_form_fields(form_str, feishu._brand_option_map)

    if not fields:
        logger.warning(f"  无法解析表单字段，实例: {instance_id}")
        logger.debug(f"  form 原始: {form_str[:500] if form_str else '(空)'}")
        return False

    # 提取关键字段
    brand = get_field(fields, "品牌", "Brand")
    order_number = get_field(fields, "订单编号", "订单号", "Order")
    course_name = get_field(fields, "课包名称", "课包", "Course")
    payee_name = get_field(fields, "收票方名称", "收票方", "公司名称", "Payee")
    invoice_amount = get_field(fields, "发票金额", "金额", "Amount")

    # 格式化发票金额：飞书返回纯数字（如 5980），模板需要 5,980.00 格式
    try:
        amount_val = float(invoice_amount)
        invoice_amount = f"{amount_val:,.2f}"
    except (ValueError, TypeError):
        pass

    logger.info(f"  品牌: {brand}")
    logger.info(f"  订单编号: {order_number}")
    logger.info(f"  课包名称: {course_name}")
    logger.info(f"  收票方名称: {payee_name}")
    logger.info(f"  发票金额: {invoice_amount}")

    # 校验必填字段
    if not brand or not order_number:
        logger.warning(f"  缺少关键字段 (品牌/订单编号)，跳过")
        return False

    # 判断品牌选择模板
    brand_clean = brand.strip()
    template_map = {
        "Lingostar": os.path.join(config["template_dir"], "Lingostar invoice-开票模板.docx"),
        "PollyEnglish": os.path.join(config["template_dir"], "PollyEnglish invoice-开票模板.docx"),
    }

    template_path = None
    for key, path in template_map.items():
        if key.lower() in brand_clean.lower():
            template_path = path
            break

    if not template_path:
        logger.warning(f"  无法匹配品牌模板: {brand}，跳过")
        return False

    if not os.path.exists(template_path):
        logger.error(f"  模板文件不存在: {template_path}")
        return False

    # 生成日期和序号
    today = datetime.date.today()
    today_str = today.strftime("%Y%m%d")
    months_en = ["Jan", "Feb", "Mar", "Apr", "May", "June",
                 "July", "Aug", "Sep", "Oct", "Nov", "Dec"]
    invoice_date = f"{months_en[today.month - 1]} {today.day}, {today.year}"
    sequence = generate_sequence_number(processed, today_str)

    logger.info(f"  开票日期: {invoice_date}")
    logger.info(f"  序号: {sequence}")

    # 准备占位符替换
    replacements = {
        "{{收票方名称}}": payee_name,
        "{{开票日期}}": invoice_date,
        "{{序号}}": sequence,
        "{{订单编号}}": order_number,
        "{{课包名称}}": course_name,
        "{{发票金额}}": invoice_amount,
    }

    # dry-run 模式：只打印不执行
    if dry_run:
        logger.info(f"  [DRY-RUN] 将使用模板: {template_path}")
        logger.info(f"  [DRY-RUN] 替换: {replacements}")
        # 在 dry-run 模式下也记录，避免重复打印
        processed[instance_id] = {
            "date": today_str,
            "sequence": sequence,
            "order_number": order_number,
            "brand": brand,
            "dry_run": True,
            "processed_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        return True

    # 生成 docx
    docx_output = os.path.join(config["output_dir"], f"{order_number}.docx")
    replace_placeholders_in_docx(template_path, replacements, docx_output)

    # 转换 PDF
    pdf_output = os.path.join(config["output_dir"], f"{order_number}.pdf")
    success = docx_to_pdf(docx_output, pdf_output)
    if not success:
        logger.error(f"  PDF 转换失败，跳过上传")
        return False

    # 上传 PDF 到飞书审批
    file_code, file_url = feishu.upload_file(config["approval_code"], pdf_output)

    # 创建评论并附上 PDF
    comment_content = config.get("comment_text", "已自动生成发票PDF")
    file_size = os.path.getsize(pdf_output)

    tax_open_id = config.get("tax_open_id", "")
    comment_data = feishu.add_comment(
        instance_id,
        comment_content,
        file_url=file_url,
        file_name=f"{order_number}.pdf",
        file_size=file_size,
        user_id=tax_open_id if tax_open_id else None,
    )
    comment_id = comment_data.get("comment_id", "")

    # 记录处理状态
    processed[instance_id] = {
        "date": today_str,
        "sequence": sequence,
        "order_number": order_number,
        "brand": brand,
        "course_name": course_name,
        "payee_name": payee_name,
        "invoice_amount": invoice_amount,
        "pdf_file": f"{order_number}.pdf",
        "file_code": file_code,
        "comment_id": comment_id,
        "processed_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }

    logger.info(f"  ✓ 实例 {instance_id} 处理完成")
    return True


def main():
    parser = argparse.ArgumentParser(description="飞书审批发票开具自动化")
    parser.add_argument("--dry-run", action="store_true", help="只查询不处理")
    parser.add_argument("--verbose", "-v", action="store_true", help="详细日志")
    parser.add_argument("--days", type=int, default=1, help="查询最近多少天的实例（默认7天）")
    parser.add_argument("--limit", type=int, default=0, help="最多处理多少个实例（0=不限制）")
    args = parser.parse_args()

    if args.verbose:
        logging.getLogger().setLevel(logging.DEBUG)

    # 加载配置
    config = load_config()
    logger.info("=" * 60)
    logger.info("飞书审批 - 发票开具自动化")
    logger.info("=" * 60)
    logger.info(f"审批定义 Code: {config['approval_code']}")
    logger.info(f"税务人员 open_id: {config.get('tax_open_id', '(未配置)')}")
    logger.info(f"查询天数: {args.days}")

    # 初始化飞书 API
    feishu = FeishuApproval(
        config["app_id"],
        config["app_secret"],
        config.get("user_id_type", "open_id"),
    )

    # 获取品牌选项映射
    logger.info("获取审批定义（品牌选项映射）...")
    try:
        feishu.build_brand_option_map(config["approval_code"])
    except Exception as e:
        logger.warning(f"获取品牌选项映射失败: {e}")

    # 加载处理记录
    log_file = os.path.join(config["output_dir"], "processed.json")
    processed = load_processed(log_file)
    logger.info(f"已处理记录: {len(processed)} 个")

    # 查询审批实例
    logger.info(f"查询最近 {args.days} 天的审批实例...")
    instance_codes = feishu.list_instance_codes(config["approval_code"], days=args.days)

    if not instance_codes:
        logger.info("没有找到任何审批实例")
        logger.info("提示：请确认飞书应用的数据权限范围是否包含该审批定义")
        return

    # 筛选处于税务人员待审批节点的实例（通过 open_id 匹配）
    tax_open_id = config.get("tax_open_id", "")
    instances_to_process = []

    for code in instance_codes:
        if code in processed:
            logger.debug(f"  跳过已处理: {code}")
            continue

        try:
            detail = feishu.get_instance_detail(code)
        except Exception as e:
            logger.warning(f"  获取详情失败 {code}: {e}")
            continue

        # 通过 open_id 匹配税务人员的待审批任务
        if is_at_tax_node(detail, tax_open_id):
            instances_to_process.append(code)
        else:
            status = detail.get("status", "?")
            logger.debug(f"  {code}: 状态={status}, 不在税务人员待审批节点")

    logger.info(f"待处理实例 (税务人员待审批): {len(instances_to_process)} 个")

    if not instances_to_process:
        logger.info("没有需要处理的实例")
        return

    # 逐个处理
    success_count = 0
    fail_count = 0
    instances_to_run = instances_to_process[:args.limit] if args.limit > 0 else instances_to_process
    for i, instance_id in enumerate(instances_to_run, 1):
        logger.info(f"\n--- 处理实例 {i}/{len(instances_to_run)}: {instance_id} ---")
        try:
            if process_instance(feishu, instance_id, config, processed, dry_run=args.dry_run):
                success_count += 1
                if not args.dry_run:
                    save_processed(log_file, processed)
        except Exception as e:
            fail_count += 1
            logger.error(f"  处理失败: {e}")
            logger.debug(traceback.format_exc())

    # 汇总
    logger.info(f"\n{'=' * 60}")
    logger.info(f"处理完成: 成功 {success_count}, 失败 {fail_count}, 共 {len(instances_to_run)} 个")
    if not args.dry_run:
        save_processed(log_file, processed)
    logger.info("=" * 60)


if __name__ == "__main__":
    main()
