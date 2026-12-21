# -*- coding: utf-8 -*-
"""
智能测试用例生成与管理平台 —— v2 增强版
=====================================================================
说明：本文件为 Testing_Assitant.py 的独立增强副本，原文件未做任何改动。
      所有改造集中在本文件内，可直接替换运行（需 .env 中的 DEEPSEEK_API_KEY）。

相对原版的主要改造（围绕"连接真实登录/注册页"）：
  1. 脚本模板参数化：URL、元素 id、成功/失败关键词均可在界面配置，
     不再硬编码 file:///C:/Users/34711/Desktop/login.html。
  2. 元素定位由"按 input 索引"改为"按 id 精确定位"，与接口文档
     定义的 txtName / txtPwd / btnSubmit（注册 regName/regPwd/confirmPwd/regBtn）对应。
  3. time.sleep 硬等待改为 WebDriverWait 显式等待（等待元素出现/可点击）。
  4. 结果判定由"body 含'成功'"升级为多策略：alert 文本 + 页面关键词
     + URL 跳转，并支持自定义成功/失败关键词。
  5. 失败时自动截图到 files/fail_login_*.png / fail_register_*.png，便于排错。
  6. 恢复"运行脚本"入口：界面上生成后可直接运行，无需手动保存再命令行执行。
  7. 去掉原脚本里对 Excel/WPS 进程的 taskkill（读 Excel 不需要，避免误杀用户进程）。

使用方法：
  pip install gradio openai pandas python-dotenv selenium openpyxl
  在项目根目录创建 .env：DEEPSEEK_API_KEY=你的密钥
  python Testing_Assiant_v2.py
  打开界面 → "接口文档 & 脚本生成（登录/注册）" → 展开"目标站点配置"
  → 填写真实 URL 与元素 id → 先在"登录/注册测试模块"生成用例并保存 Excel
  → 回到本 Tab 生成脚本 → 点击"运行脚本"。
=====================================================================
"""

import gradio as gr
import os
import re
import subprocess
import sys
import time
import queue
import threading
from openai import OpenAI
from dotenv import load_dotenv, find_dotenv
import pandas as pd

# 加载环境变量
load_dotenv(dotenv_path=find_dotenv(usecwd=True))

API_KEY = os.getenv('DEEPSEEK_API_KEY')
if API_KEY is None:
    raise ValueError("未找到 DEEPSEEK_API_KEY，请在项目根目录创建 .env 文件并设置该变量")

client = OpenAI(
    api_key=API_KEY,
    base_url="https://api.deepseek.com"
)

# ★新增：正在运行的脚本进程登记表（key: "login" / "register"），供“停止运行”按钮终止
_RUNNING_PROCS = {}
_PROC_LOCK = threading.Lock()


def read_file_content(file_path, encoding='utf-8'):
    with open(file_path, 'r', encoding='utf-8') as file:
        content = file.read()
    return content


def parse_test_cases(raw_response):
    return raw_response


def generate_test_cases(requirement, output_format_prompt):
    prompt = f"""作为资深测试工程师，请为以下需求生成测试用例：需求：{requirement}
    {output_format_prompt}"""
    try:
        response = client.chat.completions.create(
            model="deepseek-chat",
            messages=[{"role": "user", "content": prompt}],
            temperature=0.3,
            max_tokens=None
        )
        test_cases_content = response.choices[0].message.content
        return parse_test_cases(test_cases_content)
    except Exception as e:
        return f"调用DeepSeek-V3 API时出错：{str(e)}"


def save_test_cases_to_excel(test_cases_markdown, filename="files/testcases.xlsx"):
    try:
        os.makedirs(os.path.dirname(filename), exist_ok=True)
        df = pd.DataFrame({
            '测试用例': [test_cases_markdown],
            '生成时间': [pd.Timestamp.now()]
        })
        df.to_excel(filename, index=False)
        return f"测试用例已保存到：{filename}"
    except Exception as e:
        return f"保存Excel文件时出错：{str(e)}"


def call_ai_to_structured_table(markdown_text):
    prompt = f"""你是一名测试工程专家。请将下面 Markdown 格式的测试用例转换为一个结构化的 Markdown 表格。
表格必须包含以下列，顺序不能错：
| 测试模块 | 测试目标 | 前置条件 | 测试步骤 | 预期结果 |

要求：
1. 每个测试用例占一行。
2. 如果原内容中缺少某个字段的值，请留空（不填文字）。
3. 表格内容使用中文，保持简洁。
4. **只输出表格本身，不要输出任何解释、标题或其他文字。**

待转换的测试用例 Markdown 内容如下：
{markdown_text}
"""
    try:
        response = client.chat.completions.create(
            model="deepseek-chat",
            messages=[
                {"role": "system", "content": "你是专业测试工程师，只输出标准 Markdown 表格，不写多余内容。"},
                {"role": "user", "content": prompt}
            ],
            temperature=0.2,
            max_tokens=4000
        )
        content = response.choices[0].message.content
        return content
    except Exception as e:
        print(f"AI 结构化转换调用失败: {e}")
        return ""


def parse_structured_table(table_text):
    if not table_text:
        return pd.DataFrame(), "AI 未返回有效内容"
    lines = table_text.strip().split('\n')
    rows = []
    header_found = False
    for line in lines:
        line = line.strip()
        if not line.startswith('|'):
            continue
        if re.search(r'\|[\s\-:]+[\|]', line) and '---' in line:
            continue
        cells = [cell.strip() for cell in line.split('|')]
        if cells and cells[0] == '':
            cells = cells[1:]
        if cells and cells[-1] == '':
            cells = cells[:-1]
        if not cells:
            continue
        if not header_found and any(k in cells[0] for k in ['测试模块', '模块']):
            header_found = True
            continue
        if header_found and len(cells) >= 5:
            while len(cells) < 5:
                cells.append('')
            rows.append(cells[:5])
    if not rows:
        return pd.DataFrame(), "未能从 AI 返回中解析出有效表格行"
    columns = ["测试模块", "测试目标", "前置条件", "测试步骤", "预期结果"]
    df = pd.DataFrame(rows, columns=columns)
    df.insert(0, "用例编号", [f"TC_{i+1:03d}" for i in range(len(df))])
    df = df[["用例编号", "测试模块", "测试目标", "前置条件", "测试步骤", "预期结果"]]
    return df, f"成功解析 {len(df)} 条测试用例"


def parse_markdown_to_structured(markdown_text):
    if not markdown_text or markdown_text.startswith("调用DeepSeek"):
        return pd.DataFrame(), "无有效的测试用例内容"
    table_text = call_ai_to_structured_table(markdown_text)
    df, info = parse_structured_table(table_text)
    if df.empty:
        return pd.DataFrame(), f"AI 表格解析失败：{info}"
    return df, info


def save_structured_excel(df, filename="files/structured_testcases.xlsx"):
    try:
        if df.empty:
            return "没有可保存的结构化数据", None
        os.makedirs(os.path.dirname(filename), exist_ok=True)
        df.to_excel(filename, index=False)
        # 返回绝对路径（统一成正斜杠，兼容 Gradio 在 Windows 下的文件路由），
        # 交给 gr.File 渲染成可点击下载/打开的文件卡片
        abs_path = os.path.abspath(filename).replace("\\", "/")
        return f"✅ 已保存：{filename} —— 请在下方文件卡片点击下载/打开", abs_path
    except Exception as e:
        return f"保存结构化Excel时出错：{str(e)}", None


# ================== 登录测试用例生成（5列） ==================
def generate_login_testcases(admname_format, admpwd_format):
    prompt = f"""请根据以下要求生成20个登录功能测试用例：

### 字段格式要求：
- 用户名: {admname_format}
- 密码: {admpwd_format}

### 测试用例要求：
1. 包含5种正常登录场景（使用符合格式要求的测试数据）
2. 包含10种异常登录场景（如格式错误、空值等）
3. 包含5种边界值场景（长度边界、特殊字符等）
4. 以 Markdown 表格形式输出，表头包含：用例ID、场景描述、用户名、密码、预期结果
5. 表格列数固定为5列，不要添加额外列。

请直接输出表格，不要附加任何解释文字。"""
    try:
        response = client.chat.completions.create(
            model="deepseek-chat",
            messages=[
                {"role": "system", "content": "你是一个专业的测试工程师，擅长生成结构化的测试用例表格。"},
                {"role": "user", "content": prompt}
            ],
            temperature=0.6,
            max_tokens=3000
        )
        table_content = response.choices[0].message.content
        if table_content.startswith("```markdown"):
            table_content = table_content[11:]
        if table_content.startswith("```"):
            table_content = table_content[3:]
        if table_content.endswith("```"):
            table_content = table_content[:-3]
        return table_content.strip()
    except Exception as e:
        return f"生成登录测试用例出错：{str(e)}"


def save_login_testcases_to_excel(test_cases_md, filename="files/login_testcases.xlsx"):
    try:
        os.makedirs(os.path.dirname(filename), exist_ok=True)
        lines = test_cases_md.strip().split('\n')
        header_line = None
        for line in lines:
            if '|' in line and any(k in line for k in ['用例ID', '场景描述', '用户名', '密码', '预期结果']):
                header_line = line
                break
        if not header_line:
            return "无法解析表格，请检查生成格式", None
        headers = [h.strip() for h in header_line.split('|') if h.strip()]
        data = []
        start_capture = False
        for line in lines:
            if not start_capture and '|' in line and any(k in line for k in ['用例ID', '场景描述']):
                start_capture = True
                continue
            if start_capture and '|' in line:
                row = [cell.strip() for cell in line.split('|') if cell.strip()]
                if len(row) == len(headers):
                    data.append(row)
        if not data:
            return "未提取到有效数据行", None
        df = pd.DataFrame(data, columns=headers)
        df.to_excel(filename, index=False)
        abs_path = os.path.abspath(filename).replace("\\", "/")
        return f"✅ 登录测试用例已保存：{filename} —— 请在下方卡片点击下载/打开", abs_path
    except Exception as e:
        return f"保存时出错：{str(e)}", None


# ================== 注册测试用例生成（6列，含确认密码） ==================
def generate_register_testcases(regname_format, regpwd_format):
    prompt = f"""请根据以下要求生成20个注册功能测试用例：

### 字段格式要求：
- 用户名: {regname_format}
- 密码: {regpwd_format}
- 确认密码：需与密码一致（正常场景）或不一致（异常场景）

### 测试用例要求：
1. 包含5种正常注册场景（用户名、密码符合格式，确认密码一致）
2. 包含10种异常注册场景：用户名为空/格式错误/长度不符、密码为空/长度不符、确认密码与密码不一致、用户名已存在（假设已存在的用户名：testuser、admin等）
3. 包含5种边界值场景（用户名长度6/16，密码长度6/16，包含特殊字符等）
4. 以 Markdown 表格形式输出，表头包含：用例ID、场景描述、用户名、密码、确认密码、预期结果
5. 表格列数固定为6列，不要添加额外列。

请直接输出表格，不要附加任何解释文字。"""
    try:
        response = client.chat.completions.create(
            model="deepseek-chat",
            messages=[
                {"role": "system", "content": "你是一个专业的测试工程师，擅长生成结构化的测试用例表格。"},
                {"role": "user", "content": prompt}
            ],
            temperature=0.6,
            max_tokens=3000
        )
        table_content = response.choices[0].message.content
        if table_content.startswith("```markdown"):
            table_content = table_content[11:]
        if table_content.startswith("```"):
            table_content = table_content[3:]
        if table_content.endswith("```"):
            table_content = table_content[:-3]
        return table_content.strip()
    except Exception as e:
        return f"生成注册测试用例出错：{str(e)}"


def save_register_testcases_to_excel(test_cases_md, filename="files/register_testcases.xlsx"):
    try:
        os.makedirs(os.path.dirname(filename), exist_ok=True)
        lines = test_cases_md.strip().split('\n')
        header_line = None
        for line in lines:
            if '|' in line and all(k in line for k in ['用例ID', '场景描述', '用户名', '密码', '确认密码', '预期结果']):
                header_line = line
                break
        if not header_line:
            return "无法解析表格，请检查生成格式（需要6列）", None
        headers = [h.strip() for h in header_line.split('|') if h.strip()]
        data = []
        start_capture = False
        for line in lines:
            if not start_capture and '|' in line and '用例ID' in line:
                start_capture = True
                continue
            if start_capture and '|' in line:
                row = [cell.strip() for cell in line.split('|') if cell.strip()]
                if len(row) == len(headers):
                    data.append(row)
        if not data:
            return "未提取到有效数据行", None
        df = pd.DataFrame(data, columns=headers)
        df.to_excel(filename, index=False)
        abs_path = os.path.abspath(filename).replace("\\", "/")
        return f"✅ 注册测试用例已保存：{filename} —— 请在下方卡片点击下载/打开", abs_path
    except Exception as e:
        return f"保存时出错：{str(e)}", None


# ================== 接口文档生成（登录 & 注册） ==================
def generate_login_api_documentation():
    prompt = """请帮我编写一份用户Web项目登录功能的接口文档，要求如下：
1. 页面包含3个元素，用户名：id为txtName，密码：id为txtPwd，登录按钮：id为btnSubmit
2. 定义每个元素的url（建议：用户名校验 /api/check-username，密码校验 /api/check-password，登录提交 /api/login）
3. 严格按照接口文档的规范编写，包含请求方法、参数、响应示例、错误码等。

请输出详细的接口文档（Markdown格式）。"""
    try:
        response = client.chat.completions.create(
            model="deepseek-chat",
            messages=[{"role": "user", "content": prompt}],
            temperature=0.3,
            max_tokens=3000
        )
        return response.choices[0].message.content
    except Exception as e:
        return f"生成登录接口文档时出错：{str(e)}"


def generate_register_api_documentation():
    prompt = """请帮我编写一份用户Web项目注册功能的接口文档，要求如下：
1. 页面包含3个元素：用户名输入框（id="regName"）、密码输入框（id="regPwd"）、确认密码输入框（id="confirmPwd"）、注册按钮（id="regBtn"）。
2. 定义接口URL：用户名校验 /api/check-username-exist，注册提交 /api/register。
3. 注册校验逻辑：用户名不能为空，格式要求字母/数字/下划线，长度6-16位；密码长度6-16位，包含大小写字母和数字；确认密码必须与密码一致。
4. 严格按照接口文档的规范编写，包含请求方法、参数、响应示例、错误码等。

请输出详细的接口文档（Markdown格式）。"""
    try:
        response = client.chat.completions.create(
            model="deepseek-chat",
            messages=[{"role": "user", "content": prompt}],
            temperature=0.3,
            max_tokens=3000
        )
        return response.choices[0].message.content
    except Exception as e:
        return f"生成注册接口文档时出错：{str(e)}"


# ================== 登录 Selenium 脚本生成（★改造：连接真实站点） ==================
def generate_selenium_script_login(test_cases_md, api_doc_md, login_url, uname_id, pwd_id, btn_id,
                                   success_kw, fail_kw):
    """
    生成登录自动化脚本。所有站点相关参数由界面传入，用占位符替换，
    避免模板内 f-string 花括号与外层字符串冲突。
    """
    script_template = '''import time
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

# ====== 目标站点配置（由平台生成，可手动修改） ======
LOGIN_URL  = "__LOGIN_URL__"
UNAME_ID   = "__UNAME_ID__"
PWD_ID     = "__PWD_ID__"
BTN_ID     = "__BTN_ID__"
SUCCESS_KW = "__SUCCESS_KW__"   # 成功关键词，英文逗号分隔
FAIL_KW    = "__FAIL_KW__"      # 失败关键词，英文逗号分隔
EXCEL_PATH = "files/login_testcases.xlsx"
WAIT_TIMEOUT = 10

succ_words = [w.strip() for w in SUCCESS_KW.split(",") if w.strip()]
fail_words = [w.strip() for w in FAIL_KW.split(",") if w.strip()]

df = pd.read_excel(EXCEL_PATH)
df.columns = df.columns.str.strip()
if "实际结果" not in df.columns:
    df["实际结果"] = ""

print("\\n" + "="*96)
print(f"{'用例ID':<10} {'用户名':<22} {'密码':<22} {'实际结果':<32}")
print("-"*96)

for index, row in df.iterrows():
    case_id  = str(row.get("用例ID", ""))
    username = "" if pd.isna(row.get("用户名")) else str(row["用户名"])
    password = "" if pd.isna(row.get("密码")) else str(row["密码"])
    actual = "登录失败"

    driver = webdriver.Edge()
    driver.maximize_window()
    try:
        driver.get(LOGIN_URL)
        wait = WebDriverWait(driver, WAIT_TIMEOUT)

        # 按 id 精确定位（对应接口文档：txtName / txtPwd / btnSubmit）
        name_el = wait.until(EC.presence_of_element_located((By.ID, UNAME_ID)))
        pwd_el  = wait.until(EC.presence_of_element_located((By.ID, PWD_ID)))
        btn_el  = wait.until(EC.element_to_be_clickable((By.ID, BTN_ID)))

        name_el.clear()
        if username:
            name_el.send_keys(username)
        pwd_el.clear()
        if password:
            pwd_el.send_keys(password)
        btn_el.click()
        time.sleep(1)

        # 多策略判定：alert 文本 + 页面关键词 + URL 跳转
        ok = False
        body = ""
        try:
            alert = driver.switch_to.alert
            txt = alert.text
            ok = any(w in txt for w in succ_words) if succ_words else ("成功" in txt)
            alert.accept()
        except Exception:
            pass
        try:
            body = driver.find_element(By.TAG_NAME, "body").text
        except Exception:
            pass
        if succ_words and any(w in body for w in succ_words):
            ok = True
        if fail_words and any(w in body for w in fail_words):
            ok = False
        if driver.current_url.rstrip("/") != LOGIN_URL.rstrip("/") \\
                and not any(w in body for w in fail_words):
            ok = True

        actual = "登录成功" if ok else (body[:40].strip() or "登录失败")
    except Exception as e:
        actual = f"执行异常: {str(e)[:60]}"
        try:
            driver.save_screenshot(f"files/fail_login_{index+1:03d}.png")
        except Exception:
            pass
    finally:
        driver.quit()

    df.at[index, "实际结果"] = actual
    print(f"{case_id:<10} {username:<22} {password:<22} {actual:<32}")

print("="*96)
df.to_excel("login_result.xlsx", index=False)
print(f"\\n测试结果已保存至: login_result.xlsx（失败截图在 files/fail_login_*.png）")
'''
    return (script_template
            .replace("__LOGIN_URL__", login_url.strip() or "http://127.0.0.1:8080/login")
            .replace("__UNAME_ID__", uname_id.strip() or "txtName")
            .replace("__PWD_ID__", pwd_id.strip() or "txtPwd")
            .replace("__BTN_ID__", btn_id.strip() or "btnSubmit")
            .replace("__SUCCESS_KW__", success_kw.strip() or "成功,欢迎")
            .replace("__FAIL_KW__", fail_kw.strip() or "失败,错误,不存在"))


# ================== 注册 Selenium 脚本生成（★改造：连接真实站点） ==================
def generate_selenium_script_register(test_cases_md, api_doc_md, reg_url, uname_id, pwd_id, confirm_id, btn_id,
                                      success_kw, fail_kw):
    script_template = '''import time
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

# ====== 目标站点配置（由平台生成，可手动修改） ======
REG_URL    = "__REG_URL__"
UNAME_ID   = "__UNAME_ID__"
PWD_ID     = "__PWD_ID__"
CONFIRM_ID = "__CONFIRM_ID__"
BTN_ID     = "__BTN_ID__"
SUCCESS_KW = "__SUCCESS_KW__"
FAIL_KW    = "__FAIL_KW__"
EXCEL_PATH = "files/register_testcases.xlsx"
WAIT_TIMEOUT = 10

succ_words = [w.strip() for w in SUCCESS_KW.split(",") if w.strip()]
fail_words = [w.strip() for w in FAIL_KW.split(",") if w.strip()]

df = pd.read_excel(EXCEL_PATH)
df.columns = df.columns.str.strip()
if "实际结果" not in df.columns:
    df["实际结果"] = ""

print("\\n" + "="*104)
print(f"{'用例ID':<10} {'用户名':<18} {'密码':<18} {'确认密码':<18} {'实际结果':<30}")
print("-"*104)

for index, row in df.iterrows():
    case_id  = str(row.get("用例ID", ""))
    username = "" if pd.isna(row.get("用户名")) else str(row["用户名"])
    password = "" if pd.isna(row.get("密码")) else str(row["密码"])
    confirm  = "" if pd.isna(row.get("确认密码")) else str(row["确认密码"])
    actual = "注册失败"

    driver = webdriver.Edge()
    driver.maximize_window()
    try:
        driver.get(REG_URL)
        wait = WebDriverWait(driver, WAIT_TIMEOUT)

        # 按 id 精确定位（对应接口文档：regName / regPwd / confirmPwd / regBtn）
        name_el = wait.until(EC.presence_of_element_located((By.ID, UNAME_ID)))
        pwd_el  = wait.until(EC.presence_of_element_located((By.ID, PWD_ID)))
        cfm_el  = wait.until(EC.presence_of_element_located((By.ID, CONFIRM_ID)))
        btn_el  = wait.until(EC.element_to_be_clickable((By.ID, BTN_ID)))

        name_el.clear()
        if username:
            name_el.send_keys(username)
        pwd_el.clear()
        if password:
            pwd_el.send_keys(password)
        cfm_el.clear()
        if confirm:
            cfm_el.send_keys(confirm)
        btn_el.click()
        time.sleep(1)

        ok = False
        body = ""
        try:
            alert = driver.switch_to.alert
            txt = alert.text
            ok = any(w in txt for w in succ_words) if succ_words else ("成功" in txt)
            alert.accept()
        except Exception:
            pass
        try:
            body = driver.find_element(By.TAG_NAME, "body").text
        except Exception:
            pass
        if succ_words and any(w in body for w in succ_words):
            ok = True
        if fail_words and any(w in body for w in fail_words):
            ok = False
        if driver.current_url.rstrip("/") != REG_URL.rstrip("/") \\
                and not any(w in body for w in fail_words):
            ok = True

        actual = "注册成功" if ok else (body[:40].strip() or "注册失败")
    except Exception as e:
        actual = f"执行异常: {str(e)[:60]}"
        try:
            driver.save_screenshot(f"files/fail_register_{index+1:03d}.png")
        except Exception:
            pass
    finally:
        driver.quit()

    df.at[index, "实际结果"] = actual
    print(f"{case_id:<10} {username:<18} {password:<18} {confirm:<18} {actual:<30}")

print("="*104)
df.to_excel("register_result.xlsx", index=False)
print(f"\\n测试结果已保存至: register_result.xlsx（失败截图在 files/fail_register_*.png）")
'''
    return (script_template
            .replace("__REG_URL__", reg_url.strip() or "http://127.0.0.1:8080/register")
            .replace("__UNAME_ID__", uname_id.strip() or "regName")
            .replace("__PWD_ID__", pwd_id.strip() or "regPwd")
            .replace("__CONFIRM_ID__", confirm_id.strip() or "confirmPwd")
            .replace("__BTN_ID__", btn_id.strip() or "regBtn")
            .replace("__SUCCESS_KW__", success_kw.strip() or "成功,欢迎")
            .replace("__FAIL_KW__", fail_kw.strip() or "失败,错误,已存在"))


def save_selenium_script(script_content, filename="files/selenium_script.py"):
    try:
        os.makedirs(os.path.dirname(filename), exist_ok=True)
        with open(filename, 'w', encoding='utf-8') as f:
            f.write(script_content)
        return f"Selenium脚本已保存到：{filename}"
    except Exception as e:
        return f"保存Selenium脚本时出错：{str(e)}"


# ================== 运行脚本（★改造：支持可调超时 + 界面直接运行） ==================
def run_selenium_script(script_path, timeout=300):
    if not script_path or not os.path.exists(script_path):
        return "错误：脚本文件不存在，请先生成并保存脚本。"
    try:
        result = subprocess.run(
            [sys.executable, script_path],
            capture_output=True,
            text=True,
            timeout=timeout
        )
        output = ""
        if result.stdout and result.stdout.strip():
            output += f"【标准输出】\n{result.stdout}\n"
        if result.stderr and result.stderr.strip():
            output += f"【错误输出】\n{result.stderr}\n"
        if not output.strip():
            # ★无输出时给出完整诊断，不再只说"无输出"
            diag = [
                "⚠ 脚本执行完毕，但没有捕获到任何输出，诊断信息如下：",
                f"  · 退出码(returncode)：{result.returncode}",
                f"  · 脚本文件：{os.path.abspath(script_path)}",
                f"  · 脚本文件存在：{os.path.exists(script_path)}",
                f"  · 使用的解释器：{sys.executable}",
                "",
                "可能原因：",
                "  1. 该窗口运行的是旧版代码（新版会显示 PID 和实时输出）——请在 PyCharm 点 Stop 后重新 Run。",
                "  2. 解释器指向 pythonw（无控制台），stdout 被丢弃——换用 python.exe。",
                "  3. 脚本在导入阶段就静默失败——可在终端手动执行：python " + os.path.abspath(script_path),
            ]
            output = "\n".join(diag)
        return output
    except subprocess.TimeoutExpired:
        return f"错误：脚本执行超时（超过{timeout}秒），请检查页面是否可访问、元素 id 是否正确。"
    except Exception as e:
        return f"运行脚本时出错：{str(e)}"


def save_and_run_script(script_content, script_path, timeout=300):
    """生成后一键运行：先保存再执行（保留旧同步版，供兼容）"""
    if not script_content or not script_content.strip():
        return "请先点击'生成自动化脚本'。"
    save_msg = save_selenium_script(script_content, script_path)
    run_msg = run_selenium_script(script_path, timeout=timeout)
    return f"{save_msg}\n\n{run_msg}"


# ================== ★新增：异步运行 + 停止（不阻塞 Gradio 主线程） ==================
def _terminate_process_tree(proc):
    """终止进程及其所有子进程（含 Selenium 拉起的 Edge），兼容 Windows / POSIX"""
    if proc is None:
        return "没有正在运行的脚本。"
    try:
        if os.name == "nt":
            # /T 连同子进程一起杀，/F 强制；msedgedriver、Edge 都会被清掉
            # 不捕获输出：中文 Windows 的 taskkill 输出为 GBK，text=True 解码会报错
            subprocess.run(["taskkill", "/T", "/F", "/PID", str(proc.pid)],
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=10)
        else:
            proc.terminate()
        return f"已发送停止信号（PID {proc.pid}），脚本及其浏览器子进程将被终止。"
    except Exception as e:
        try:
            proc.kill()
        except Exception:
            pass
        return f"停止时发生异常，已尝试强制结束：{str(e)}"


def run_script_async(script_content, script_path, proc_key, timeout=300):
    """
    生成器函数：保存脚本 → 异步启动 → 逐行推送输出。
    由于是 yield 流式输出，Gradio 主线程不会被占用，
    界面因此不会“Connection lost”，且期间可点“停止运行”中断。
    """
    if not script_content or not script_content.strip():
        yield "请先点击'生成自动化脚本'。"
        return
    if not script_path or not script_path.strip():
        yield "请填写脚本保存路径。"
        return

    save_msg = save_selenium_script(script_content, script_path)
    if not os.path.exists(script_path):
        yield f"{save_msg}\n错误：脚本文件不存在。"
        return

    try:
        # CREATE_NEW_PROCESS_GROUP：让子进程独立成组，taskkill /T 能完整清理浏览器
        creationflags = subprocess.CREATE_NEW_PROCESS_GROUP if os.name == "nt" else 0
        proc = subprocess.Popen(
            [sys.executable, "-u", script_path],
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            bufsize=1,
            creationflags=creationflags
        )
    except Exception as e:
        yield f"{save_msg}\n启动脚本失败：{str(e)}"
        return

    with _PROC_LOCK:
        # 若同 key 有旧进程仍在跑，先杀掉，避免重复
        old = _RUNNING_PROCS.get(proc_key)
        if old is not None and old.poll() is None:
            _terminate_process_tree(old)
        _RUNNING_PROCS[proc_key] = proc

    yield f"{save_msg}\n▶ 脚本已启动（PID {proc.pid}），输出如下：\n" + "-" * 40

    out_lines = []
    q = queue.Queue()

    def _reader():
        try:
            for line in proc.stdout:
                q.put(line.rstrip("\n"))
        except Exception:
            pass
        finally:
            q.put(None)  # 结束哨兵

    threading.Thread(target=_reader, daemon=True).start()

    start = time.time()
    stopped_by_user = False
    while True:
        try:
            line = q.get(timeout=0.5)
        except queue.Empty:
            # 检查是否被用户停止
            with _PROC_LOCK:
                current = _RUNNING_PROCS.get(proc_key)
            if current is not proc:
                stopped_by_user = True
                break
            if time.time() - start > timeout:
                out_lines.append(f"⚠ 已超过 {timeout} 秒，自动终止脚本。")
                _terminate_process_tree(proc)
                break
            continue

        if line is None:  # 输出结束
            break
        out_lines.append(line)
        # 控制输出长度，避免界面文本过长
        yield "\n".join(out_lines[-300:])

    proc.wait()
    with _PROC_LOCK:
        if _RUNNING_PROCS.get(proc_key) is proc:
            _RUNNING_PROCS.pop(proc_key, None)

    tail = "⏹ 脚本已被用户停止。" if stopped_by_user else f"✅ 脚本结束（退出码 {proc.returncode}）。"
    out_lines.append(tail)
    yield "\n".join(out_lines[-300:])


def stop_script(proc_key):
    """停止指定 key 的脚本进程（及其浏览器子进程）"""
    with _PROC_LOCK:
        proc = _RUNNING_PROCS.get(proc_key)
    if proc is None or proc.poll() is not None:
        return "当前没有正在运行的脚本。"
    msg = _terminate_process_tree(proc)
    with _PROC_LOCK:
        if _RUNNING_PROCS.get(proc_key) is proc:
            _RUNNING_PROCS.pop(proc_key, None)
    return "⏹ " + msg


# ================== ★新增：让已保存的脚本可点击打开/下载 ==================
def load_script_file(script_path):
    """返回脚本文件的绝对路径（正斜杠），供 gr.File 渲染成可点击卡片；不存在返回 None"""
    if not script_path or not script_path.strip():
        return None
    p = os.path.abspath(script_path.strip())
    if not os.path.exists(p):
        return None
    return p.replace("\\", "/")


# ================== ★新增：读取并统计脚本运行结果 ==================
def load_run_result(result_path):
    """
    读取 Selenium 脚本写回的结果 Excel，返回：
      (DataFrame 表格, 统计文字, 是否找到文件)
    脚本把结果写到工作目录下的 login_result.xlsx / register_result.xlsx。
    """
    candidates = []
    if result_path:
        candidates.append(result_path)
        candidates.append(os.path.join("files", os.path.basename(result_path)))
    for p in candidates:
        if p and os.path.exists(p):
            try:
                df = pd.read_excel(p, dtype=str).fillna("")
                total = len(df)
                passed = failed = other = 0
                if "实际结果" in df.columns:
                    for v in df["实际结果"]:
                        s = str(v)
                        if not s.strip():
                            other += 1
                        elif any(w in s for w in ["成功", "欢迎"]):
                            passed += 1
                        elif any(w in s for w in ["失败", "错误", "异常", "不存在", "不一致", "不能为空", "不符"]):
                            failed += 1
                        else:
                            other += 1
                stat = (f"📊 共 {total} 条 | 成功(符合预期) {passed} 条 | "
                        f"失败(拦截/不符预期) {failed} 条 | 其他 {other} 条\n"
                        f"数据来源：{os.path.abspath(p)}\n"
                        f"说明：'成功'指用例得到预期的成功结果；'失败'多指系统正确拦截了异常输入，"
                        f"需结合预期结果判断用例是否真正通过。")
                return df, stat, True
            except Exception as e:
                return pd.DataFrame(), f"读取结果文件出错：{str(e)}", False
    return pd.DataFrame(), "暂无运行结果。请先运行脚本（脚本会把每条用例的实际结果写入结果 Excel）。", False


def process_requirement(file_path, excel_path, output_format_prompt):
    if not file_path:
        return "", "请先选择文件", "请先选择文件", "", pd.DataFrame()
    requirement_content = read_file_content(file_path)
    test_cases = generate_test_cases(requirement_content, output_format_prompt)
    save_result = save_test_cases_to_excel(test_cases, excel_path)
    structured_df, parse_info = parse_markdown_to_structured(test_cases)
    structured_preview = structured_df.to_string(index=False) if not structured_df.empty else parse_info
    return requirement_content, test_cases, save_result, structured_preview, structured_df


def generate_and_display(file_path, excel_path, output_format_prompt):
    if not file_path:
        return "", "请先选择文件", "请先选择文件", "", pd.DataFrame()
    content, test_cases, save_status, structured_preview, structured_df = process_requirement(
        file_path, excel_path, output_format_prompt
    )
    if test_cases.startswith("请先正确读取文件内容"):
        return content, test_cases, "生成失败：请先正确读取文件内容", "", pd.DataFrame()
    return content, test_cases, f"✅生成完成！\n{save_status}", structured_preview, structured_df


def save_edited_script(script_content, script_path):
    if not script_content:
        return "无内容可保存"
    try:
        os.makedirs(os.path.dirname(script_path), exist_ok=True)
        with open(script_path, 'w', encoding='utf-8') as f:
            f.write(script_content)
        return f"✅ 修改后的脚本已保存到：{script_path}"
    except Exception as e:
        return f"保存失败：{str(e)}"


# ================== Gradio 界面 ==================
with gr.Blocks(title="智能测试用例生成与管理平台 v2") as demo:
    gr.Markdown("# 智能测试用例生成与管理平台（v2 增强版）")
    gr.Markdown("支持需求文档生成用例、登录/注册专项用例、接口文档生成，以及**连接真实站点**的自动化脚本生成与运行。")

    with gr.Tabs():
        # ---------- Tab 1：基于需求文档生成测试用例 ----------
        with gr.TabItem("📄 基于需求文档生成测试用例"):
            with gr.Row():
                with gr.Column(scale=1):
                    file_upload = gr.File(label="选择需求文件", file_types=[".txt", ".md", ".text"], type="filepath")
                    read_file_btn = gr.Button("读取文件内容", variant="primary")
                    file_content_display = gr.Textbox(label="文件内容", lines=30)
                with gr.Column(scale=1):
                    excel_path_input = gr.Textbox(label="Excel保存路径", value="files/testcases.xlsx", lines=1)
                    output_format_input = gr.Textbox(
                        label="测试用例要求及格式", lines=6,
                        value="输出格式：1.测试目标：... 2.前置条件：... 3.测试步骤：... 4.预期结果：..."
                    )
                    generate_btn = gr.Button("生成测试用例", variant="secondary")
                    test_cases_output = gr.Textbox(label="生成的测试用例(Markdown)", lines=15, interactive=False)
                    result_info = gr.Textbox(label="操作状态", interactive=False, lines=2)
            with gr.Row():
                with gr.Column(scale=1):
                    structured_preview = gr.Textbox(label="结构化预览", lines=10, interactive=False)
                    structured_excel_path = gr.Textbox(label="结构化Excel保存路径", value="files/structured_testcases.xlsx", lines=1)
                    save_structured_btn = gr.Button("保存结构化Excel", variant="primary")
                    structured_save_info = gr.Textbox(label="保存状态", interactive=False, lines=1)
                    structured_download = gr.File(label="📥 点击下载结构化Excel", interactive=False)
                    structured_df_state = gr.State(value=pd.DataFrame())

        # ---------- Tab 2：登录/注册测试模块 ----------
        with gr.TabItem("🔐 登录/注册测试模块"):
            with gr.Row():
                with gr.Column(scale=1):
                    gr.Markdown("## 登录测试用例生成（5列）")
                    admname_format = gr.Textbox(
                        label="用户名格式要求",
                        value="不能为空，由大小写字母或数字及下划线组成，长度6-16位",
                        lines=2
                    )
                    admpwd_format = gr.Textbox(
                        label="密码格式要求",
                        value="不能为空，长度在6-16位之间，包含大小写字母和数字",
                        lines=2
                    )
                    gen_login_btn = gr.Button("生成20个登录测试用例", variant="primary")
                    login_testcases_output = gr.Textbox(label="登录测试用例（Markdown表格）", lines=16, interactive=False)
                    login_testcase_excel_path = gr.Textbox(label="登录用例Excel路径", value="files/login_testcases.xlsx", lines=1)
                    with gr.Row():
                        save_login_excel_btn = gr.Button("保存登录用例到Excel", variant="secondary")
                        login_save_info = gr.Textbox(label="保存状态", interactive=False, lines=1)
                    login_download = gr.File(label="📥 点击下载登录用例Excel", interactive=False)
                with gr.Column(scale=1):
                    gr.Markdown("## 注册测试用例生成（6列，含确认密码）")
                    regname_format = gr.Textbox(
                        label="用户名格式要求",
                        value="不能为空，由大小写字母或数字及下划线组成，长度6-16位",
                        lines=2
                    )
                    regpwd_format = gr.Textbox(
                        label="密码格式要求",
                        value="不能为空，长度在6-16位之间，包含大小写字母和数字",
                        lines=2
                    )
                    gen_register_btn = gr.Button("生成20个注册测试用例", variant="primary")
                    register_testcases_output = gr.Textbox(label="注册测试用例（Markdown表格）", lines=16, interactive=False)
                    register_testcase_excel_path = gr.Textbox(label="注册用例Excel路径", value="files/register_testcases.xlsx", lines=1)
                    with gr.Row():
                        save_register_excel_btn = gr.Button("保存注册用例到Excel", variant="secondary")
                        register_save_info = gr.Textbox(label="保存状态", interactive=False, lines=1)
                    register_download = gr.File(label="📥 点击下载注册用例Excel", interactive=False)

        # ---------- Tab 3：接口文档 & 脚本生成 ----------
        with gr.TabItem("📚 接口文档 & 脚本生成（连接真实站点）"):
            gr.Markdown("> 使用顺序：先在 Tab2 生成并保存用例 Excel → 回到本 Tab 配置真实站点 → 生成脚本 → 运行脚本。")
            with gr.Row():
                # 左侧：登录
                with gr.Column(scale=1):
                    gr.Markdown("## 登录功能")
                    gen_login_api_btn = gr.Button("生成登录接口文档", variant="primary")
                    login_api_output = gr.Textbox(label="登录接口文档（可编辑）", lines=8, interactive=True)

                    with gr.Accordion("⚙ 目标站点配置（连接真实登录页）", open=True):
                        login_url_input = gr.Textbox(label="登录页 URL", value="http://127.0.0.1:8080/login", lines=1)
                        with gr.Row():
                            login_uname_id = gr.Textbox(label="用户名框 id", value="txtName", lines=1)
                            login_pwd_id = gr.Textbox(label="密码框 id", value="txtPwd", lines=1)
                        login_btn_id = gr.Textbox(label="登录按钮 id", value="btnSubmit", lines=1)
                        login_success_kw = gr.Textbox(label="成功关键词(逗号分隔)", value="成功,欢迎", lines=1)
                        login_fail_kw = gr.Textbox(label="失败关键词(逗号分隔)", value="失败,错误,不存在", lines=1)

                    gen_login_script_btn = gr.Button("🔗 生成登录自动化脚本", variant="primary")
                    login_script_output = gr.Textbox(label="登录脚本（可编辑）", lines=10, interactive=True)
                    login_script_save_path = gr.Textbox(label="登录脚本保存路径", value="files/login_auto.py", lines=1)
                    view_login_script_btn = gr.Button("📄 打开/下载已保存的登录脚本", variant="secondary")
                    login_script_file = gr.File(label="点击下载登录脚本（.py）", interactive=False)
                    with gr.Row():
                        save_login_script_btn = gr.Button("保存登录脚本", variant="secondary")
                        run_login_script_btn = gr.Button("▶ 运行登录脚本", variant="stop")
                        stop_login_script_btn = gr.Button("⏹ 停止运行", variant="secondary")
                    login_script_status = gr.Textbox(label="运行输出", interactive=False, lines=10)
                    view_login_result_btn = gr.Button("📊 查看运行结果", variant="secondary")
                    login_result_stat = gr.Textbox(label="结果统计", interactive=False, lines=3)
                    login_result_table = gr.Dataframe(label="运行结果明细（每条用例的实际结果）", interactive=False, wrap=True)

                # 右侧：注册
                with gr.Column(scale=1):
                    gr.Markdown("## 注册功能（含确认密码）")
                    gen_register_api_btn = gr.Button("生成注册接口文档", variant="primary")
                    register_api_output = gr.Textbox(label="注册接口文档（可编辑）", lines=8, interactive=True)

                    with gr.Accordion("⚙ 目标站点配置（连接真实注册页）", open=True):
                        reg_url_input = gr.Textbox(label="注册页 URL", value="http://127.0.0.1:8080/register", lines=1)
                        with gr.Row():
                            reg_uname_id = gr.Textbox(label="用户名框 id", value="regName", lines=1)
                            reg_pwd_id = gr.Textbox(label="密码框 id", value="regPwd", lines=1)
                        with gr.Row():
                            reg_confirm_id = gr.Textbox(label="确认密码框 id", value="confirmPwd", lines=1)
                            reg_btn_id = gr.Textbox(label="注册按钮 id", value="regBtn", lines=1)
                        reg_success_kw = gr.Textbox(label="成功关键词(逗号分隔)", value="成功,欢迎", lines=1)
                        reg_fail_kw = gr.Textbox(label="失败关键词(逗号分隔)", value="失败,错误,已存在", lines=1)

                    gen_register_script_btn = gr.Button("🔗 生成注册自动化脚本", variant="primary")
                    register_script_output = gr.Textbox(label="注册脚本（可编辑）", lines=10, interactive=True)
                    register_script_save_path = gr.Textbox(label="注册脚本保存路径", value="files/register_auto.py", lines=1)
                    view_register_script_btn = gr.Button("📄 打开/下载已保存的注册脚本", variant="secondary")
                    register_script_file = gr.File(label="点击下载注册脚本（.py）", interactive=False)
                    with gr.Row():
                        save_register_script_btn = gr.Button("保存注册脚本", variant="secondary")
                        run_register_script_btn = gr.Button("▶ 运行注册脚本", variant="stop")
                        stop_register_script_btn = gr.Button("⏹ 停止运行", variant="secondary")
                    register_script_status = gr.Textbox(label="运行输出", interactive=False, lines=10)
                    view_register_result_btn = gr.Button("📊 查看运行结果", variant="secondary")
                    register_result_stat = gr.Textbox(label="结果统计", interactive=False, lines=3)
                    register_result_table = gr.Dataframe(label="运行结果明细（每条用例的实际结果）", interactive=False, wrap=True)

    # ================== 事件绑定 ==================
    # Tab1
    read_file_btn.click(fn=read_file_content, inputs=file_upload, outputs=file_content_display)
    generate_btn.click(
        fn=generate_and_display,
        inputs=[file_upload, excel_path_input, output_format_input],
        outputs=[file_content_display, test_cases_output, result_info, structured_preview, structured_df_state]
    )
    save_structured_btn.click(
        fn=save_structured_excel,
        inputs=[structured_df_state, structured_excel_path],
        outputs=[structured_save_info, structured_download]
    )

    # Tab2
    gen_login_btn.click(fn=generate_login_testcases, inputs=[admname_format, admpwd_format], outputs=login_testcases_output)
    save_login_excel_btn.click(
        fn=lambda md, path: save_login_testcases_to_excel(md, path),
        inputs=[login_testcases_output, login_testcase_excel_path],
        outputs=[login_save_info, login_download]
    )
    gen_register_btn.click(fn=generate_register_testcases, inputs=[regname_format, regpwd_format], outputs=register_testcases_output)
    save_register_excel_btn.click(
        fn=lambda md, path: save_register_testcases_to_excel(md, path),
        inputs=[register_testcases_output, register_testcase_excel_path],
        outputs=[register_save_info, register_download]
    )

    # Tab3 - 接口文档
    gen_login_api_btn.click(fn=generate_login_api_documentation, inputs=[], outputs=login_api_output)
    gen_register_api_btn.click(fn=generate_register_api_documentation, inputs=[], outputs=register_api_output)

    # Tab3 - 脚本生成（★改造：传入站点配置）
    gen_login_script_btn.click(
        fn=generate_selenium_script_login,
        inputs=[login_testcases_output, login_api_output, login_url_input,
                login_uname_id, login_pwd_id, login_btn_id, login_success_kw, login_fail_kw],
        outputs=login_script_output
    )
    gen_register_script_btn.click(
        fn=generate_selenium_script_register,
        inputs=[register_testcases_output, register_api_output, reg_url_input,
                reg_uname_id, reg_pwd_id, reg_confirm_id, reg_btn_id, reg_success_kw, reg_fail_kw],
        outputs=register_script_output
    )

    # Tab3 - 保存与运行（★运行改为异步流式，支持停止）
    login_save_evt = save_login_script_btn.click(fn=save_selenium_script, inputs=[login_script_output, login_script_save_path], outputs=login_script_status)
    # ★脚本文件：保存后自动刷新卡片 + 手动打开
    login_save_evt.then(fn=load_script_file, inputs=[login_script_save_path], outputs=login_script_file)
    view_login_script_btn.click(fn=load_script_file, inputs=[login_script_save_path], outputs=login_script_file)
    # ★运行结果：手动查看 + 运行结束后自动刷新
    login_run_evt = run_login_script_btn.click(
        fn=lambda content, path: run_script_async(content, path, "login"),
        inputs=[login_script_output, login_script_save_path],
        outputs=login_script_status
    )
    login_run_evt.then(
        fn=lambda: load_run_result("login_result.xlsx"),
        inputs=[], outputs=[login_result_table, login_result_stat]
    )
    view_login_result_btn.click(
        fn=lambda: load_run_result("login_result.xlsx"),
        inputs=[], outputs=[login_result_table, login_result_stat]
    )

    register_save_evt = save_register_script_btn.click(fn=save_selenium_script, inputs=[register_script_output, register_script_save_path], outputs=register_script_status)
    # ★脚本文件：保存后自动刷新卡片 + 手动打开
    register_save_evt.then(fn=load_script_file, inputs=[register_script_save_path], outputs=register_script_file)
    view_register_script_btn.click(fn=load_script_file, inputs=[register_script_save_path], outputs=register_script_file)
    register_run_evt = run_register_script_btn.click(
        fn=lambda content, path: run_script_async(content, path, "register"),
        inputs=[register_script_output, register_script_save_path],
        outputs=register_script_status
    )
    register_run_evt.then(
        fn=lambda: load_run_result("register_result.xlsx"),
        inputs=[], outputs=[register_result_table, register_result_stat]
    )
    view_register_result_btn.click(
        fn=lambda: load_run_result("register_result.xlsx"),
        inputs=[], outputs=[register_result_table, register_result_stat]
    )
    stop_register_script_btn.click(fn=lambda: stop_script("register"), inputs=[], outputs=register_script_status)


if __name__ == '__main__':
    os.makedirs("files", exist_ok=True)
    try:
        # 允许 gr.File 直接访问 files/ 目录下生成的 Excel
        demo.launch(allowed_paths=[os.path.abspath("files")])
    except TypeError:
        # 兼容旧版 Gradio（launch 无 allowed_paths 参数）
        demo.launch()
