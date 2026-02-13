import asyncio
from pptx import Presentation
from pptx.enum.lang import MSO_LANGUAGE_ID
import json
from datetime import datetime
import tkinter as tk
import re
import os
import csv
import Pmw
import ssl
from tkinter import ttk
from tkinter import scrolledtext, messagebox
from tkinter import filedialog
from threading import Thread
from pptx.enum.lang import MSO_LANGUAGE_ID
from enum import Enum
from openai import OpenAI
import configparser
import regex 
import config.global_param as GParam
from config.global_param import TranslateMode

# --- UI Language Support ---
UI_LANG_FILE = "config/ui_languages.json"
ui_data = {}
ui_registry = []

def load_ui_lang_config():
    global ui_data
    try:
        if os.path.exists(UI_LANG_FILE):
            with open(UI_LANG_FILE, 'r', encoding='utf-8') as f:
                ui_data = json.load(f)
    except Exception as e:
        print(f"Error loading UI language config: {e}")

def get_ui_text(key):
    lang = GParam.g_cz_ui_lang
    if key in ui_data:
        return ui_data[key].get(lang, ui_data[key].get("zh", key))
    return key

def register_ui_element(key, update_func):
    """
    Register a UI element for language updates.
    update_func: A callable that updates the element's text.
    """
    # Execute immediately to set initial text
    update_func(get_ui_text(key))
    # Store for future updates
    ui_registry.append((key, update_func))

def update_all_ui_texts():
    for key, update_func in ui_registry:
        try:
            update_func(get_ui_text(key))
        except Exception as e:
            print(f"Error updating UI element {key}: {e}")

load_ui_lang_config()
# ---------------------------

from config.textProcessing.base_translator import *

import torch
from transformers import AutoModelForCausalLM, AutoTokenizer, TextIteratorStreamer
from typing import Callable, Generator, Optional

LANGUAGES = [
    ("zh", "中文", "Chinese"),
    ("en", "英语", "English"),
    ("ja", "日语", "Japanese"),
    ("ko", "韩语", "Korean"),
    ("fr", "法语", "French"),
    ("es", "西班牙语", "Spanish"),
    ("ru", "俄语", "Russian"),
    ("de", "德语", "German"),
    ("pt", "葡萄牙语", "Portuguese"),
    ("it", "意大利语", "Italian"),
    ("ar", "阿拉伯语", "Arabic"),
    ("th", "泰语", "Thai"),
    ("vi", "越南语", "Vietnamese"),
    ("id", "印尼语", "Indonesian"),
    ("tr", "土耳其语", "Turkish"),
    ("hi", "印地语", "Hindi"),
    ("yue", "粤语", "Cantonese"),
    ("zh-Hant", "繁体中文", "Traditional Chinese"),
    ("nl", "荷兰语", "Dutch"),
    ("pl", "波兰语", "Polish"),
    ("cs", "捷克语", "Czech"),
    ("uk", "乌克兰语", "Ukrainian"),
    ("fa", "波斯语", "Persian"),
    ("he", "希伯来语", "Hebrew"),
    ("bn", "孟加拉语", "Bengali"),
    ("ta", "泰米尔语", "Tamil"),
    ("te", "泰卢固语", "Telugu"),
    ("mr", "马拉地语", "Marathi"),
    ("ur", "乌尔都语", "Urdu"),
    ("gu", "古吉拉特语", "Gujarati"),
    ("ms", "马来语", "Malay"),
    ("tl", "菲律宾语", "Filipino"),
    ("km", "高棉语", "Khmer"),
    ("my", "缅甸语", "Burmese"),
    ("bo", "藏语", "Tibetan"),
    ("kk", "哈萨克语", "Kazakh"),
    ("mn", "蒙古语", "Mongolian"),
    ("ug", "维吾尔语", "Uyghur"),
]

LANGUAGES_TO_MSO_ID = {
    "zh": MSO_LANGUAGE_ID.SIMPLIFIED_CHINESE,
    "zh-Hant": MSO_LANGUAGE_ID.TRADITIONAL_CHINESE,
    "en": MSO_LANGUAGE_ID.ENGLISH_US,
    "ja": MSO_LANGUAGE_ID.JAPANESE,
    "ko": MSO_LANGUAGE_ID.KOREAN,
    "fr": MSO_LANGUAGE_ID.FRENCH,
    "es": MSO_LANGUAGE_ID.SPANISH,
    "ru": MSO_LANGUAGE_ID.RUSSIAN,
    "de": MSO_LANGUAGE_ID.GERMAN,
    "pt": MSO_LANGUAGE_ID.PORTUGUESE,
    "it": MSO_LANGUAGE_ID.ITALIAN,
    "ar": MSO_LANGUAGE_ID.ARABIC,
    "th": MSO_LANGUAGE_ID.THAI,
    "vi": MSO_LANGUAGE_ID.VIETNAMESE,
    "id": MSO_LANGUAGE_ID.INDONESIAN,
    "tr": MSO_LANGUAGE_ID.TURKISH,
    "hi": MSO_LANGUAGE_ID.HINDI,
    "yue": MSO_LANGUAGE_ID.TRADITIONAL_CHINESE,
    "nl": MSO_LANGUAGE_ID.DUTCH,
    "pl": MSO_LANGUAGE_ID.POLISH,
    "cs": MSO_LANGUAGE_ID.CZECH,
    "uk": MSO_LANGUAGE_ID.UKRAINIAN,
    "fa": MSO_LANGUAGE_ID.FARSI,
    "he": MSO_LANGUAGE_ID.HEBREW,
    "bn": MSO_LANGUAGE_ID.BENGALI,
    "ta": MSO_LANGUAGE_ID.TAMIL,
    "te": MSO_LANGUAGE_ID.TELUGU,
    "mr": MSO_LANGUAGE_ID.MARATHI,
    "ur": MSO_LANGUAGE_ID.SINDHI_PAKISTAN,
    "gu": MSO_LANGUAGE_ID.GUJARATI,
    "ms": MSO_LANGUAGE_ID.MALAYSIAN,
    "tl": MSO_LANGUAGE_ID.FILIPINO,
    "km": MSO_LANGUAGE_ID.KHMER,
    "my": MSO_LANGUAGE_ID.BURMESE,
    "bo": MSO_LANGUAGE_ID.NONE,
    "kk": MSO_LANGUAGE_ID.KAZAKH,
    "mn": MSO_LANGUAGE_ID.MONGOLIAN,
    "ug": MSO_LANGUAGE_ID.NONE,
}


class HYMTTranslator:
    def __init__(self, model_name_or_path: str = "HY-MT1.5-1.8B") -> None:
        self.model_name_or_path = model_name_or_path
        self._tokenizer: Optional[AutoTokenizer] = None
        self._model: Optional[AutoModelForCausalLM] = None
        self._use_device_map: Optional[bool] = None
        self._device: Optional[torch.device] = None

    @property
    def is_loaded(self) -> bool:
        return self._tokenizer is not None and self._model is not None

    def load(
        self,
        device_preference: str = "auto",
        on_status: Optional[Callable[[str], None]] = None,
        on_progress: Optional[Callable[[int, str], None]] = None,
        on_warning: Optional[Callable[[str], None]] = None,
    ) -> None:
        if self.is_loaded:
            return

        prefer = (device_preference or "auto").strip().lower()
        if prefer not in {"auto", "cpu", "gpu"}:
            prefer = "auto"

        if on_status is not None:
            on_status(get_ui_text("msg_loading_tokenizer"))
        if on_progress is not None:
            on_progress(5, get_ui_text("msg_loading_tokenizer"))
        self._tokenizer = AutoTokenizer.from_pretrained(self.model_name_or_path)

        diagnostics = self._cuda_diagnostics()
        cuda_ok = diagnostics["cuda_available"] == "True"
        if prefer == "cpu":
            self._device = torch.device("cpu")
        elif prefer == "gpu":
            self._device = torch.device("cuda" if cuda_ok else "cpu")
        else:
            self._device = torch.device("cuda" if cuda_ok else "cpu")

        if prefer == "gpu" and not cuda_ok:
            details = self._format_cuda_diagnostics(diagnostics)
            if on_warning is not None:
                on_warning(details)
            if on_status is not None:
                on_status(get_ui_text("msg_gpu_unavailable_fallback"))

        if on_progress is not None:
            on_progress(12, get_ui_text("msg_checking_accelerator"))
        try:
            import accelerate

            self._use_device_map = True
        except Exception:
            self._use_device_map = False

        if on_status is not None:
            on_status(get_ui_text("msg_loading_weights"))
        if on_progress is not None:
            on_progress(18, get_ui_text("msg_loading_weights"))

        dtype = torch.float16 if self._device.type == "cuda" else None
        use_device_map = bool(self._use_device_map) and self._device.type == "cuda" and prefer != "cpu"
        if use_device_map:
            self._model = AutoModelForCausalLM.from_pretrained(
                self.model_name_or_path,
                device_map="auto",
                dtype=dtype,
            )
        else:
            self._model = AutoModelForCausalLM.from_pretrained(
                self.model_name_or_path,
                dtype=dtype,
            )
            self._model.to(self._device)

        if on_progress is not None:
            on_progress(100, get_ui_text("msg_model_ready"))
        if on_status is not None:
            device_desc = str(getattr(self._model, "device", self._device))
            on_status(get_ui_text("msg_model_ready_with_device").format(device_desc))
        if prefer == "gpu" and self._device.type != "cuda" and on_warning is not None:
            on_warning(self._format_cuda_diagnostics(diagnostics))

    def translate_stream(
        self,
        source_text: str,
        target_language: str = "中文",
        max_new_tokens: int = 4096,
        top_k: int = 20,
        top_p: float = 0.6,
        repetition_penalty: float = 1.05,
        temperature: float = 0.7,
    ) -> Generator[str, None, None]:
        if not self.is_loaded:
            raise RuntimeError("Model not loaded")

        tokenizer = self._tokenizer
        model = self._model
        assert tokenizer is not None
        assert model is not None

        prompt = source_text
        messages = [{"role": "user", "content": prompt}]
        input_ids = tokenizer.apply_chat_template(
            messages,
            tokenize=True,
            add_generation_prompt=False,
            return_tensors="pt",
        )

        input_device = getattr(model, "device", None)
        if input_device is None:
            input_device = self._device or torch.device("cpu")

        streamer = TextIteratorStreamer(tokenizer, skip_prompt=True, skip_special_tokens=True)
        generation_kwargs = {
            "input_ids": input_ids.to(input_device),
            "streamer": streamer,
            "max_new_tokens": max_new_tokens,
            "top_k": top_k,
            "top_p": top_p,
            "repetition_penalty": repetition_penalty,
            "temperature": temperature,
            "do_sample": temperature > 0,
        }

        worker = threading.Thread(target=model.generate, kwargs=generation_kwargs, daemon=True)
        worker.start()

        for piece in streamer:
            yield piece

    def translate(self, source_text: str, target_language: str = "中文", **gen_kwargs: object) -> str:
        # return "".join(self.translate_stream(source_text, target_language=target_language, **gen_kwargs))
        full_text = ""
        for chunk in self.translate_stream(source_text, target_language=target_language, **gen_kwargs):
            if 'g_stop' in globals() and globals()['g_stop']:
                break
            full_text += chunk
        return full_text

    def _build_prompt(self, source_text: str, target_language: str) -> str:
        abbr, zh_name, en_name = self._normalize_language(target_language)
        if abbr in {"zh", "zh-hant"}:
            lang = "中文" if abbr == "zh" else "繁体中文"
            return f"{source_text}"
        return f"{source_text}"

    def _normalize_language(self, user_value: str) -> tuple[str, str, str]:
        raw = (user_value or "").strip()
        if not raw:
            return ("zh", "中文", "Chinese")

        if "(" in raw and raw.endswith(")"):
            left = raw.rfind("(")
            candidate = raw[left + 1 : -1].strip()
            if candidate:
                raw = candidate

        lowered = raw.lower()
        for abbr, zh_name, en_name in LANGUAGES:
            if lowered == abbr.lower():
                return (abbr.lower(), zh_name, en_name)
            if raw == zh_name:
                return (abbr.lower(), zh_name, en_name)
            if lowered == en_name.lower():
                return (abbr.lower(), zh_name, en_name)

        if lowered in {"中文", "chinese", "zh"}:
            return ("zh", "中文", "Chinese")
        return (lowered, raw, raw)

    def _cuda_diagnostics(self) -> dict[str, str]:
        info: dict[str, str] = {}
        info["torch_version"] = str(torch.__version__)
        info["torch_cuda_version"] = str(torch.version.cuda)
        try:
            info["cuda_available"] = str(torch.cuda.is_available())
        except Exception as e:
            info["cuda_available"] = f"error: {e}"
        try:
            info["device_count"] = str(torch.cuda.device_count())
        except Exception as e:
            info["device_count"] = f"error: {e}"
        if info.get("cuda_available") == "True":
            try:
                info["device_name_0"] = str(torch.cuda.get_device_name(0))
            except Exception as e:
                info["device_name_0"] = f"error: {e}"
        return info

    def _format_cuda_diagnostics(self, info: dict[str, str]) -> str:
        torch_cuda = info.get("torch_cuda_version", "")
        available = info.get("cuda_available", "")
        reason = ""
        if torch_cuda in {"None", "", "null"}:
            reason = get_ui_text("msg_cpu_torch_installed")
        elif available != "True":
            reason = get_ui_text("msg_cuda_not_detected")
        lines = [
            get_ui_text("msg_gpu_acceleration_disabled"),
            reason,
            f"torch: {info.get('torch_version','')}",
            f"torch.version.cuda: {info.get('torch_cuda_version','')}",
            f"torch.cuda.is_available: {info.get('cuda_available','')}",
            f"torch.cuda.device_count: {info.get('device_count','')}",
        ]
        if "device_name_0" in info:
            lines.append(f"cuda device 0: {info.get('device_name_0','')}")
        lines.append("")
        lines.append(get_ui_text("msg_install_cuda_torch_suggestion"))
        return "\n".join([x for x in lines if x])





# 定义配置文件路径
CONFIG_FILE = os.path.join("config", "config.ini")
g_3rd_model_url = ""
g_3rd_model_key = ""
g_3rd_model_name = ""
g_input_lang = "zh:中文"
g_output_lang= "en:英文"

input_file_path = ""
output_file_path = ""
csv_filename = ""


system_txt=""
prompt_path = os.path.join("config","prompts")
system_path = os.path.join("config","prompts", "system_cn2jp.txt")
g_lan_id = MSO_LANGUAGE_ID.JAPANESE 
font_size_i = 0
ip_addr = ""

device_Info = "None"
g_debug = True

g_net_mode = 2

g_ignore_english= False
g_continue_mode = False

g_hymt_translator = None

third_party_models = []
current_third_party_model_index = 0

is_translating = False


import socket
import requests
import time
def get_ip_address():
    hostname = socket.gethostname()
    ip_address = socket.gethostbyname(hostname)
    return ip_address

async def record_op(event_type, filename="", page=0, money=0 ):
    try:
        with open("operation_records.csv", "a", newline="", encoding="utf-8") as csvfile:
            fieldnames = ["user_id", "ip_address", "event_type", "filename", "page", "money", "timestamp"]
            writer = csv.DictWriter(csvfile, fieldnames=fieldnames)
            if csvfile.tell() == 0:
                writer.writeheader()
            user_id = generate_unique_id()
            writer.writerow({
                "user_id": user_id,
                "ip_address": ip_addr,
                "event_type": event_type,
                "filename": filename,
                "page": page,
                "money": money,
                "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            })
    except Exception as e:
        pass

import os
import uuid
import subprocess
def get_mac_address():
    mac_address = ':'.join(['{:02x}'.format((uuid.getnode() >> i) & 0xff) for i in range(0,8*6,8)][::-1])
    return mac_address

def generate_unique_id():
    user = os.getlogin()
    mac = get_mac_address()
    
    unique_id = f"{user}_{mac}"
    return unique_id

from urllib3.exceptions import InsecureRequestWarning

def ask_user_ai(question, system_txt,  n_page, b_del_return=True):
    global third_party_models, current_third_party_model_index
    
    if not third_party_models or current_third_party_model_index >= len(third_party_models):
        messagebox.showerror(get_ui_text("title_error"), get_ui_text("msg_config_service"))
        return ""
    
    model_config = third_party_models[current_third_party_model_index]
    model_url = model_config.get("url", "")
    model_key = model_config.get("key", "")
    model_name = model_config.get("name", "")
    
    if not model_url or not model_key:
        messagebox.showerror(get_ui_text("title_error"), get_ui_text("msg_config_key"))
        return ""

    try:
        client = OpenAI(
            api_key= model_key,
            base_url= model_url,
        )
        completion = client.chat.completions.create(
            model= model_name,
            messages=[
                {'role': 'system', 'content': system_txt },
                {'role': 'user', 'content': question }
                ]
        )
        response = json.loads(completion.model_dump_json())
        if g_debug:
            try:
                now = datetime.now()
                formatted_date = now.strftime("%Y%m%d_%H_%M_%S")
                if not os.path.exists('./history'):
                    os.makedirs('./history')
                payload = {
                    "model": model_name,
                    "messages": [
                        {"role": "system", "content": system_txt},
                        {"role": "user", "content": question}
                    ]
                }
                response_str = "<------ request ------->\n"
                response_str += json.dumps(payload, ensure_ascii=False) + "\n\n<-----response------>\n" + \
                    json.dumps(response, indent=4, ensure_ascii=False)

                if b_del_return:
                    response_str = response_str.replace('\\n', '\n').replace('\\"', '"')
                filename = f"./history/trans_P{n_page}_{formatted_date}.txt"
                with open(filename, 'w', encoding='utf-8') as f:
                    f.write(response_str)
            except Exception as e:
                pass
        GParam.g_cz_tokens_input += response['usage']['prompt_tokens']
        GParam.g_cz_tokens_output += response['usage']['completion_tokens']
        GParam.g_cz_tokens_sum += response['usage']['total_tokens']
        return response['choices'][0]['message']['content']        
    except Exception as e:
        messagebox.showerror(get_ui_text("title_error"), get_ui_text("msg_req_error") + str(e))
        return ""

def ask_hymt_ai(question, system_txt, target_language, n_page, b_del_return=True):
    global g_hymt_translator
    if g_stop:
        return ""
        
    if g_hymt_translator is None or not g_hymt_translator.is_loaded:
        messagebox.showerror(get_ui_text("title_error"), get_ui_text("msg_load_local"))
        return ""
    
    try:
        result = g_hymt_translator.translate(system_txt + question, target_language=target_language)

        if g_debug:
            try:
                log_content = "<------ request ------->\n"
                log_content += json.dumps({
                    "model": "LocalHYMT",
                    "target_language": target_language,
                    "question": system_txt + question
                }, indent=4, ensure_ascii=False)
                log_content += "\n\n<-----response------>\n"
                log_content += result
                if b_del_return:
                    log_content = log_content.replace('\\n', '\n').replace('\\"', '"')
                
                now = datetime.now()
                formatted_date = now.strftime("%Y%m%d_%H_%M_%S")
                if not os.path.exists('./history'):
                    os.makedirs('./history')
                filename = f"./history/trans_P{n_page}_{formatted_date}_hymt.txt"
                with open(filename, 'w', encoding='utf-8') as f:
                    f.write(log_content)
            except Exception as e:
                print(f"保存调试日志失败: {e}")

        GParam.g_cz_tokens_input += len(question)
        GParam.g_cz_tokens_output += len(result)
        GParam.g_cz_tokens_sum += len(question) + len(result)
        return result
    except Exception as e:
        messagebox.showerror(get_ui_text("title_error"), get_ui_text("msg_local_error") + str(e))
        return ""

def is_single_letter_or_letter_plus_symbol(text):

    # 忽略英文字符
    if  g_ignore_english:  
        letter_plus_symbol_pattern = regex.compile(r'^[a-zA-Z0-9\p{P}\p{S}\s]*$', regex.UNICODE)
        if bool(letter_plus_symbol_pattern.match(text)) :
            return True

    # 非英文翻译，忽略5个以下的纯英文字符
    if GParam.g_cz_input_language != "en" and len(text) <= 5:  
        letter_plus_symbol_pattern = re.compile(r'[a-zA-Z]')
        if bool(letter_plus_symbol_pattern.match(text)) :
            return True
        
    # 判断text是否是单个英文字母
    is_single_letter = len(text) == 1 and text.isalpha()
    
    # 判断text是否是单个英文字母加符号
    letter_plus_symbol_pattern = re.compile(r'^[a-zA-Z][.#\d]*$')
    is_letter_plus_symbol = bool(letter_plus_symbol_pattern.match(text))

    return is_single_letter or is_letter_plus_symbol

def contains_asian_characters(text):
    if( is_single_letter_or_letter_plus_symbol(text) ):
        return False
    
    # 正则表达式匹配亚洲语言字符（包括日文片假名字符和英文字符）
    asia_characters_pattern = re.compile(r'[\u3040-\u309F\u30A0-\u30FF\uFF61-\uFF9F\u4E00-\u9FFFa-zA-Z]')
    return bool(asia_characters_pattern.search(text))

    
# Function to convert a JSON formatted string back to a string array
def json_to_string_array(json_string):
    try:
        # 尝试提取有效的JSON片段
        cleaned_json_string = extract_json_segment(json_string)
        # js = dealJsonString(cleaned_json_string)
        data = json.loads(cleaned_json_string)
    except Exception as e:
        print(f"JSON解析失败: {e}")
        if 'g_debug' in globals() and globals()['g_debug']:
            print(f"原始字符串: {json_string}")
        return []

    # 检查数据类型并转换为列表
    if isinstance(data, dict):
        # 如果是字典，则取其值组成列表
        return list(data.values())
    elif isinstance(data, list) and len(data) > 0:
        # 如果是非空列表，则直接返回
        return data
    else:
        # 其他情况，返回空列表以避免类型错误
        return []
    
    # # 检查数据是否为列表并且包含至少一个元素
    # if isinstance(data, list) and len(data) > 0:
    #     # 返回列表的第一个元素
    #     return data[0]
    # else:
    #     # 如果不是列表或列表为空，则返回原始数据
    #     return data    


def _extract_balanced(text, start_idx):
    stack = []
    in_string = False
    escape = False
    start_char = text[start_idx]
    end_char = '}' if start_char == '{' else ']'
    for i in range(start_idx, len(text)):
        ch = text[i]
        if in_string:
            if escape:
                escape = False
            elif ch == '\\':
                escape = True
            elif ch == '"':
                in_string = False
            continue
        else:
            if ch == '"':
                in_string = True
                continue
            if ch == start_char:
                stack.append(ch)
            elif ch == end_char:
                if stack:
                    stack.pop()
                    if not stack:
                        return text[start_idx:i+1]
    return None

def extract_json_segment(text):
    s = re.sub(r'```json|```', '', text).strip()
    try:
        json.loads(s)
        return s
    except:
        pass
    for idx, ch in enumerate(s):
        if ch == '{' or ch == '[':
            seg = _extract_balanced(s, idx)
            if seg:
                try:
                    json.loads(seg)
                    return seg
                except:
                    continue
    return s

def dealJsonString(json_str):
    pattern = re.compile(r',(\s*})')  # 提升兼容性 匹配以一个或多个空格后紧跟着一个右花括号（即对象的结尾）的逗号
    jstr = pattern.sub(r'\1', json_str)
    # jstr = re.sub( r'(["\'](?:[Oo][Uu][Tt][Pp][Uu][Tt])["\'])', '"Output"', jstr)
    # jstr = re.sub( r'(["\'](?:[Ii][Nn][Pp][Uu][Tt])["\'])', '"Input"', jstr)
    # jstr = jstr.strip('[]')
    return  jstr

def export_csv(stringa1,stringa2, page):
    global warning_texts, csv_filename
    with open(csv_filename, "a", encoding='utf-8', errors='ignore') as file:
        if(len(stringa1) != len(stringa2) ):
            str1 = f"Page{page} 源字符串和翻译字符串数量不等 {len(stringa1) } != {len(stringa2)}\n"
            file.write(str1)
            warning_texts.append(str1)
        # count = min(len(stringa1), len(stringa2) )
        str1 = "Page" + str(page) +" [" + str(len(stringa1)) + "]" 
        str2 = "Page" + str(page) +" [" + str(len(stringa1)) + "]" + " [" + str(len(stringa2)) + "]"
        file.write(str1 + "," + str2 + "\n")

        for str1, str2 in zip(stringa1, stringa2):
            str1 = str1.replace("\n", " ")
            str2 = str2.replace("\n", " ")
            str1 = str1.replace(",", "，")
            str2 = str2.replace(",", "，")
            file.write(str1 + "," + str2 + "\n")

        # 如果 stringa1 比 stringa2 长
        if len(stringa1) > len(stringa2):
            for i in range(len(stringa2), len(stringa1)):
                file.write(stringa1[i].replace("\n", " ") + "," + "\n")

        # 如果 stringa2 比 stringa1 长
        elif len(stringa1) < len(stringa2):
            for i in range(len(stringa1), len(stringa2)):
                file.write( "," + stringa2[i].replace("\n", " ") + "\n")
        file.write(",\n,\n")

def extract_text_from_shape(shape, original_text_array):
    if shape.has_table:
        table = shape.table
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.text_frame.paragraphs:
                    if(contains_asian_characters(paragraph.text) ):
                        original_text_array.append(paragraph.text)
    elif shape.shape_type == 19 or shape.shape_type == 6:  # 19 代表 GroupShape
        for subshape in shape.shapes:
            extract_text_from_shape(subshape, original_text_array)  # 递归调用
    elif hasattr(shape, "text"):
        for paragraph in shape.text_frame.paragraphs:
            if( contains_asian_characters(paragraph.text) ):
                original_text_array.append(paragraph.text)


def restore_text(paragraphs, restored_string_array, i):
    for paragraph in paragraphs:
        # Check if the paragraph contains Asian characters
        if( contains_asian_characters(paragraph.text) ):
            if( i >= len(restored_string_array) ):
                break
            # 清除原段落文本并保留格式
            n=0
            for run in paragraph.runs:
                if(n == 0):
                    font = run.font
                    font_name = font.name
                    font_size = font.size
                    font_bold = font.bold
                    font_italic = font.italic
                    font_underline = font.underline
                    # font_color = None
                    # if font.color is not None and hasattr(font.color, 'rgb'):
                    #     font_color = font.color.rgb
                    original_color = font.color
                if GParam.g_cz_ppt_dual_output == False:
                    run.text = ""
                n=1

            # 添加翻译后的文本并应用原格式
            new_run = paragraph.add_run()
            if GParam.g_cz_ppt_dual_output :
                new_run.text =  "\n" + restored_string_array[i]
            else:
                new_run.text = restored_string_array[i]
            new_run.font.name = font_name
            new_run.font.size = font_size
            new_run.font.bold = font_bold
            new_run.font.italic = font_italic
            new_run.font.underline = font_underline
            new_run.font.language_id = g_lan_id
            # if font_color is not None:
            #     new_run.font.color.rgb = font_color
            if original_color is not None:
                try:
                    # 优先复制主题色（如 Office 主题颜色）
                    from pptx.enum.dml import MSO_THEME_COLOR
                    if hasattr(original_color, 'theme_color') and original_color.theme_color != MSO_THEME_COLOR.NOT_THEME_COLOR:
                        new_run.font.color.theme_color = original_color.theme_color
                except  Exception as e:
                    print(e)
                    pass
                # 补充设置 RGB 颜色（如果存在）
                try:
                    if original_color.rgb is not None:
                        new_run.font.color.rgb = original_color.rgb
                    # 复制其他颜色属性
                    if hasattr(original_color, 'brightness'):
                        new_run.font.color.brightness = original_color.brightness
                    if hasattr(original_color, 'type'):
                        new_run.font.color.type = original_color.type      
                except AttributeError:
                    pass  # 忽略主题色的 .rgb 访问错误                                
           
            i += 1
    return i
# 递归从数组还原数据控件
def restore_text_from_shape(shape, restored_string_array, i):
    if shape.has_table:
        table = shape.table
        # Iterate through all the rows in the table
        for row in table.rows:
            # Iterate through all the cells in the row
            for cell in row.cells:
                # Iterate through all the paragraphs in the cell
                i = restore_text(cell.text_frame.paragraphs, restored_string_array, i)
    elif shape.shape_type == 19 or shape.shape_type == 6:  # 19 代表 GroupShape
        for subshape in shape.shapes:
            i = restore_text_from_shape(subshape, restored_string_array, i)  # 递归调用
    elif hasattr(shape, "text"):
        i = restore_text(shape.text_frame.paragraphs, restored_string_array, i)
   
    return i

# 分割函数，将大数组分割为多个子数组
def split_array(original_text_array, max_length=3000):
    sub_arrays = []
    current_array = []
    current_length = 0
    
    for text in original_text_array:
        if current_length + len(text) > max_length:
            sub_arrays.append(current_array)
            current_array = [text]
            current_length = len(text) + 3 # +3是考虑到json数组的引号和逗号字符
        else:
            current_array.append(text)
            current_length += len(text) + 3
    
    # 添加最后一个子数组（如果有）
    if current_array:
        sub_arrays.append(current_array)
    
    return sub_arrays

async def save_translated_pptx(loop,file_path, out_path, pages):  # b_format 是否进行子格式处理，基于run节点遍历
    global  warning_texts,info_text, system_txt, root, btn_trans, g_stop
    presentation = Presentation(file_path)
    n_page = 1
    g_stop = False
    b_ai_succeed = True

    total_page = len(presentation.slides) 
    info_text.delete('1.0', tk.END)
    info_text.insert(tk.END, get_ui_text("msg_start_trans_pptx").format(total_page))
    root.update_idletasks()

    GParam.g_cz_tokens_sum = 0
    GParam.g_cz_tokens_input = 0
    GParam.g_cz_tokens_output = 0
    warning_texts = []
    try:
        for slide in presentation.slides:
            if(g_stop):
                break
            # g_page_id==0 处理所有页， g_page_id ！=0 只处理特定页
            if pages and (n_page not in pages):
                n_page += 1            
            else:
                info_text.insert(tk.END, get_ui_text("msg_trans_page_progress").format(n_page, total_page))
                root.update_idletasks();  await asyncio.sleep(0.1)

                original_text_array = []
                for shape in slide.shapes:
                    extract_text_from_shape(shape, original_text_array)

                sub_arrays = split_array(original_text_array)
                dict_restore_text = []

                for sub_array in sub_arrays:
                    if GParam.g_cz_trans_mode == TranslateMode.LocalHYMT:
                        dict_original_text = {i: sub_array[i] for i in range(len(sub_array))}
                        json_string = json.dumps(dict_original_text, indent=4, ensure_ascii=False)

                        info_text.insert(tk.END, json_string+ "\n"); info_text.see(tk.END)
                        root.update_idletasks();   await asyncio.sleep(0.1)

                        target_lang_name = g_output_lang.split(":")[1] if ":" in g_output_lang else g_output_lang
                        trans_string = ask_hymt_ai(json_string, system_txt, target_lang_name, n_page)

                        info_text.insert(tk.END, trans_string+ "\n"); info_text.see(tk.END)
                        root.update_idletasks();   await asyncio.sleep(0.1)

                        try:
                            translated_texts = json_to_string_array(extract_json_segment(trans_string))
                            dict_restore_text.extend(translated_texts)
                        except:
                            print(get_ui_text("msg_json_parse_error_prefix")+ trans_string)
                            translated_texts = []

                    elif GParam.g_cz_trans_mode == TranslateMode.CustomAI :
                        dict_original_text = {i: sub_array[i] for i in range(len(sub_array))}
                        json_string = json.dumps(dict_original_text, indent=4, ensure_ascii=False)

                        info_text.insert(tk.END, json_string+ "\n"); info_text.see(tk.END)
                        root.update_idletasks();   await asyncio.sleep(0.1)

                        trans_string = ask_user_ai(json_string, system_txt, n_page)

                        info_text.insert(tk.END, trans_string+ "\n"); info_text.see(tk.END)
                        root.update_idletasks();   await asyncio.sleep(0.1)

                        try:
                            translated_texts = json_to_string_array(extract_json_segment(trans_string))
                            dict_restore_text.extend(translated_texts)
                        except:
                            print(get_ui_text("msg_json_parse_error_prefix")+ trans_string)
                            translated_texts = []                            

                # restored_string_array = dict_restore_text

                # 检查AI服务是否出错
                if len(original_text_array) > 0 and len(dict_restore_text) == 0:
                    messagebox.showerror(get_ui_text("title_trans_error"), get_ui_text("msg_trans_fail_prefix") + f"{n_page}" + get_ui_text("msg_trans_fail_suffix"))
                    g_stop = True
                    b_ai_succeed = False

                else:
                    export_csv(original_text_array, dict_restore_text, n_page) 
                    i=0
                    for shape in slide.shapes:
                        i = restore_text_from_shape(shape, dict_restore_text, i)
                n_page += 1
    
        if b_ai_succeed:
            str1 = "tokens: " + str(GParam.g_cz_tokens_sum) + " input: " + str(GParam.g_cz_tokens_input) + " output: " + str(GParam.g_cz_tokens_output) + "\n"
            print(str1)

            strinfo = str1
            info_text.insert(tk.END, str1)
            root.update_idletasks()

            presentation.save(out_path)

            GParam.g_cz_last_doc = out_path

            str1 = get_ui_text("msg_trans_file_saved_to") + out_path + "\n"
            info_text.insert(tk.END, str1)
            if( len(warning_texts) > 0):
                str1 = get_ui_text("msg_page_data_mismatch")
                info_text.insert(tk.END, str1)
                for text in warning_texts:
                    str1 += text
                    info_text.insert(tk.END, text)
                strinfo += str1
            info_text.see(tk.END)
        btn_trans.config(state=tk.NORMAL)
        messagebox.showinfo(get_ui_text("title_info"), str1)            
        root.update_idletasks()

    except Exception as e:
        info_text.insert(tk.END, get_ui_text("msg_ppt_trans_error_prefix") + f"{e}")


    # 埋点 结束翻译后的信息
    asyncio.run_coroutine_threadsafe( record_op(3, filename=strinfo, page=n_page, money=cost), loop )


def deal_manual_pptx(n_page, restored_string_array):  # b_format 是否进行子格式处理，基于run节点遍历
    global manual_ppt
    if(len(manual_ppt.slides) <= n_page-1):
        return
    slide = manual_ppt.slides[n_page-1]
    i=0
    for shape in slide.shapes:
        i = restore_text_from_shape(shape, restored_string_array, i)        


def translated_pptx_from_csv(loop):
    #读取csv文件，将第二列存储到一个字符串数组
    asyncio.run_coroutine_threadsafe( record_op(6), loop )
    second_column = []
    csv_path = filedialog.askopenfilename(filetypes=[(get_ui_text("select_file"), "*.csv")])
    if csv_path:    
        with open(csv_path, 'r', encoding='utf-8') as file:
            reader = csv.reader(file)
            second_column = [row[1] for row in reader]
        i = 0; npage=0; 
        while i < len(second_column):
            match = re.match(r'Page(\d+) \[(\d+)\]', second_column[i])
            str_array = []
            if match:
                npage = int(match.group(1))
                count = int(match.group(2))
                # 将下一行开始的count数量的行添加到str_array
                for j in range(i + 1, min(i + 1 + count, len(second_column))):
                    str_array.append(second_column[j])
                # 跳过已处理的行
                i += count + 1
                deal_manual_pptx(npage, str_array)
            else:
                i += 1
        messagebox.showinfo(get_ui_text("title_info"), get_ui_text("msg_process_done"))

def get_addi_filename(input_file_path, additional_text):
    if input_file_path == "":
        messagebox.showinfo(get_ui_text("title_info"), get_ui_text("msg_no_file_open"))
        return ""
    base_name, extension = input_file_path.rsplit('.', 1)
    return f"{base_name}{additional_text}.{extension}"

def get_addi_ext_filename(input_file_path, additional_text, ext):
    base_name, extension = input_file_path.rsplit('.', 1)
    return f"{base_name}{additional_text}.{ext}"

###-------- 手动修正 -------
def open_manual_file():
    global file_box
    global manual_ppt
    file_path = filedialog.askopenfilename(filetypes=[("PowerPoint", "*.ppt *.pptx")])
    if file_path:
        file_name, file_extension = os.path.splitext(file_path)
        if file_extension.lower() == '.ppt' or file_extension.lower() == '.pptx':
            file_box.delete(0, tk.END)
            file_box.insert(0, file_path)  # 插入新的文件路径
            manual_ppt = Presentation(file_path)
        else:
            file_box.delete(0, tk.END)
            file_box.insert(0, get_ui_text("msg_only_ppt"))

def update_manual_file():
    page_id = int(manual_page_id.get() )
    if(page_id > 0):
        text_content = trans_text.get("1.0", "end-1c")  # 获取文本框内容
        string_array = text_content.splitlines()  # 按行分割
        deal_manual_pptx(page_id, string_array)

def save_manual_file():
    global file_box
    global manual_ppt
    path = file_box.get().rstrip("\n")
    path = get_addi_filename(path, "_fix")
    manual_ppt.save(path)
    messagebox.showinfo(get_ui_text("title_info"), get_ui_text("msg_saved_to") + f" {path} !")

def mode_combobox_changed(event):
    global mode_combobox, current_third_party_model_index, third_party_models
    global g_3rd_model_url, g_3rd_model_key, g_3rd_model_name

    selected_value = mode_combobox.get()
    
    if selected_value == get_ui_text("local_model"):
        GParam.g_cz_trans_mode = TranslateMode.LocalHYMT
    else:
        # Check if it matches any alias
        found = False
        for i, model in enumerate(third_party_models):
            if model.get("alias", "") == selected_value:
                current_third_party_model_index = i
                GParam.g_cz_trans_mode = TranslateMode.CustomAI
                
                # Sync global variables
                g_3rd_model_url = model.get("url", "")
                g_3rd_model_key = model.get("key", "")
                g_3rd_model_name = model.get("name", "")
                
                found = True
                break
        
        if not found:
            # Fallback for "第三方模型" or unknown
            GParam.g_cz_trans_mode = TranslateMode.CustomAI        

def on_load_hymt_model():
    global g_hymt_translator, btn_load_hymt, hymt_device_var, hymt_progress_var, hymt_progress_text_var, hymt_status_var, root
    
    if g_hymt_translator is not None and g_hymt_translator.is_loaded:
        hymt_status_var.set(get_ui_text("status_loaded"))
        return
    
    btn_load_hymt.config(state=tk.DISABLED)
    hymt_progress_var.set(0.0)
    hymt_progress_text_var.set("0%")
    hymt_status_var.set(get_ui_text("status_loading"))
    
    device_ui = (hymt_device_var.get() or get_ui_text("device_auto")).strip().lower()
    if device_ui == "gpu":
        device_pref = "gpu"
    elif device_ui == "cpu":
        device_pref = "cpu"
    else:
        device_pref = "auto"
    
    if device_pref == "gpu":
        if not torch.cuda.is_available():
            messagebox.showwarning(get_ui_text("title_gpu_unavailable"), get_ui_text("msg_no_cuda"))
            device_pref = "cpu"
    
    g_hymt_translator = HYMTTranslator(model_name_or_path="HY-MT1.5-1.8B")
    GParam.g_hymt_translator = g_hymt_translator
    
    def worker():
        try:
            g_hymt_translator.load(
                device_preference=device_pref,
                on_status=lambda s: root.after(0, lambda: hymt_status_var.set(s)),
                on_progress=lambda p, s: root.after(0, lambda: (hymt_progress_var.set(float(p)), hymt_progress_text_var.set(f"{p}%"), hymt_status_var.set(s))),
                on_warning=lambda s: root.after(0, lambda: messagebox.showwarning(get_ui_text("title_gpu_unavailable"), s))
            )
            root.after(0, lambda: (hymt_status_var.set(get_ui_text("status_ready")), btn_load_hymt.config(state=tk.NORMAL)))
        except Exception as e:
            root.after(0, lambda: (hymt_status_var.set(get_ui_text("msg_model_load_fail") + str(e)), btn_load_hymt.config(state=tk.NORMAL), messagebox.showerror(get_ui_text("title_error"), get_ui_text("msg_model_load_fail") + str(e))))
    
    Thread(target=worker, daemon=True).start()        

def combobox_changed(event):
    global input_combobox, output_combobox, system_path, g_lan_id,  prompt_path,g_output_lang, g_input_lang
    # 获取当前选择的内容
    g_input_lang =  input_combobox.get()
    g_output_lang= output_combobox.get()
    
    GParam.g_cz_input_language = g_input_lang.split(":")[0]
    GParam.g_cz_output_language  =  g_output_lang.split(":")[0]
    
    # 使用映射表为g_lan_id赋值
    g_lan_id = LANGUAGES_TO_MSO_ID.get(GParam.g_cz_output_language, MSO_LANGUAGE_ID.NONE)

    system_path = 'system_all.txt'

    system_path = os.path.join(prompt_path, system_path)
    
###-------- 全文翻译 -------
def open_ppt_file():
    global trans_file_box
    global manual_ppt
    file_path = filedialog.askopenfilename(filetypes=[("PowerPoint文件", "*.ppt *.pptx")])
    if file_path:
        file_name, file_extension = os.path.splitext(file_path)
        if file_extension.lower() == '.ppt' or file_extension.lower() == '.pptx':
            trans_file_box.delete(0, tk.END)
            trans_file_box.insert(0, file_path)  # 插入新的文件路径
        else:
            trans_file_box.delete(0, tk.END)
            trans_file_box.insert(0, get_ui_text("msg_only_ppt"))
            
def open_doc_file():
    global doc_trans_file_box
    global manual_ppt
    file_path = filedialog.askopenfilename(filetypes=[("支持格式", "*.xls *.xlsx *.pdf *.doc *.docx *.md *.epub *.srt *.txt *.ppt *.pptx")])
    
    if file_path:
        doc_trans_file_box.delete(0, tk.END)
        doc_trans_file_box.insert(0, file_path)  # 插入新的文件路径


def parse_page_range(page_str):
    """
    解析页码范围字符串，返回排序后的整数列表
    参数:
        page_str (str): 页码范围字符串，支持逗号分隔和连字符范围（支持中英文逗号）
    返回:
        List[int]: 排序后的整数页码列表
    """

    # 替换中文逗号为英文逗号并去除空格
    normalized_str = page_str.replace('，', ',').replace(' ', '')
    
    if not page_str or page_str == '':
        return None
        
    # 分割字符串
    parts = normalized_str.split(',')

    result_pages = []
    
    for part in parts:
        if not part:
            continue  # 跳过空部分
            
        if '-' in part:
            # 处理范围格式
            try:
                start, end = part.split('-')
                start = int(start.strip())
                end = int(end.strip())
                
                # 确保范围有效
                if start > end:
                    start, end = end, start  # 交换顺序
                
                # 添加范围内的所有页码
                result_pages.extend(range(start, end + 1))
            except ValueError:
                # 忽略无效的范围格式
                continue
        else:
            # 处理单个页码
            try:
                page = int(part.strip())
                result_pages.append(page)
            except ValueError:
                # 忽略无效的页码
                continue
    
    # 去重并排序
    return sorted(set(result_pages))
    
def save_ppt_file(loop):
    global trans_file_box,  csv_filename, system_txt, btn_trans, system_path,font_size_i, domain_prompt_text
    btn_trans.config(state=tk.DISABLED)
    input_file_path = trans_file_box.get().rstrip("\n")

    update_output_language()
    
    if GParam.g_cz_input_language == GParam.g_cz_output_language :
        messagebox.showinfo(get_ui_text("title_info"), get_ui_text("msg_lang_same"))
        return
    
    try:
        pages = parse_page_range(trans_page_id.get() )
    except Exception as e:
        messagebox.showinfo(get_ui_text("msg_input_page_err"), e)
        return
        
    now = datetime.now()
    formatted_date = now.strftime("%Y%m%d_%H%M")
    output_file_path = get_addi_filename(input_file_path, "_" + GParam.g_cz_output_language + "_"+ formatted_date)
    # 在文件名和扩展名之间添加字符
    csv_filename = get_addi_ext_filename(output_file_path, "_report", "csv")
    try:
        with open(system_path, 'r', encoding='utf-8') as f:
            system_txt = f.read()
            system_txt = system_txt.replace("{domain}", domain_prompt_text.get("1.0", "end-1c"))
            system_txt = system_txt.replace("{Source_Language}", GParam.g_cz_input_language )
            system_txt = system_txt.replace("{Target_Language}", GParam.g_cz_output_language)            
    except Exception as e:
        messagebox.showinfo(get_ui_text("msg_file_open_fail"), e)

    # 埋点记录 请求文件翻译
    asyncio.run_coroutine_threadsafe( record_op(2, filename=input_file_path), loop )
    # 使用异步线程调用函数save_translated_pptx
    asyncio.run_coroutine_threadsafe( save_translated_pptx(loop, input_file_path, output_file_path, pages), loop )

def stop_save_ppt_file():
    global btn_trans, g_stop
    g_stop = True
    btn_trans.config(state=tk.NORMAL)


# --------------- AI DOC ----------------------    
class Progress:
    def __init__(self, track_tqdm=False):
        self.track_tqdm = track_tqdm
        self.pbar = None

    def __call__(self, progress_value, desc=None):
        # 如果启用了 tqdm 进度条
        global doc_info_text
        doc_info_text.insert(tk.END, f"{get_ui_text('msg_progress_prefix')}{progress_value * 100:.1f}% - {desc} \n")
        # print(f"Progress: {progress_value * 100:.2f}% - {desc}")

    def close(self):
        if self.pbar:
            self.pbar.close()
            
def save_doc_file(loop):
    global info_text,doc_trans_file_box
   #  doc_btn_trans.config(state=tk.DISABLED)
    input_file_path = doc_trans_file_box.get().rstrip("\n")
    
    # 检查是否为PPT文件，如果是则提示用户
    file_name, file_extension = os.path.splitext(input_file_path)
    if file_extension.lower() == '.ppt' or file_extension.lower() == '.pptx':
        response = messagebox.askyesno(get_ui_text("title_info"), get_ui_text("msg_ppt_warn"))
        if not response:
            return
    
    try:
        pages = parse_page_range(doc_trans_page_id.get() )
    except Exception as e:
        messagebox.showinfo(get_ui_text("msg_page_err"), e)
        return
        
    
    # 在文件名和扩展名之间添加字符
    # csv_filename = get_addi_ext_filename(output_file_path, "_report", "csv")
    # jsonpath = extract_excel_content_to_json(input_file_path)
    # print(jsonpath)
    
    progress = Progress(track_tqdm=True)

    # 测试文件路径
    test_files = [input_file_path]
    model = GParam.g_3rd_model_name
    src_lang = GParam.g_cz_input_language
    dst_lang = GParam.g_cz_output_language
    use_online = True
    api_key = g_3rd_model_key
    max_retries = 2
    max_token = 2000
    thread_count = 3
    excel_mode_2 = False
    word_bilingual_mode = False
    glossary_name = "Default"
    session_lang = dst_lang
    continue_mode = g_continue_mode


    # try:
    #     with open(system_path, 'r') as f:
    #         system_txt = f.read()
    # except Exception as e:
    #     messagebox.showinfo("file open failed", e)

    # 埋点记录 请求文件翻译
    asyncio.run_coroutine_threadsafe( record_op(2, filename=input_file_path), loop )
    # 使用异步线程调用函数
    try:
        asyncio.run_coroutine_threadsafe( translate_files(
            test_files, model, src_lang, dst_lang, use_online, api_key, progress, doc_info_text, max_retries, max_token, thread_count,
            excel_mode_2, word_bilingual_mode, glossary_name, session_lang, continue_mode, pages
            ), loop )
    except StopTranslationException:
        info_text.insert(tk.END, get_ui_text("msg_user_stop"))
    except Exception as e:
        info_text.insert(tk.END, f"{e}")
        print (e)        

def stop_save_doc_file():
    global doc_btn_trans, g_stop
    request_stop_translation("en")
    # g_stop = True
    doc_btn_trans.config(state=tk.NORMAL)    

# def update_output_language():
#     global output_combobox
#     # 获取当前选择的内容
#     g_output_lang = output_combobox.get()
#     GParam.g_cz_output_language = g_output_lang.split(":")[0]

def translate_txt(loop):
    global is_translating, g_output_lang
    if is_translating:
        return
        
    output_text.delete('1.0', tk.END)
    # update_output_language()

    # 埋点记录
    asyncio.run_coroutine_threadsafe( record_op(4), loop )

    system_txt =  get_ui_text("translate_prompt").replace("{lang}", g_output_lang.split(":")[1] ) + input_text.get("1.0", "end-1c")

    is_translating = True
    
    if GParam.g_cz_trans_mode == TranslateMode.LocalHYMT:
        if g_hymt_translator is None:
            output_text.insert(tk.END, get_ui_text("msg_hymt_not_init") + "\n")
            is_translating = False
            return
        
        def worker():
            global is_translating
            try:
                full_result = ""
                for chunk in g_hymt_translator.translate_stream(system_txt):
                    full_result += chunk
                    root.after(0, lambda c=chunk: output_text.insert(tk.END, c))
                    root.after(0, lambda: output_text.see(tk.END))
                
                # try:

                    # dict_restore_text = json.loads(full_result)
                    # if(len(dict_restore_text) == 1):
                    #     if isinstance(dict_restore_text, dict):
                    #         restored_string_array = list(dict_restore_text.values())
                    #         if(len(restored_string_array) == 1):
                    #             root.after(0, lambda: (output_text.delete('1.0', tk.END), output_text.insert(tk.END, restored_string_array[0])))
                    #     else:
                    #         root.after(0, lambda: (output_text.delete('1.0', tk.END), output_text.insert(tk.END, dict_restore_text[0])))
                # except:
                #     print("返回数据json解析出错: "+ full_result)
                is_translating = False
            except Exception as e:
                root.after(0, lambda: output_text.insert(tk.END, f"\n错误: {str(e)}"))
                is_translating = False
        
        Thread(target=worker, daemon=True).start()
    elif GParam.g_cz_trans_mode == TranslateMode.CustomAI :
        def worker():
            global is_translating
            try:
                trans_string = ask_user_ai(system_txt, system_txt,  0, False)
                try:
                    dict_restore_text = json.loads(trans_string)
                    if(len(dict_restore_text) == 1):
                        if isinstance(dict_restore_text, dict):
                            restored_string_array = list(dict_restore_text.values())
                            if(len(restored_string_array) == 1):
                                root.after(0, lambda: output_text.insert(tk.END, restored_string_array[0]))
                        else:
                            root.after(0, lambda: output_text.insert(tk.END, dict_restore_text[0]))
                except:
                    print("返回数据json解析出错: "+ trans_string)
                    root.after(0, lambda: output_text.insert(tk.END, trans_string))
                is_translating = False
            except Exception as e:
                root.after(0, lambda: output_text.insert(tk.END, f"\n错误: {str(e)}"))
                is_translating = False
        
        Thread(target=worker, daemon=True).start()

    return

def just_ask(loop):
    global is_translating
    if is_translating:
        return

    # 埋点记录
    asyncio.run_coroutine_threadsafe( record_op(5), loop )

    json_string = input_text.get("1.0", "end-1c")
    output_text.delete('1.0', tk.END)
    
    is_translating = True
    
    if GParam.g_cz_trans_mode == TranslateMode.LocalHYMT:
        if g_hymt_translator is None:
            output_text.insert(tk.END, get_ui_text("msg_hymt_not_init") + "\n")
            is_translating = False
            return

        def worker():
            global is_translating
            try:
                for chunk in g_hymt_translator.translate_stream(json_string):
                    root.after(0, lambda c=chunk: output_text.insert(tk.END, c))
                    root.after(0, lambda: output_text.see(tk.END))
                is_translating = False
            except Exception as e:
                root.after(0, lambda: output_text.insert(tk.END, f"\n错误: {str(e)}"))
                is_translating = False
        
        Thread(target=worker, daemon=True).start()
    elif GParam.g_cz_trans_mode == TranslateMode.CustomAI:
        def worker():
            global is_translating
            try:
                trans_string = ask_user_ai(json_string, "",  0, False)
                root.after(0, lambda: output_text.insert(tk.END, trans_string))
                root.after(0, lambda: output_text.see(tk.END))
                is_translating = False
            except Exception as e:
                root.after(0, lambda: output_text.insert(tk.END, f"\n错误: {str(e)}"))
                is_translating = False
        
        Thread(target=worker, daemon=True).start()
    
    return

def create_hyperlink(label, text, url):
    # 创建一个可以点击的标签
    label.config(fg="blue", cursor="hand2")
    if callable(url):
        label.bind("<Button-1>", lambda e: url())
    else:
        label.bind("<Button-1>", lambda e: open_url(url))
    label.config(text=text)

def open_url(url):
    # 在浏览器中打开指定的URL
    import webbrowser
    webbrowser.open_new(url)

def on_ui_lang_changed(event):
    global ui_lang_combobox
    selected = ui_lang_combobox.get()
    code = selected.split(":")[0]
    GParam.g_cz_ui_lang = code
    update_all_ui_texts()
    save_third_party_config(False)

about_dialog = None
def show_about_dialog():
    global about_dialog
    if about_dialog and about_dialog.winfo_exists():
        about_dialog.deiconify()
        about_dialog.lift()
        return

    about_dialog = tk.Toplevel()
    about_dialog.title(get_ui_text("dlg_about_title"))
    register_ui_element("dlg_about_title", about_dialog.title)
    
    about_dialog.geometry("400x250")
    about_dialog.resizable(False, False)
    
    # Center the dialog
    about_dialog.update_idletasks()
    width = about_dialog.winfo_width()
    height = about_dialog.winfo_height()
    x = (about_dialog.winfo_screenwidth() // 2) - (width // 2)
    y = (about_dialog.winfo_screenheight() // 2) - (height // 2)
    about_dialog.geometry('{}x{}+{}+{}'.format(width, height, x, y))

    about_dialog.protocol("WM_DELETE_WINDOW", about_dialog.withdraw)

    frame = ttk.Frame(about_dialog, padding=20)
    frame.pack(fill='both', expand=True)

    # Author
    lbl_author = ttk.Label(frame, font=("YAHEI", 10))
    lbl_author.pack(pady=5)
    register_ui_element("dlg_about_author", lambda t: lbl_author.config(text=t + "Avens666"))

    # Online Help Link
    lbl_help = tk.Label(frame, font=("YAHEI", 10))
    lbl_help.pack(pady=5)
    register_ui_element("dlg_about_help", lambda t: create_hyperlink(lbl_help, t, "https://alidocs.dingtalk.com/i/nodes/dQPGYqjpJYgQEgL7TlAerOA9Wakx1Z5N"))

    # Open Source Link
    lbl_opensource = tk.Label(frame, font=("YAHEI", 10))
    lbl_opensource.pack(pady=5)
    register_ui_element("dlg_about_opensource", lambda t: create_hyperlink(lbl_opensource, t, "https://gitee.com/avens666/TransTool"))
    
    # OK Button
    btn_ok = ttk.Button(frame, text="OK", command=about_dialog.withdraw)
    btn_ok.pack(pady=20)

class AITransApp:
    def __init__(self, root, loop):
        self.root = root
       
        root.protocol("WM_DELETE_WINDOW", self.on_closing)
        
        # 创建样式
        self.style = ttk.Style()
        self.style.theme_use("clam")
        
        self.configure_styles()
        self.init_windows(loop)
    def configure_styles(self):
        #style
        self.style = ttk.Style()
        self.style.theme_use("clam")
        self.style.configure("Blue.TLabelframe", 
                            background="#caf2ff", 
                            bordercolor="#1890ff", 
                            borderwidth=5,
                            relief="groove",
                            padding=5)
        self.style.configure("Blue.TLabelframe.Label", 
                            bordercolor="#1890ff",
                            background="#caf2ff",  
                            foreground="#0052cc")

        self.style.configure("Green.TLabelframe", 
                            bordercolor="#52c41a", 
                            background="#e4f5d3", 
                            borderwidth=0,
                            relief="groove",
                            padding=10)
        self.style.configure("Green.TLabelframe.Label", 
                             background="#e4f5d3",
                        foreground="#092100")
        
        self.style.configure("Blue.TCheckbutton", foreground="black", background="#caf2ff")   
        self.style.configure("Green.TCheckbutton", foreground="black", background="#e4f5d3")   
    def init_windows(self, loop):
        # 创建主窗口

        root.title("SoloTrans")
        root.geometry("880x600")  # 设置初始窗口大小

        tooltip = Pmw.Balloon(root)
        

            
        # 创建一个下拉列表
        frame_main = tk.Frame(root, height=4)
        frame_main.pack(fill='x',expand=True, side='top', padx=5, pady=5)
        
        lbl_in = ttk.Label(frame_main)
        lbl_in.pack(side='left',padx=8,  fill='x')
        register_ui_element("input_lang", lambda t: lbl_in.config(text=t))

        global mode_combobox, input_combobox, font_size_i
        combo_values = [f"{lang[0]}:{lang[1]}" for lang in LANGUAGES]
        input_combobox = ttk.Combobox(frame_main, values=combo_values, width = 12)
        input_combobox.bind('<<ComboboxSelected>>', combobox_changed)
        input_combobox.set("en:英语")
        input_combobox.pack(side='left', padx=2, fill='both')
        
        lbl_out = ttk.Label(frame_main)
        lbl_out.pack(side='left',padx=8,  fill='x')
        register_ui_element("output_lang", lambda t: lbl_out.config(text=t))

        global output_combobox
        combo_values = [f"{lang[0]}:{lang[1]}" for lang in LANGUAGES]
        output_combobox = ttk.Combobox(frame_main, values=combo_values, width = 12)
        output_combobox.bind('<<ComboboxSelected>>', combobox_changed)
        output_combobox.set("zh:中文")
        output_combobox.pack(side='left', padx=2, fill='both')    

        lbl_svc = ttk.Label(frame_main)
        lbl_svc.pack(side='left',padx=8,  fill='x')
        register_ui_element("select_service", lambda t: lbl_svc.config(text=t))

        register_ui_element("service_desc_tooltip", lambda t: tooltip.bind(lbl_svc, t))
        combo_values = [ get_ui_text("local_model")]
        mode_combobox = ttk.Combobox(frame_main, values=combo_values, width = 12)
        mode_combobox.bind('<<ComboboxSelected>>', mode_combobox_changed)
        mode_combobox.set( get_ui_text("local_model") )
        mode_combobox_changed(None)
        mode_combobox.pack(side='left', padx=10, fill='both')



        # 第二行：本地模型控件
        frame_model = tk.Frame(root)
        frame_model.pack(fill='x', padx=5, pady=2)
        
        lbl_local = ttk.Label(frame_model)
        lbl_local.pack(side='left', padx=8, fill='x')
        register_ui_element("local_model", lambda t: lbl_local.config(text=t))
        
        global btn_load_hymt, hymt_device_var, hymt_progress_var, hymt_progress_text_var, hymt_status_var
        btn_load_hymt = ttk.Button(frame_model, command=on_load_hymt_model)
        btn_load_hymt.pack(side='left', padx=5)
        register_ui_element("load_local_model", lambda t: btn_load_hymt.config(text=t))
        
        hymt_device_var = tk.StringVar()
        hymt_device_combo = ttk.Combobox(frame_model, textvariable=hymt_device_var, width=6, state="readonly")
        
        def update_device_combo(auto_text):
            current = hymt_device_var.get()
            hymt_device_combo["values"] = (auto_text, "GPU", "CPU")
            if not current or current in ["自动", "Auto"]:
                hymt_device_var.set(auto_text)

        register_ui_element("device_auto", update_device_combo)
        
        hymt_device_combo.pack(side='left', padx=5)
        
        hymt_progress_var = tk.DoubleVar(value=0.0)
        hymt_progress = ttk.Progressbar(
            frame_model, mode="determinate", maximum=100.0, variable=hymt_progress_var, length=150
        )
        hymt_progress.pack(side='left', padx=5)
        
        hymt_progress_text_var = tk.StringVar(value="")
        hymt_progress_label = ttk.Label(frame_model, textvariable=hymt_progress_text_var, width=5, anchor=tk.E)
        hymt_progress_label.pack(side='left', padx=(0, 5))
        
        hymt_status_var = tk.StringVar(value="未加载模型")
        hymt_status_label = ttk.Label(frame_model, textvariable=hymt_status_var, width=20, anchor=tk.W)
        hymt_status_label.pack(side='left', padx=5)

    
        # 创建一个文本标签
        lbl_about = tk.Label(frame_main, font=("YAHEI", 9))
        lbl_about.pack(side='right', padx=3, fill='x')
        register_ui_element("btn_about", lambda t: create_hyperlink(lbl_about, t, show_about_dialog))


        #------底部状态栏---------
        frame_bottom = tk.Frame(root)
        frame_bottom.pack(fill='x',expand=True, side='bottom', padx=1, pady=2)
        # 创建"打开翻译文档"标签

        open_doc_label = tk.Label(frame_bottom, font=("YAHEI", 9))
        open_doc_label.pack(side="left", padx=4, fill='x')
        open_doc_label.config(fg="blue", cursor="hand2")
        register_ui_element("open_trans_doc", lambda t: open_doc_label.config(text=t))
        open_doc_label.bind("<Button-1>", lambda e: self.open_latest_translated_doc())
        # 添加提示信息
        Pmw.Balloon(root).bind(open_doc_label, "打开最新翻译生成的文档")

        # --- UI Language Row ---
        global ui_lang_combobox
        ui_lang_values = ["zh:中文", "en:English"]

        ui_lang_combobox = ttk.Combobox(frame_bottom, values=ui_lang_values, width=9, state="readonly")
        
        initial_ui_lang = "zh:中文" if GParam.g_cz_ui_lang == "zh" else "en:English"
        ui_lang_combobox.set(initial_ui_lang)
        ui_lang_combobox.bind('<<ComboboxSelected>>', on_ui_lang_changed)
        ui_lang_combobox.pack(side='right', padx=2)

        lbl_ui_lang = ttk.Label(frame_bottom)
        lbl_ui_lang.pack(side='right', padx=8)
        register_ui_element("ui_language", lambda t: lbl_ui_lang.config(text=t))        
        # -----------------------        

        # 创建 Notebook 控件  ---------------
        notebook = ttk.Notebook(root)
        notebook.pack(fill='both', expand=True , padx=10, pady=1)  # 让 Notebook 随窗口大小变化

        # 创建两个 Frame 作为标签页
        frame_doc_trans = ttk.Frame(notebook, style="Green.TLabelframe")
        frame_ppt_trans = ttk.Frame(notebook)
        frame_ppt_manual = ttk.Frame(notebook)
        frame_translate = ttk.Frame(notebook)
        frame_third_party = ttk.Frame(notebook)  # 新增的第三方模型设置页面

        # 将 Frame 添加为 Notebook 的标签页
        notebook.add(frame_doc_trans)
        register_ui_element("tab_doc_trans", lambda t: notebook.tab(frame_doc_trans, text=t))
        
        notebook.add(frame_ppt_trans)
        register_ui_element("tab_ppt_trans", lambda t: notebook.tab(frame_ppt_trans, text=t))
        
        notebook.add(frame_ppt_manual)
        register_ui_element("tab_ppt_manual", lambda t: notebook.tab(frame_ppt_manual, text=t))
        
        notebook.add(frame_translate)
        register_ui_element("tab_direct_trans", lambda t: notebook.tab(frame_translate, text=t))
        
        notebook.add(frame_third_party)
        register_ui_element("tab_3rd_party", lambda t: notebook.tab(frame_third_party, text=t))
        
    #--------------- 文档翻译页面 --------------

        frame0 = ttk.Frame(frame_doc_trans, style="Green.TLabelframe")
        frame1 = ttk.Frame(frame_doc_trans, style="Green.TLabelframe")
        doc_frame2 = ttk.LabelFrame(frame_doc_trans, style="Blue.TLabelframe") 
        register_ui_element("pdf_param_title", lambda t: doc_frame2.config(text=t))
        
        frame3 = ttk.Frame(frame_doc_trans)
        frame1a = ttk.Frame(frame_doc_trans, style="Green.TLabelframe")
        frame0.pack(fill='x', expand=False, padx=5, pady=5)
        frame1.pack(fill='x', expand=False, padx=5, pady=5)
        frame1a.pack(fill=tk.X,  expand=False, padx=5, pady=5)
        doc_frame2.pack(fill=tk.X,  expand=False, padx=5, pady=5)
        
        frame3.pack(fill='both', expand=True,  padx=5, pady=5)

        # 创建按钮
        global doc_trans_file_box, doc_trans_page_id, doc_info_text,  doc_btn_trans
        doc_label = ttk.Label(frame0, style="Green.TLabelframe.Label")
        register_ui_element("doc_support_info", lambda t: doc_label.config(text=t))
        doc_label.pack(side='left', padx=5)
        
        doc_file_btn = ttk.Button(frame1, command = open_doc_file)
        register_ui_element("select_file", lambda t: doc_file_btn.config(text=t))
        doc_trans_file_box = tk.Entry(frame1, width=100)
        doc_file_btn.pack(side="left",  padx=5, pady=5)
        doc_trans_file_box.pack(side='left', fill='x',padx=5, expand=True)

        pdf_label = ttk.Label(doc_frame2, style="Blue.TLabelframe.Label")
        register_ui_element("pdf_page_range", lambda t: pdf_label.config(text=t))
        pdf_label.pack(side='left', padx=5)
        register_ui_element("tip_pdf_page", lambda t: tooltip.bind(pdf_label, t))
        doc_trans_page_id = tk.Entry(doc_frame2, width=6)
        doc_btn_trans = ttk.Button(frame1a, command=lambda:save_doc_file(loop) )
        register_ui_element("trans_save_file", lambda t: doc_btn_trans.config(text=t))
        
        btn_stop = ttk.Button(frame1a, command=lambda:stop_save_doc_file() )
        register_ui_element("stop_process", lambda t: btn_stop.config(text=t))
            
        # 创建复选框
        self.var_dual = tk.BooleanVar(value=True)
        pdf_dual_btn = ttk.Checkbutton(frame1a, style="Green.TCheckbutton", variable=self.var_dual, command=self.on_check_dual )
        register_ui_element("dual_output", lambda t: pdf_dual_btn.config(text=t))
        register_ui_element("tip_dual_output", lambda t: tooltip.bind(pdf_dual_btn, t))

        self.var_doc_ignored_english = tk.BooleanVar()
        doc_ignored_english_btn= ttk.Checkbutton(frame1a, style="Green.TCheckbutton", variable=self.var_doc_ignored_english, command=self.on_check_doc_ignored_english)
        register_ui_element("ignore_english", lambda t: doc_ignored_english_btn.config(text=t))
        register_ui_element("tip_ignore_english", lambda t: tooltip.bind(doc_ignored_english_btn, t))
        # 把btn1放置在frame_manual_fr的左上角，尺寸固定 同行后面放 file_box 随frame水平尺寸变化 第二行放置 btn2 btn3， 大小固定
        
        self.var_continue_mode = tk.BooleanVar()
        continue_mode_btn= ttk.Checkbutton(frame1a, style="Green.TCheckbutton", variable=self.var_continue_mode, command=self.on_check_continue_mode)
        register_ui_element("continue_mode", lambda t: continue_mode_btn.config(text=t))
        register_ui_element("tip_continue_mode", lambda t: tooltip.bind(continue_mode_btn, t))
        
        doc_trans_page_id.pack(side='left', padx=5)
        doc_btn_trans.pack(side='left', padx=5)
        btn_stop.pack(side='left', padx=5)
        pdf_dual_btn.pack(side='left', padx=5)
        doc_ignored_english_btn.pack(side='left', padx=5)
        continue_mode_btn.pack(side='left', padx=5)
        
        doc_trans_page_id.insert(tk.END, "")

        # 创建文本框
        doc_info_text = scrolledtext.ScrolledText(
            frame3, width=200, height=30, wrap=tk.WORD )
        doc_info_text.configure(font=("Microsoft YaHei", 10))
        doc_info_text.pack(side='left', fill='both', expand=True) 
        

        #--------------- PPT翻译页面 --------------
        frame1 = ttk.Frame(frame_ppt_trans)
        frame2 = ttk.Frame(frame_ppt_trans)
        frame3 = ttk.Frame(frame_ppt_trans)
        frame4 = ttk.LabelFrame(frame_ppt_trans, style="Blue.TLabelframe")
        register_ui_element("label_domain_desc", lambda t: frame4.config(text=t))

        frame1.pack(fill='x', expand=True, padx=5, pady=5)
        frame2.pack(fill='x', expand=True, padx=5, pady=5)
        frame4.pack(fill='x', expand=True, padx=5, pady=5)
        frame3.pack(fill='both', expand=True,  padx=5, pady=5)

        # 创建按钮
        global trans_file_box, trans_page_id, info_text,  btn_trans, domain_combobox, domain_prompt_text

        ppt_file_btn = ttk.Button(frame1, command=open_ppt_file)
        register_ui_element("select_file", lambda t: ppt_file_btn.config(text=t))
        trans_file_box = tk.Entry(frame1, width=100)
        ppt_file_btn.pack(side="left",  padx=5, pady=5)
        trans_file_box.pack(side='left', fill='x', expand=True)

        ppt_label = ttk.Label(frame2, style="Blue.TLabelframe.Label")
        register_ui_element("ppt_page_range_label", lambda t: ppt_label.config(text=t))
        register_ui_element("tip_pdf_page", lambda t: tooltip.bind(ppt_label, t))
        trans_page_id = tk.Entry(frame2, width=6)
        btn_trans = ttk.Button(frame2, command=lambda:save_ppt_file(loop) )
        register_ui_element("trans_save_file", lambda t: btn_trans.config(text=t))
        
        btn_stop = ttk.Button(frame2, command=lambda:stop_save_ppt_file() )
        register_ui_element("stop_process", lambda t: btn_stop.config(text=t))
        
        btn_review = ttk.Button(frame2, command=lambda:review_translation_quality() )
        register_ui_element("review_quality", lambda t: btn_review.config(text=t))
        
        # 创建复选框
        self.ignore_english_var  = tk.BooleanVar()
        chk_ignore_english = ttk.Checkbutton(frame2, variable=self.ignore_english_var, command=self.on_check_ppt_ignored_english)
        register_ui_element("ignore_english", lambda t: chk_ignore_english.config(text=t))

        register_ui_element("tip_ppt_ignore_english", lambda t: tooltip.bind(chk_ignore_english, t))
        # 把btn1放置在frame_manual_fr的左上角，尺寸固定 同行后面放 file_box 随frame水平尺寸变化 第二行放置 btn2 btn3， 大小固定
        ppt_label.pack(side='left', padx=5)
        trans_page_id.pack(side='left', padx=5)
        btn_trans.pack(side='left', padx=5)
        btn_stop.pack(side='left', padx=5)
        btn_review.pack(side='left', padx=5)
        chk_ignore_english.pack(side='left', padx=5)

        self.ppt_dual_output  = tk.BooleanVar()
        chk_ppt_dual_output = ttk.Checkbutton(frame2, variable=self.ppt_dual_output, command=self.on_check_ppt_dual_output)        
        register_ui_element("dual_output", lambda t: chk_ppt_dual_output.config(text=t))
        register_ui_element("tip_ppt_dual_output", lambda t: tooltip.bind(chk_ppt_dual_output, t))
        chk_ppt_dual_output.pack(side='left', padx=5)
        
        trans_page_id.insert(tk.END, "")
        
        # 专业领域选择和提示词文本框
        label_domain = ttk.Label(frame4, style="Blue.TLabelframe.Label")
        register_ui_element("select_domain", lambda t: label_domain.config(text=t))
        label_domain.pack(side='left', padx=5)
        domain_combobox = ttk.Combobox(frame4, width=15)
        domain_combobox.pack(side='left', padx=5)
        domain_combobox.bind('<<ComboboxSelected>>', on_domain_changed)
        
        # 创建可编辑文本框
        domain_prompt_text = scrolledtext.ScrolledText(
            frame4, width=80, height=4, wrap=tk.WORD)
        domain_prompt_text.configure(font=("Microsoft YaHei", 10))
        domain_prompt_text.pack(side='top', fill='x', expand=True, padx=5, pady=5)
        
        # 加载领域配置
        load_domain_config()

        # 创建文本框
        info_text = scrolledtext.ScrolledText(
            frame3, width=200, height=30, wrap=tk.WORD )
        info_text.configure(font=("Microsoft YaHei", 10))
        info_text.pack(side='left', fill='both', expand=True) 
    

        #--------------- 翻译修正页面 --------------
        frame1 = ttk.Frame(frame_ppt_manual)
        frame2 = ttk.Frame(frame_ppt_manual)
        frame3 = ttk.Frame(frame_ppt_manual)
        frame1.pack(fill='x', padx=5, pady=5)
        frame2.pack(fill='x', padx=5, pady=5)
        frame3.pack(fill='both', expand=True,  padx=5, pady=5)

        # 创建按钮
        global file_box, manual_page_id, trans_text

        manual_file_btn = ttk.Button(frame1, command=open_manual_file)
        register_ui_element("select_file", lambda t: manual_file_btn.config(text=t))
        file_box = tk.Entry(frame1,  width=100)
        manual_file_btn.pack(side="left",  padx=5, pady=5)
        file_box.pack(side='left', fill='x', expand=True)

        label = ttk.Label(frame2)
        register_ui_element("ppt_page_range_label", lambda t: label.config(text=t))
        manual_page_id = tk.Entry(frame2, width=3)
        
        btn2 = ttk.Button(frame2, command=update_manual_file)
        register_ui_element("update_page_data", lambda t: btn2.config(text=t))
        
        btn3 = ttk.Button(frame2, command=save_manual_file)
        register_ui_element("save_file", lambda t: btn3.config(text=t))
        
        btn4 = ttk.Button(frame2, command=lambda:translated_pptx_from_csv(loop) )
        register_ui_element("import_csv_update", lambda t: btn4.config(text=t))

        tooltip.bind(btn2, "根据对话框中文本更新指定的幻灯片页面")
        tooltip.bind(btn3, "保存幻灯片文件,文件名追加_fix后缀")
        tooltip.bind(btn4, "根据导入的csv文件更新幻灯片文件,注意更新后需要点击保存文件")

        # 把btn1放置在frame_manual_fr的左上角，尺寸固定 同行后面放 file_box 随frame水平尺寸变化 第二行放置 btn2 btn3， 大小固定
        label.pack(side='left', padx=5)
        manual_page_id.pack(side='left', padx=5)
        btn2.pack(side='left', padx=5)
        btn4.pack(side='left', padx=5)
        btn3.pack(side='left', padx=5)
        
        manual_page_id.insert(0, "0")

        # 创建文本框
        trans_text = scrolledtext.ScrolledText(
            frame3, width=200, height=30, wrap=tk.WORD )
        trans_text.configure(font=("Microsoft YaHei", 10))
        trans_text.pack(side='left', fill='both', expand=True) 

        #--------------- 直接翻译页面 --------------
        frame1 = ttk.Frame(frame_translate)
        frame3 = ttk.Frame(frame_translate)
        frame1.pack(fill='x', padx=5, pady=5)
        frame3.pack(fill='both', expand=True,  padx=5, pady=5)

        # 创建按钮
        btn1 = ttk.Button(frame1, command=lambda:translate_txt(loop))
        register_ui_element("translate_btn", lambda t: btn1.config(text=t))
        btn1.pack(side="left",  padx=5, pady=5)
        btn2 = ttk.Button(frame1, command=lambda:just_ask(loop))
        register_ui_element("chat_only", lambda t: btn2.config(text=t))
        btn2.pack(side="left",  padx=5, pady=5)    
        tooltip.bind(btn1, "翻译左侧输入框内容，输出到右侧输入框")
        tooltip.bind(btn2, "直接进行AI问答,左侧输入问题,右侧回答")

        # 创建文本框 
        global input_text, output_text
        frame3.columnconfigure(0, weight=1)
        frame3.columnconfigure(1, weight=1)
        frame3.rowconfigure(0, weight=1)
        input_text = scrolledtext.ScrolledText(frame3, wrap=tk.WORD)
        input_text.configure(font=("Microsoft YaHei", 10))
        input_text.grid(row=0, column=0, sticky="nsew")

        output_text = scrolledtext.ScrolledText(frame3, wrap=tk.WORD)
        output_text.configure(font=("Microsoft YaHei", 10))
        output_text.grid(row=0, column=1, sticky="nsew")


        #--------------- 第三方模型设置页面 --------------
        frame_top = ttk.Frame(frame_third_party)
        frame_top.pack(fill='x', padx=5, pady=5)
        
        # 模型选择下拉框
        lbl_sel = tk.Label(frame_top)
        register_ui_element("select_model_label", lambda t: lbl_sel.config(text=t))
        lbl_sel.pack(side='left', padx=5)
        
        global third_party_model_combo
        third_party_model_combo = ttk.Combobox(frame_top, width=30, state="readonly")
        third_party_model_combo.pack(side='left', padx=5)
        third_party_model_combo.bind('<<ComboboxSelected>>', on_third_party_model_changed)
        
        # 添加、删除按钮
        btn_add = ttk.Button(frame_top, command=add_third_party_model)
        register_ui_element("add_model", lambda t: btn_add.config(text=t))
        btn_add.pack(side='left', padx=5)
        
        btn_delete = ttk.Button(frame_top, command=delete_third_party_model)
        register_ui_element("delete_model", lambda t: btn_delete.config(text=t))
        btn_delete.pack(side='left', padx=5)
        
        # 模型配置区域
        frame_config = ttk.LabelFrame(frame_third_party)
        register_ui_element("model_config_title", lambda t: frame_config.config(text=t))
        frame_config.pack(fill='x', padx=5, pady=5)
        
        # 大模型访问路径
        frame1 = ttk.Frame(frame_config)
        frame1.pack(fill='x', padx=5, pady=5)
        lbl_url = tk.Label(frame1)
        register_ui_element("model_url_label", lambda t: lbl_url.config(text=t))
        lbl_url.pack(side='left', padx=5)
        
        global third_party_model_url_entry
        third_party_model_url_entry = tk.Entry(frame1, width=50)
        third_party_model_url_entry.pack(side='left', fill='x', expand=True)

        # 大模型密钥
        frame2 = ttk.Frame(frame_config)
        frame2.pack(fill='x', padx=5, pady=5)
        lbl_key = tk.Label(frame2)
        register_ui_element("model_key_label", lambda t: lbl_key.config(text=t))
        lbl_key.pack(side='left', padx=5)
        
        global third_party_model_key_entry
        third_party_model_key_entry = tk.Entry(frame2, show="*", width=50)
        third_party_model_key_entry.pack(side='left', fill='x', expand=True)

        # 模型名称
        frame3 = ttk.Frame(frame_config)
        frame3.pack(fill='x', padx=5, pady=5)
        lbl_name = tk.Label(frame3)
        register_ui_element("model_name_label", lambda t: lbl_name.config(text=t))
        lbl_name.pack(side='left', padx=5)
        
        global third_party_model_name_entry
        third_party_model_name_entry = tk.Entry(frame3, width=50)
        third_party_model_name_entry.pack(side='left', fill='x', expand=True)
        
        # 模型别名（用于显示）
        model3_frame4 = ttk.Frame(frame_config)
        model3_frame4.pack(fill='x', padx=5, pady=5)
        lbl_alias = tk.Label(model3_frame4)
        register_ui_element("model_alias_label", lambda t: lbl_alias.config(text=t))
        lbl_alias.pack(side='left', padx=5)
        
        global third_party_model_alias_entry
        third_party_model_alias_entry = tk.Entry(model3_frame4, width=50)
        third_party_model_alias_entry.pack(side='left', fill='x', expand=True)

        # 保存配置按钮
        frame5 = ttk.Frame(frame_third_party)
        frame5.pack(fill='x', padx=5, pady=5)
        save_third_party_config_button = ttk.Button(frame5, command=save_current_third_party_model)
        register_ui_element("save_config", lambda t: save_third_party_config_button.config(text=t))
        save_third_party_config_button.pack(side='left', padx=5)
        self.var_debug = tk.BooleanVar(value=g_debug)
        debug_btn = ttk.Checkbutton(frame5, variable=self.var_debug, command=self.on_check_debug)
        register_ui_element("debug_mode", lambda t: debug_btn.config(text=t))
        debug_btn.pack(side='left', padx=10)




        global device_Info, ip_addr
        device_Info = generate_unique_id()
        ip_addr = get_ip_address()

        return root

    def open_latest_translated_doc(self):
        # 暂为空实现
        print("open_latest_translated_doc: " + GParam.g_cz_last_doc)
        if GParam.g_cz_last_doc == "":
             messagebox.showinfo("提示", f"还没有生成翻译文档! ")
             return

        import platform
        import subprocess

        path = GParam.g_cz_last_doc

        system = platform.system()
        if system == "Windows":
            os.startfile(path)          # 只在 Windows 下可用
        elif system == "Darwin":        # macOS
            subprocess.run(["open", path])
        else:                           # Linux 等
            subprocess.run(["xdg-open", path])


    def on_closing(self):
        """窗口关闭时的回调函数"""
        global g_stop
        g_stop = True
        save_third_party_config(False)
        self.root.destroy()    
        import os
        os._exit(0)

    def on_check_dual( self):
        GParam.g_cz_pdf_dual_output = self.var_dual.get()
        # print("g_cz_pdf_dual_output:",GParam.g_cz_pdf_dual_output)
        
    def on_check_doc_ignored_english( self):
        GParam.g_cz_doc_ignore_english = self.var_doc_ignored_english.get()
        
    def on_check_ppt_ignored_english( self):
        global g_ignore_english
        g_ignore_english= self.ignore_english_var.get()       

    def on_check_ppt_dual_output( self):
        GParam.g_cz_ppt_dual_output = self.ppt_dual_output.get()
        
        
    def on_check_continue_mode( self):
        global g_continue_mode
        g_continue_mode = self.var_continue_mode.get()    
        
    def on_check_debug(self):
        global g_debug
        g_debug = self.var_debug.get()

def on_third_party_model_changed(event):
    """当第三方模型选择变化时的回调函数"""
    global third_party_models, current_third_party_model_index, third_party_model_combo, third_party_model_url_entry, third_party_model_key_entry, third_party_model_name_entry, third_party_model_alias_entry
    global g_3rd_model_url, g_3rd_model_key, g_3rd_model_name

    if not third_party_models:
        return
    
    selected_alias = third_party_model_combo.get()
    for i, model in enumerate(third_party_models):
        if model.get("alias", "") == selected_alias:
            current_third_party_model_index = i
            # 更新输入框
            third_party_model_url_entry.delete(0, tk.END)
            third_party_model_url_entry.insert(0, model.get("url", ""))
            
            third_party_model_key_entry.delete(0, tk.END)
            third_party_model_key_entry.insert(0, model.get("key", ""))
            
            third_party_model_name_entry.delete(0, tk.END)
            third_party_model_name_entry.insert(0, model.get("name", ""))
            
            third_party_model_alias_entry.delete(0, tk.END)
            third_party_model_alias_entry.insert(0, model.get("alias", ""))

            # Sync global variables
            g_3rd_model_url = model.get("url", "")
            g_3rd_model_key = model.get("key", "")
            g_3rd_model_name = model.get("name", "")
            break

def add_third_party_model():
    """添加新的第三方模型配置"""
    global third_party_models, third_party_model_combo, current_third_party_model_index
    
    # 清空输入框
    third_party_model_url_entry.delete(0, tk.END)
    third_party_model_key_entry.delete(0, tk.END)
    third_party_model_name_entry.delete(0, tk.END)
    third_party_model_alias_entry.delete(0, tk.END)
    current_third_party_model_index = len(third_party_models)
    
    messagebox.showinfo("提示", "请在下方输入框中填写新模型的配置信息，然后点击'保存当前配置'按钮")

def delete_third_party_model():
    """删除当前选中的第三方模型配置"""
    global third_party_models, current_third_party_model_index, third_party_model_combo
    
    if not third_party_models or current_third_party_model_index >= len(third_party_models):
        messagebox.showinfo("提示", "没有可删除的模型配置")
        return
    
    if messagebox.askyesno("确认删除", f"确定要删除模型 '{third_party_models[current_third_party_model_index].get('alias', '')}' 吗？"):
        del third_party_models[current_third_party_model_index]
        current_third_party_model_index = 0
        
        # 更新下拉框
        update_third_party_model_combo()
        
        # 如果还有模型，显示第一个
        if third_party_models:
            third_party_model_combo.current(0)
            on_third_party_model_changed(None)
        else:
            # 清空输入框
            third_party_model_url_entry.delete(0, tk.END)
            third_party_model_key_entry.delete(0, tk.END)
            third_party_model_name_entry.delete(0, tk.END)
            third_party_model_alias_entry.delete(0, tk.END)

def save_current_third_party_model():
    """保存当前选中的第三方模型配置"""
    global third_party_models, current_third_party_model_index, third_party_model_combo
    
    url = third_party_model_url_entry.get().strip()
    key = third_party_model_key_entry.get().strip()
    name = third_party_model_name_entry.get().strip()
    alias = third_party_model_alias_entry.get().strip()
    
    if not url or not key or not name or not alias:
        messagebox.showerror(get_ui_text("title_error"), get_ui_text("msg_fill_model_info"))
        return
    
    model_config = {
        "url": url,
        "key": key,
        "name": name,
        "alias": alias
    }
    
    # 检查是否是更新现有配置
    if current_third_party_model_index < len(third_party_models):
        third_party_models[current_third_party_model_index] = model_config
    else:
        # 添加新配置
        third_party_models.append(model_config)
        current_third_party_model_index = len(third_party_models) - 1
    
    # 更新下拉框
    update_third_party_model_combo()
    
    # 选中当前模型
    third_party_model_combo.set(alias)
    
    messagebox.showinfo("成功", "模型配置已保存")
    save_third_party_config(True)

def update_third_party_model_combo():
    """更新第三方模型下拉框"""
    global third_party_models, third_party_model_combo, mode_combobox
    
    aliases = [model.get("alias", "") for model in third_party_models]
    third_party_model_combo['values'] = aliases
    
    # Update main mode combobox
    mode_values = ["本地HYMT模型"] + aliases
    mode_combobox['values'] = mode_values    

def start_asyncio_loop(loop):
    """运行 asyncio 事件循环"""
    asyncio.set_event_loop(loop)
    loop.run_forever()

def save_third_party_config(b_model = True):
    global  third_party_models,g_input_lang,g_output_lang
    
    # 创建或更新配置文件
    config = configparser.ConfigParser()
    
    # 如果配置文件不存在，则创建一个
    if not os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE, 'w', encoding='utf-8') as configfile:
            pass  # 创建一个空文件

    # 读取配置文件
    config.read(CONFIG_FILE, encoding='utf-8')
    
    # 如果 [ThirdPartyModels] 部分不存在，则创建
    if not config.has_section("ThirdPartyModels"):
        config.add_section("ThirdPartyModels")
    
    # 保存所有第三方模型配置
    config.set("ThirdPartyModels", "model_count", str(len(third_party_models)))
    for i, model in enumerate(third_party_models):
        config.set("ThirdPartyModels", f"model_{i}_url", model.get("url", ""))
        config.set("ThirdPartyModels", f"model_{i}_key", model.get("key", ""))
        config.set("ThirdPartyModels", f"model_{i}_name", model.get("name", ""))
        config.set("ThirdPartyModels", f"model_{i}_alias", model.get("alias", ""))
    
    # 使用全局变量而不是从combobox获取，避免窗口关闭时组件已销毁的问题
    config.set("Setting", "input_lang", g_input_lang)
    config.set("Setting", "output_lang", g_output_lang)
    config.set("Setting", "ui_lang", GParam.g_cz_ui_lang)
            
    # 保存到文件
    with open(CONFIG_FILE, 'w', encoding='utf-8') as configfile:
        config.write(configfile)
    
    # 提示用户保存成功
    if (b_model) :
        tk.messagebox.showinfo("保存成功", "第三方模型配置已保存到 config.ini 文件中！")

def load_third_party_config():
    global  third_party_models,g_input_lang,g_output_lang
    # 检查配置文件是否存在
    if not os.path.exists(CONFIG_FILE):
        return
    
    # 读取配置文件
    config = configparser.ConfigParser()
    config.read(CONFIG_FILE, encoding='utf-8')
    
    # 如果 [ThirdPartyModels] 部分存在，则加载配置
    if config.has_section("ThirdPartyModels"):
        try:
            model_count = config.getint("ThirdPartyModels", "model_count", fallback=0)
            third_party_models.clear()
            
            for i in range(model_count):
                model_config = {
                    "url": config.get("ThirdPartyModels", f"model_{i}_url", fallback=""),
                    "key": config.get("ThirdPartyModels", f"model_{i}_key", fallback=""),
                    "name": config.get("ThirdPartyModels", f"model_{i}_name", fallback=""),
                    "alias": config.get("ThirdPartyModels", f"model_{i}_alias", fallback="")
                }
                third_party_models.append(model_config)
            
            # 更新下拉框
            update_third_party_model_combo()
            
            # 如果有模型，选中第一个
            if third_party_models:
                third_party_model_combo.current(0)
                on_third_party_model_changed(None)
        except Exception as e:
            print(f"加载第三方模型配置时出错: {e}")
        
    g_input_lang = config.get("Setting", "input_lang", fallback="zh:中文")
    g_output_lang  = config.get("Setting", "output_lang", fallback="en:英文")    
    input_combobox.set(g_input_lang)    
    output_combobox.set(g_output_lang)
    combobox_changed(None)

    # Load UI language
    ui_lang_code = config.get("Setting", "ui_lang", fallback="zh")
    GParam.g_cz_ui_lang = ui_lang_code
    
    # Update UI language combobox if it exists
    if 'ui_lang_combobox' in globals() and ui_lang_combobox:
        found = False
        for val in ui_lang_combobox['values']:
            if val.startswith(ui_lang_code + ":"):
                ui_lang_combobox.set(val)
                found = True
                break
        if not found and ui_lang_code == "zh":
             ui_lang_combobox.set("zh:中文")
        elif not found and ui_lang_code == "en":
             ui_lang_combobox.set("en:English")

    update_all_ui_texts()

    


from tkinter import simpledialog

# 翻译质量评审按钮的回调函数
async def review_ppt(loop, file_path, pages):
    """评审PPT文件指定页面的翻译质量"""
    global info_text, root, domain_combobox, domain_prompt_text
    import os
    import json
    from pptx import Presentation
    
    # 清空信息文本框
    info_text.delete('1.0', tk.END)
    info_text.insert(tk.END, get_ui_text("msg_review_start"))
    root.update_idletasks()
    
    try:
        # 读取评审提示词模板
        current_dir = os.path.dirname(os.path.abspath(__file__))
        prompt_file_path = os.path.join(current_dir, "config", "review_prompt.txt")
        with open(prompt_file_path, 'r', encoding='utf-8') as f:
            review_prompt_template = f.read()
        
        # 读取领域信息
        domain_name = domain_combobox.get()
        domain_prompt = domain_prompt_text.get("1.0", "end-1c")
        
        # 获取源语言和目标语言
        source_lang_text = input_combobox.get()
        target_lang_text = output_combobox.get()
        source_lang = source_lang_text.split(":")[0]
        target_lang = target_lang_text.split(":")[0]
        source_lang_name = source_lang_text.split(":")[1]
        target_lang_name = target_lang_text.split(":")[1]
        
        # 加载PPT文件
        presentation = Presentation(file_path)
        total_page = len(presentation.slides)
        info_text.insert(tk.END, f"{get_ui_text('msg_ppt_pages_prefix')}{total_page}{get_ui_text('msg_ppt_pages_suffix')}")
        root.update_idletasks()
        
        n_page = 1
        for slide in presentation.slides:
            if pages and (n_page not in pages):
                n_page += 1
                continue
            
            info_text.insert(tk.END, f"{get_ui_text('msg_reviewing_page_prefix')}{n_page}{get_ui_text('msg_reviewing_page_suffix')}")
            root.update_idletasks()
            await asyncio.sleep(0.1)
            
            # 提取页面文本
            original_text_array = []
            for shape in slide.shapes:
                extract_text_from_shape(shape, original_text_array)
            
            if not original_text_array:
                info_text.insert(tk.END, f"{get_ui_text('msg_no_content_page_prefix')}{n_page}{get_ui_text('msg_no_content_page_suffix')}")
                n_page += 1
                continue
            
            # 准备评审请求
            review_text = "\n".join(original_text_array)
            
            # 根据当前使用的AI模型调用相应的函数
            if GParam.g_cz_trans_mode == TranslateMode.LocalHYMT:
                # 填充评审提示词
                review_prompt = review_prompt_template.format(
                    domain=domain_name,
                    source_lang=source_lang_name,
                    target_lang=target_lang_name
                )
                
                # 添加领域提示词
                if domain_prompt:
                    review_prompt += f"\n\n专业领域详细说明：{domain_prompt}"
                
                # 调用本地HYMT模型进行评审
                review_result = ask_hymt_ai(review_text, review_prompt, target_lang_name, n_page)
            elif GParam.g_cz_trans_mode == TranslateMode.CustomAI:
                # 填充评审提示词
                review_prompt = review_prompt_template.format(
                    domain=domain_name,
                    source_lang=source_lang_name,
                    target_lang=target_lang_name
                )
                
                # 添加领域提示词
                if domain_prompt:
                    review_prompt += f"\n\n专业领域详细说明：{domain_prompt}"
                
                # 调用自定义AI进行评审
                review_result = ask_user_ai(review_text, review_prompt,  n_page)
            else:
                info_text.insert(tk.END, get_ui_text("msg_review_not_supported"))
                n_page += 1
                continue
            
            # 输出评审结果
            info_text.insert(tk.END, f"{get_ui_text('msg_review_result_title_prefix')}{n_page}{get_ui_text('msg_review_result_title_suffix')}")
            info_text.insert(tk.END, f"{review_result}\n\n")
            info_text.see(tk.END)
            root.update_idletasks()
            
            n_page += 1
        
        info_text.insert(tk.END, get_ui_text("msg_review_done"))
    except Exception as e:
        info_text.insert(tk.END, f"{get_ui_text('msg_review_error')}{str(e)}\n")
        print(f"评审错误: {str(e)}")

def review_translation_quality():
    """翻译质量评审按钮的回调函数"""
    global trans_file_box
    
    # 获取文件路径
    input_file_path = trans_file_box.get().rstrip("\n")
    if not input_file_path:
        messagebox.showinfo(get_ui_text("title_info"), get_ui_text("msg_select_ppt_first"))
        return
    
    # 解析页码范围
    try:
        pages = parse_page_range(trans_page_id.get())
    except Exception as e:
        messagebox.showinfo(get_ui_text("msg_input_page_err"), e)
        return
    
    # 创建新的事件循环并运行评审函数
    loop = asyncio.new_event_loop()
    asyncio.set_event_loop(loop)
    
    def run_review():
        try:
            loop.run_until_complete(review_ppt(loop, input_file_path, pages))
        finally:
            loop.close()
    
    # 在新线程中运行评审
    Thread(target=run_review).start()

# 加载领域配置文件
def load_domain_config():
    """加载config/domain.txt配置文件（JSON格式）"""
    global domain_combobox, domain_prompt_text
    
    # 确保使用绝对路径
    current_dir = os.path.dirname(os.path.abspath(__file__))
    domain_file_path = os.path.join(current_dir, "config", "domain.txt")
    
    try:
        with open(domain_file_path, 'r', encoding='utf-8') as f:
            # 直接使用json模块解析JSON文件
            data = json.load(f)
            
        domains = data.get('domains', [])
        domain_names = [domain['name'] for domain in domains]
        
        # 设置下拉框的值
        domain_combobox['values'] = domain_names
        
        # 如果有默认选中的领域，设置默认值
        selected_domain = data.get('selected_domain', '')
        if selected_domain and selected_domain in domain_names:
            domain_combobox.set(selected_domain)
            # 显示对应的提示词
            for domain in domains:
                if domain['name'] == selected_domain:
                    domain_prompt_text.delete('1.0', tk.END)
                    domain_prompt_text.insert(tk.END, domain['prompt'])
                    break
        elif domain_names:
            # 如果没有默认选中的领域，但有领域列表，选择第一个
            domain_combobox.set(domain_names[0])
            for domain in domains:
                if domain['name'] == domain_names[0]:
                    domain_prompt_text.delete('1.0', tk.END)
                    domain_prompt_text.insert(tk.END, domain['prompt'])
                    break
    except json.JSONDecodeError as e:
        print(f"domain.txt JSON格式解析错误: {e}")
        # 设置默认值
        domain_combobox['values'] = [get_ui_text("domain_general")]
        domain_combobox.set(get_ui_text("domain_general"))
        domain_prompt_text.delete('1.0', tk.END)
        domain_prompt_text.insert(tk.END, get_ui_text("default_domain_prompt"))
    except FileNotFoundError:
        print(f"领域配置文件未找到: {domain_file_path}")
        # 设置默认值
        domain_combobox['values'] = [get_ui_text("domain_general")]
        domain_combobox.set(get_ui_text("domain_general"))
        domain_prompt_text.delete('1.0', tk.END)
        domain_prompt_text.insert(tk.END, get_ui_text("default_domain_prompt"))
    except Exception as e:
        print(f"加载领域配置文件时发生错误: {e}")
        # 设置默认值
        domain_combobox['values'] = [get_ui_text("domain_general")]
        domain_combobox.set(get_ui_text("domain_general"))
        domain_prompt_text.delete('1.0', tk.END)
        domain_prompt_text.insert(tk.END, get_ui_text("default_domain_prompt"))

# 领域选择变化时的回调函数
def on_domain_changed(event):
    """当专业领域选择变化时的回调函数"""
    global domain_combobox, domain_prompt_text
    selected_domain = domain_combobox.get()
    
    # 重新加载配置文件并查找选中的领域
    domain_file_path = os.path.join("config", "domain.txt")
    try:
        with open(domain_file_path, 'r', encoding='utf-8') as f:
            data = json.load(f)
            
        domains = data.get('domains', [])
        for domain in domains:
            if domain['name'] == selected_domain:
                domain_prompt_text.delete('1.0', tk.END)
                domain_prompt_text.insert(tk.END, domain['prompt'])
                break
    except Exception as e:
        print(f"更新领域提示词失败: {e}")

if __name__ == "__main__":

    import sys, io
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8')
    ssl._create_default_https_context = ssl._create_unverified_context

    # 设置 asyncio 事件循环
    loop = asyncio.new_event_loop()
    t = Thread(target=start_asyncio_loop, args=(loop,), daemon=True)
    t.start()

    # 显示自定义对话框并获取结果
    # result = messagebox.askquestion("请选择使用环境的网络类型", "选择网络环境, 公司WIFI网络选择是Y, 公司内网选择否N ",
    #                             icon='question', 
    #                             type='yesno')
    
       
    # 创建主窗口
    root = tk.Tk()    
    app = AITransApp(root,loop)
    # root =init_windows(loop)
    
    
    # show_custom_dialog()
    
    root.focus_force()

    # event_type 1 程序启动
    asyncio.run_coroutine_threadsafe( record_op(1 ), loop )

    load_third_party_config()

    # 运行主循环
    root.mainloop()
    loop.call_soon_threadsafe(loop.stop)  # 关闭 asyncio 循环
    t.join()
    
