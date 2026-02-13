from enum import Enum

g_cz_tokens_sum=0
g_cz_trace_url = ""
g_cz_ai_url = ""
g_cz_aure_url = ""


g_cz_pdf_dual_output = True
g_cz_ppt_dual_output = False
g_cz_doc_ignore_english = False
g_cz_tokens_input = 0
g_cz_tokens_output = 0

g_cz_input_language = "zh"
g_cz_output_language = "en"
g_cz_ui_lang = "zh"

g_cz_model_url = "https://dashscope.aliyuncs.com/api/v1/services/aigc/text-generation/generation"
g_cz_model_key = ""
g_cz_last_doc = ""

g_cz_b_pdf_table= False
g_hymt_translator = None

class TranslateMode(Enum):
    LocalHYMT = 0
    CustomAI = 1

g_cz_trans_mode = TranslateMode.LocalHYMT

g_cz_debug = False

g_cz_net_mode = 2

au =""

APP_VERSION = "Ver1.0"
CONFIG_FILE = "config/config.ini"
PROMPT_PATH = "config/prompts"
