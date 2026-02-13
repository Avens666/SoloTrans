from __future__ import annotations

import datetime
import os
import queue
import threading
import tkinter as tk
from tkinter import messagebox, ttk
from typing import Callable, Generator, Optional

import torch
from transformers import AutoModelForCausalLM, AutoTokenizer, TextIteratorStreamer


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
            on_status("加载 tokenizer…")
        if on_progress is not None:
            on_progress(5, "加载 tokenizer…")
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
                on_status("GPU 不可用，已回退到 CPU（查看告警详情）")

        if on_progress is not None:
            on_progress(12, "检查加速组件…")
        try:
            import accelerate  # type: ignore  # noqa: F401

            self._use_device_map = True
        except Exception:
            self._use_device_map = False

        if on_status is not None:
            on_status("加载模型权重…")
        if on_progress is not None:
            on_progress(18, "加载模型权重…")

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
            on_progress(100, "模型已就绪")
        if on_status is not None:
            device_desc = str(getattr(self._model, "device", self._device))
            on_status(f"模型已就绪（{device_desc}）")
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

        prompt = self._build_prompt(source_text, target_language=target_language)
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
        return "".join(self.translate_stream(source_text, target_language=target_language, **gen_kwargs))

    def _build_prompt(self, source_text: str, target_language: str) -> str:
        abbr, zh_name, en_name = self._normalize_language(target_language)
        if abbr in {"zh", "zh-hant"}:
            lang = "中文" if abbr == "zh" else "繁体中文"
            return f"将以下文本翻译为{lang}，注意只需要输出翻译后的结果，不要额外解释：\n\n{source_text}"
        return f"Translate the following segment into {en_name}, without additional explanation.\n\n{source_text}"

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
            reason = "当前安装的是 CPU 版 PyTorch（torch.version.cuda 为 None）"
        elif available != "True":
            reason = "PyTorch 未检测到可用 CUDA（torch.cuda.is_available 为 False）"
        lines = [
            "GPU 加速未启用",
            reason,
            f"torch: {info.get('torch_version','')}",
            f"torch.version.cuda: {info.get('torch_cuda_version','')}",
            f"torch.cuda.is_available: {info.get('cuda_available','')}",
            f"torch.cuda.device_count: {info.get('device_count','')}",
        ]
        if "device_name_0" in info:
            lines.append(f"cuda device 0: {info.get('device_name_0','')}")
        lines.append("")
        lines.append("解决建议：安装带 CUDA 的 PyTorch（不是 +cpu 版本），并重启程序。")
        return "\n".join([x for x in lines if x])


class TranslatorApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("HY-MT 翻译 Demo")
        self.root.geometry("1100x650")

        self.translator = HYMTTranslator(model_name_or_path="HY-MT1.5-1.8B")
        self._events: "queue.Queue[tuple[str, object]]" = queue.Queue()
        self._is_translating = False
        self._is_loading = False
        self._loading_fake_percent = 0
        self.log_var = tk.BooleanVar(value=False)

        self._build_ui()
        self._set_loaded_state(False)
        self._poll_events()

    def _build_ui(self) -> None:
        container = ttk.Frame(self.root, padding=10)
        container.pack(fill=tk.BOTH, expand=True)

        top = ttk.Frame(container)
        top.pack(fill=tk.X)

        self.btn_load = ttk.Button(top, text="加载模型", command=self._on_load_model)
        self.btn_load.pack(side=tk.LEFT)

        self.btn_translate = ttk.Button(top, text="翻译", command=self._on_translate)
        self.btn_translate.pack(side=tk.LEFT, padx=(8, 0))

        ttk.Label(top, text="设备").pack(side=tk.LEFT, padx=(16, 6))
        self.device_var = tk.StringVar(value="自动")
        self.device_combo = ttk.Combobox(top, textvariable=self.device_var, width=6, state="readonly")
        self.device_combo["values"] = ("自动", "GPU", "CPU")
        self.device_combo.pack(side=tk.LEFT)

        ttk.Label(top, text="目标语言").pack(side=tk.LEFT, padx=(16, 6))
        self.target_lang_var = tk.StringVar(value="中文 (zh)")
        self.target_lang_combo = ttk.Combobox(top, textvariable=self.target_lang_var, width=18, state="normal")
        self.target_lang_combo["values"] = tuple(f"{zh_name} ({abbr})" for abbr, zh_name, _ in LANGUAGES)
        self.target_lang_combo.pack(side=tk.LEFT)

        self.log_check = ttk.Checkbutton(top, text="记录日志", variable=self.log_var)
        self.log_check.pack(side=tk.LEFT, padx=(12, 0))

        self.progress_var = tk.DoubleVar(value=0.0)
        self.progress = ttk.Progressbar(
            top, mode="determinate", maximum=100.0, variable=self.progress_var, length=220
        )
        self.progress.pack(side=tk.RIGHT)

        self.progress_text_var = tk.StringVar(value="")
        self.progress_label = ttk.Label(top, textvariable=self.progress_text_var, width=6, anchor=tk.E)
        self.progress_label.pack(side=tk.RIGHT, padx=(0, 8))

        self.status_var = tk.StringVar(value="未加载模型")
        self.status_label = ttk.Label(container, textvariable=self.status_var)
        self.status_label.pack(fill=tk.X, pady=(8, 8))

        paned = ttk.Panedwindow(container, orient=tk.HORIZONTAL)
        paned.pack(fill=tk.BOTH, expand=True)

        left = ttk.Frame(paned, padding=(0, 0, 8, 0))
        right = ttk.Frame(paned, padding=(8, 0, 0, 0))
        paned.add(left, weight=1)
        paned.add(right, weight=1)

        ttk.Label(left, text="待翻译文本").pack(anchor=tk.W)
        left_text_frame = ttk.Frame(left)
        left_text_frame.pack(fill=tk.BOTH, expand=True)
        self.input_text = tk.Text(left_text_frame, wrap=tk.CHAR)
        self.input_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        left_scroll = ttk.Scrollbar(left_text_frame, orient=tk.VERTICAL, command=self.input_text.yview)
        left_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.input_text.configure(yscrollcommand=left_scroll.set)

        ttk.Label(right, text="翻译结果（流式输出）").pack(anchor=tk.W)
        right_text_frame = ttk.Frame(right)
        right_text_frame.pack(fill=tk.BOTH, expand=True)
        self.output_text = tk.Text(right_text_frame, wrap=tk.CHAR)
        self.output_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        right_scroll = ttk.Scrollbar(right_text_frame, orient=tk.VERTICAL, command=self.output_text.yview)
        right_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.output_text.configure(yscrollcommand=right_scroll.set)

    def _set_loaded_state(self, loaded: bool) -> None:
        if loaded and not self._is_loading and not self._is_translating:
            self.btn_translate.state(["!disabled"])
        else:
            self.btn_translate.state(["disabled"])

    def _on_load_model(self) -> None:
        if self.translator.is_loaded:
            self.status_var.set("模型已加载")
            self._set_loaded_state(True)
            return

        self._is_loading = True
        self.btn_load.state(["disabled"])
        self._set_loaded_state(False)
        self.progress_var.set(0.0)
        self.progress_text_var.set("0%")
        self._loading_fake_percent = 0
        self.status_var.set("开始加载…")
        self._tick_fake_progress()

        device_ui = (self.device_var.get() or "自动").strip().lower()
        if device_ui == "gpu":
            device_pref = "gpu"
        elif device_ui == "cpu":
            device_pref = "cpu"
        else:
            device_pref = "auto"

        if device_pref == "gpu":
            diagnostics = self.translator._format_cuda_diagnostics(self.translator._cuda_diagnostics())
            if torch.cuda.is_available() is False:
                messagebox.showwarning("GPU 加速不可用", diagnostics)

        def worker() -> None:
            try:
                self.translator.load(
                    device_preference=device_pref,
                    on_status=lambda s: self._events.put(("status", s)),
                    on_progress=lambda p, s: self._events.put(("progress", (p, s))),
                    on_warning=lambda s: self._events.put(("warning", s)),
                )
                self._events.put(("model_loaded", None))
            except Exception as e:
                self._events.put(("error", str(e)))

        threading.Thread(target=worker, daemon=True).start()

    def _on_translate(self) -> None:
        if not self.translator.is_loaded or self._is_translating:
            return

        src = self.input_text.get("1.0", tk.END).strip()
        if not src:
            self.status_var.set("请输入待翻译文本")
            return

        target = (self.target_lang_var.get() or "中文").strip()

        if self.log_var.get():
            prompt_for_log = self.translator._build_prompt(src, target_language=target)
            self._log_request(prompt_for_log)

        self._is_translating = True
        self.btn_translate.state(["disabled"])
        self.btn_load.state(["disabled"])
        self.output_text.delete("1.0", tk.END)
        self.status_var.set("翻译中…")

        def worker() -> None:
            try:
                for chunk in self.translator.translate_stream(src, target_language=target):
                    self._events.put(("translation_chunk", chunk))
                self._events.put(("translation_done", None))
            except Exception as e:
                self._events.put(("error", str(e)))

        threading.Thread(target=worker, daemon=True).start()

    def _poll_events(self) -> None:
        try:
            while True:
                event, payload = self._events.get_nowait()
                if event == "status":
                    self.status_var.set(str(payload))
                elif event == "model_loaded":
                    self._is_loading = False
                    self.progress_var.set(100.0)
                    self.progress_text_var.set("100%")
                    self.btn_load.state(["!disabled"])
                    self.status_var.set("模型加载完成")
                    self._set_loaded_state(True)
                elif event == "progress":
                    p, s = payload
                    try:
                        percent = int(p)
                    except Exception:
                        percent = 0
                    percent = max(0, min(100, percent))
                    self.progress_var.set(float(percent))
                    self.progress_text_var.set(f"{percent}%")
                    self.status_var.set(str(s))
                elif event == "warning":
                    messagebox.showwarning("GPU 加速不可用", str(payload))
                elif event == "translation_chunk":
                    self.output_text.insert(tk.END, str(payload))
                    self.output_text.see(tk.END)
                elif event == "translation_done":
                    self._is_translating = False
                    self.status_var.set("翻译完成")
                    self.btn_load.state(["!disabled"])
                    self._set_loaded_state(True)
                elif event == "error":
                    self._is_loading = False
                    self.progress_var.set(0.0)
                    self.progress_text_var.set("")
                    self.btn_load.state(["!disabled"])
                    self._is_translating = False
                    self.status_var.set(f"出错：{payload}")
                    self._set_loaded_state(self.translator.is_loaded)
        except queue.Empty:
            pass
        self.root.after(60, self._poll_events)

    def _tick_fake_progress(self) -> None:
        if not self._is_loading:
            return
        self._loading_fake_percent = min(90, self._loading_fake_percent + 1)
        current = int(self.progress_var.get())
        next_value = max(current, self._loading_fake_percent)
        if next_value != current:
            self.progress_var.set(float(next_value))
            self.progress_text_var.set(f"{next_value}%")
        self.root.after(120, self._tick_fake_progress)

    def _log_request(self, prompt: str) -> None:
        try:
            base_dir = os.path.dirname(os.path.abspath(__file__))
        except Exception:
            base_dir = os.getcwd()
        log_path = os.path.join(base_dir, "hy_mt_requests.log")
        ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        try:
            with open(log_path, "a", encoding="utf-8") as f:
                f.write(f"[{ts}]\n")
                f.write(prompt)
                f.write("\n\n")
        except Exception:
            pass


def main() -> None:
    root = tk.Tk()
    try:
        style = ttk.Style()
        if "vista" in style.theme_names():
            style.theme_use("vista")
    except Exception:
        pass
    app = TranslatorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
