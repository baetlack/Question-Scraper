import hashlib
import json
import os
import re
import time
import traceback
from datetime import datetime
from pathlib import Path

from collections import Counter
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches
from openpyxl import Workbook
from selenium import webdriver
from chrome_env import locate_chrome, chrome_version
from driver_manager import create_chrome
from selenium.common.exceptions import (
    InvalidSessionIdException,
    NoSuchWindowException,
    SessionNotCreatedException,
    StaleElementReferenceException,
    TimeoutException,
    WebDriverException,
)
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait


class QuestionScraper:
    """基于 Selenium 的题库抓取器。

    兼容原脚本使用的 yxt* / yxtulcdsdk* 页面类名，同时提供若干通用后备定位器。
    """

    QUESTION_SELECTORS = [
        "[class*='question-stem']",
        "[class*='question-title']",
        "[class*='question-content']",
        "div.stem",
        "div.question",
        "div[data-rich-text]",
        "div.topic",
    ]

    OPTION_SELECTORS = [
        "span.yxtf-radio__label",
        "label[class*='radio']",
        "label[class*='checkbox']",
        "[class*='option-item']",
        "[class~='option']",
        "[class*='choice-item']",
        "[class*='answer-option']",
    ]

    RESULT_SELECTORS = [
        ".yxtulcdsdk-examing__result-line",
        "[class*='result-line']",
        "[class*='answer-result']",
        "[class*='correct-answer']",
    ]

    NEXT_KEYWORDS = ("下一题", "下一道", "下一题目")
    SUBMIT_KEYWORDS = ("提交答案", "确认答案", "检查答案", "查看答案")

    CHECKPOINT_PREFIX = "_题库抓取断点"
    FAILED_TYPE = "抓取失败"

    def __init__(
        self,
        headless=False,
        save_path=None,
        wait_timeout=8,
        login_event=None,
        stop_event=None,
        login_ready_callback=None,
        progress_callback=None,
        result_callback=None,
        max_retries=3,
        autosave_interval=10,
        resume_checkpoint=False,
        export_formats=None,
        capture_images=True,
        capture_formulas=True,
        capture_analysis=True,
    ):
        self.headless = headless
        self.login_event = login_event
        self.stop_event = stop_event
        self.login_ready_callback = login_ready_callback
        self.progress_callback = progress_callback
        self.result_callback = result_callback
        self.save_path = Path(save_path or os.getcwd()).expanduser().resolve()
        self.save_path.mkdir(parents=True, exist_ok=True)
        self.wait_timeout = max(3, int(wait_timeout))
        self.max_retries = max(1, int(max_retries))
        self.autosave_interval = max(1, int(autosave_interval))
        self.resume_checkpoint = bool(resume_checkpoint)
        self.export_formats = {str(x).lower() for x in (export_formats or {"excel", "word", "json"})}
        self.capture_images = bool(capture_images)
        self.capture_formulas = bool(capture_formulas)
        self.capture_analysis = bool(capture_analysis)

        self.questions_data = []
        self.failed_questions = []
        self.start_time = None
        self.driver = None
        self.task_url = ""
        self.total_questions = 0
        self.session_id = datetime.now().strftime("%Y%m%d_%H%M%S")
        self.result_excel = self.save_path / f"题库_{self.session_id}.xlsx"
        self.result_word = self.save_path / f"题库_{self.session_id}.docx"
        self.result_json = self.save_path / f"题库_{self.session_id}.json"
        self.media_dir = self.save_path / f"题库_{self.session_id}_media"
        if self.capture_images:
            self.media_dir.mkdir(parents=True, exist_ok=True)
        self.checkpoint_file = self.save_path / f"{self.CHECKPOINT_PREFIX}.json"
        self.last_autosave_processed = 0
        self.current_question_number = 0

        self.setup_driver()
        self.wait = WebDriverWait(self.driver, self.wait_timeout)

    def setup_driver(self):
        print("🔧 正在初始化 Chrome...")
        options = webdriver.ChromeOptions()
        options.add_argument("--disable-blink-features=AutomationControlled")
        options.add_experimental_option("excludeSwitches", ["enable-automation"])
        options.add_experimental_option("useAutomationExtension", False)
        options.add_argument("--start-maximized")
        options.add_argument("--disable-notifications")

        if self.headless:
            options.add_argument("--headless=new")
            options.add_argument("--window-size=1920,1080")

        try:
            chrome_path, version_hint = locate_chrome()
            if chrome_path:
                options.binary_location = chrome_path
            self.driver = create_chrome(options, chrome_version(chrome_path, version_hint) if chrome_path else "")
            self.driver.set_page_load_timeout(30)
            try:
                self.driver.execute_script(
                    "Object.defineProperty(navigator, 'webdriver', {get: () => undefined})"
                )
            except Exception:
                pass
            print("✅ Chrome 初始化成功")
        except SessionNotCreatedException as exc:
            if self.driver:
                try:
                    self.driver.quit()
                except Exception:
                    pass
            self.driver = None
            print("❌ Chrome 会话创建失败。")
            print("请确认 Chrome 已更新，并检查安全软件是否阻止 ChromeDriver。")
            raise RuntimeError(
                "无法创建 Chrome 会话。请更新 Chrome 后重试；如仍失败，请检查网络/代理/安全软件。"
            ) from exc
        except WebDriverException as exc:
            if self.driver:
                try:
                    self.driver.quit()
                except Exception:
                    pass
            self.driver = None
            print(f"❌ Chrome 初始化失败: {type(exc).__name__}: {exc}")
            print("请确认：")
            print("  1. 已安装 Google Chrome")
            print("  2. 首次运行时网络可访问 Selenium Manager 所需资源")
            print("  3. 系统代理/安全软件没有阻止 ChromeDriver")
            raise RuntimeError(
                "Chrome 启动失败。请确认已安装 Chrome，并检查网络、代理和安全软件。"
            ) from exc
        except Exception as exc:
            if self.driver:
                try:
                    self.driver.quit()
                except Exception:
                    pass
            self.driver = None
            print(f"❌ Chrome 初始化出现未知错误: {type(exc).__name__}: {exc}")
            raise RuntimeError(f"Chrome 初始化失败：{type(exc).__name__}: {exc}") from exc

    @staticmethod
    def _normalize_text(text):
        return re.sub(r"\s+", " ", (text or "")).strip()

    def _visible_elements(self, by, selector):
        try:
            elements = self.driver.find_elements(by, selector)
        except Exception:
            return []

        visible = []
        for element in elements:
            try:
                if element.is_displayed():
                    visible.append(element)
            except StaleElementReferenceException:
                continue
        return visible

    def _safe_click(self, element):
        try:
            self.driver.execute_script(
                "arguments[0].scrollIntoView({block:'center', inline:'nearest'});", element
            )
        except Exception:
            pass

        try:
            if element.is_displayed() and element.is_enabled():
                element.click()
                return True
        except Exception:
            pass

        try:
            self.driver.execute_script("arguments[0].click();", element)
            return True
        except Exception:
            return False

    @classmethod
    def checkpoint_path(cls, save_path, task_url):
        digest = hashlib.sha1(task_url.encode("utf-8", errors="ignore")).hexdigest()[:10]
        return Path(save_path) / f"{cls.CHECKPOINT_PREFIX}_{digest}.json"

    def _is_stopped(self):
        return bool(self.stop_event is not None and self.stop_event.is_set())

    def _sleep_interruptible(self, seconds):
        deadline = time.time() + max(0, float(seconds))
        while time.time() < deadline:
            if self._is_stopped():
                return False
            time.sleep(min(0.2, max(0, deadline - time.time())))
        return True

    def _safe_current_url(self):
        try:
            return self.driver.current_url if self.driver else ""
        except Exception:
            return ""

    @staticmethod
    def _is_fatal_driver_error(exc):
        if isinstance(exc, (InvalidSessionIdException, NoSuchWindowException)):
            return True
        if isinstance(exc, WebDriverException):
            text = str(exc).lower()
            fatal_markers = (
                "invalid session id",
                "session deleted",
                "chrome not reachable",
                "disconnected",
                "not connected to devtools",
                "target window already closed",
                "web view not found",
            )
            return any(marker in text for marker in fatal_markers)
        return False

    @staticmethod
    def _friendly_error(exc):
        if isinstance(exc, TimeoutException):
            return "页面加载或元素等待超时"
        if isinstance(exc, StaleElementReferenceException):
            return "网页元素已刷新，原元素引用失效"
        if isinstance(exc, (InvalidSessionIdException, NoSuchWindowException)):
            return "Chrome 窗口已关闭或浏览器会话失效"
        if isinstance(exc, WebDriverException):
            text = str(exc).replace("\n", " ").strip()
            return f"浏览器驱动异常：{text[:300]}"
        return f"{type(exc).__name__}: {exc}"

    def _atomic_write_json(self, path, data):
        path = Path(path)
        tmp = path.with_name(path.name + ".tmp")
        with tmp.open("w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
            f.flush()
            try:
                os.fsync(f.fileno())
            except OSError:
                pass
        os.replace(tmp, path)

    def _checkpoint_payload(
        self,
        next_question,
        total_questions,
        task_url,
        status="running",
        resume_stem="",
    ):
        return {
            "schema_version": 1,
            "status": status,
            "task_url": task_url,
            "total_questions": int(total_questions),
            "next_question": int(next_question),
            "completed_count": len(self.questions_data),
            "success_count": sum(1 for q in self.questions_data if q.get("抓取状态") == "成功"),
            "failed_count": sum(1 for q in self.questions_data if q.get("抓取状态") == "失败"),
            "questions_data": self.questions_data,
            "failed_questions": self.failed_questions,
            "session_id": self.session_id,
            "result_excel": str(self.result_excel),
            "result_word": str(self.result_word),
            "result_json": str(self.result_json),
            "media_dir": str(self.media_dir),
            "export_formats": sorted(self.export_formats),
            "capture_images": self.capture_images,
            "capture_formulas": self.capture_formulas,
            "capture_analysis": self.capture_analysis,
            "resume_url": self._safe_current_url(),
            "resume_stem": resume_stem or "",
            "updated_at": datetime.now().isoformat(timespec="seconds"),
        }

    def _save_checkpoint(
        self,
        next_question,
        total_questions,
        task_url,
        status="running",
        resume_stem="",
    ):
        payload = self._checkpoint_payload(
            next_question=next_question,
            total_questions=total_questions,
            task_url=task_url,
            status=status,
            resume_stem=resume_stem,
        )
        last_exc = None
        for attempt in range(1, 4):
            try:
                self._atomic_write_json(self.checkpoint_file, payload)
                return True
            except OSError as exc:
                last_exc = exc
                if attempt < 3:
                    time.sleep(0.2 * attempt)
        print(f"⚠️ 断点文件保存失败：{last_exc}")
        return False

    def _load_checkpoint(self, task_url):
        if not self.resume_checkpoint or not self.checkpoint_file.exists():
            return None
        try:
            with self.checkpoint_file.open("r", encoding="utf-8") as f:
                data = json.load(f)
        except (OSError, json.JSONDecodeError) as exc:
            print(f"⚠️ 断点文件无法读取，将从头开始：{exc}")
            return None

        if data.get("task_url") != task_url:
            print("⚠️ 断点网址与当前任务不一致，将从头开始。")
            return None
        if data.get("status") == "completed":
            return None

        questions = data.get("questions_data")
        if not isinstance(questions, list) or not questions:
            print("⚠️ 断点中没有已抓取数据，将从头开始。")
            return None

        try:
            failures = data.get("failed_questions")
            session_id = str(data.get("session_id") or self.session_id)
            result_excel = Path(
                data.get("result_excel") or (self.save_path / f"题库_{session_id}.xlsx")
            )
            result_word = Path(
                data.get("result_word") or (self.save_path / f"题库_{session_id}.docx")
            )
            result_json = Path(data.get("result_json") or (self.save_path / f"题库_{session_id}.json"))
            media_dir = Path(data.get("media_dir") or (self.save_path / f"题库_{session_id}_media"))
            next_question = max(1, int(data.get("next_question") or (len(questions) + 1)))
        except (TypeError, ValueError) as exc:
            print(f"⚠️ 断点元数据格式异常，将从头开始：{exc}")
            return None

        self.questions_data = questions
        self.failed_questions = failures if isinstance(failures, list) else []
        self.session_id = session_id
        self.result_excel = result_excel
        self.result_word = result_word
        self.result_json = result_json
        self.media_dir = media_dir
        if self.capture_images:
            self.media_dir.mkdir(parents=True, exist_ok=True)
        self.last_autosave_processed = len(self.questions_data)
        for restored_record in self.questions_data:
            self._emit_result(restored_record)
        print(
            f"♻️ 已恢复断点：已有 {len(self.questions_data)} 条记录，"
            f"将从第 {next_question} 题继续。"
        )
        return data

    def _emit_result(self, data):
        """把单题结果回调给 GUI；回调异常不能影响抓取主流程。"""
        if not self.result_callback or not isinstance(data, dict):
            return
        try:
            self.result_callback(dict(data))
        except Exception:
            pass

    def _clear_checkpoint(self):
        try:
            if self.checkpoint_file.exists():
                self.checkpoint_file.unlink()
                print("✅ 本次任务已完整结束，断点文件已清理。")
        except OSError as exc:
            print(f"⚠️ 已完成任务，但断点文件未能删除：{exc}")

    def _write_error_report(self, exc, question_number=None):
        path = self.save_path / f"题库_{self.session_id}_错误日志.txt"
        try:
            with path.open("a", encoding="utf-8") as f:
                f.write("=" * 70 + "\n")
                f.write(f"时间：{datetime.now().isoformat(timespec='seconds')}\n")
                f.write(f"任务网址：{self.task_url}\n")
                if question_number:
                    f.write(f"当前题号：{question_number}\n")
                f.write(f"当前页面：{self._safe_current_url()}\n")
                f.write(f"错误：{self._friendly_error(exc)}\n\n")
                f.write(traceback.format_exc())
                f.write("\n")
            print(f"🧾 详细错误日志已保存：{path}")
            return path
        except OSError as save_exc:
            print(f"⚠️ 错误日志保存失败：{save_exc}")
            return None

    def _record_failed_question(self, question_num, exc_or_message, attempts):
        message = (
            self._friendly_error(exc_or_message)
            if isinstance(exc_or_message, BaseException)
            else str(exc_or_message)
        )
        record = {
            "编号": question_num,
            "抓取状态": "失败",
            "题型": self.FAILED_TYPE,
            "题目": "",
            "正确答案": "",
            "解析": "",
            "公式": "",
            "图片": "",
            "错误信息": message,
        }
        self.failed_questions.append(
            {
                "编号": question_num,
                "尝试次数": attempts,
                "错误": message,
                "页面": self._safe_current_url(),
                "时间": datetime.now().isoformat(timespec="seconds"),
            }
        )
        return record

    def _question_data_is_complete(self, data):
        if not data or not isinstance(data, dict):
            return False, "未提取到题目数据"
        stem = self._normalize_text(data.get("题目", ""))
        if not stem or stem == "未找到完整题目":
            return False, "未找到可靠题干"
        question_type = self._normalize_text(data.get("题型", ""))
        if not question_type or question_type == "未知题型":
            return False, "未能可靠识别题型"
        if question_type in ("选择题", "多选题"):
            option_count = sum(1 for key in data if key.startswith("选项"))
            if option_count < 2:
                return False, "选择题选项提取不完整"
        answer = self._normalize_text(data.get("正确答案", ""))
        # 客观题必须拿到答案；填空/简答允许只抓到题目与解析，避免整题被判失败。
        if question_type in ("选择题", "多选题", "判断题"):
            bad_answers = ("", "未能点击选项", "未找到正确答案", "未知题型")
            if answer in bad_answers:
                return False, f"答案提取失败：{answer or '空'}"
        return True, ""

    def _process_question_with_retry(self, question_num):
        last_error = None
        for attempt in range(1, self.max_retries + 1):
            if self._is_stopped():
                return None, "stopped"
            if attempt > 1:
                print(f"  🔄 第 {attempt}/{self.max_retries} 次重试…")
                if not self._sleep_interruptible(min(1.5 * (attempt - 1), 3.0)):
                    return None, "stopped"
            try:
                data = self.get_current_question_data(question_num)
                complete, reason = self._question_data_is_complete(data)
                if complete:
                    data["抓取状态"] = "成功"
                    data.setdefault("错误信息", "")
                    return data, None
                last_error = reason
                print(f"  ⚠️ 本次提取不完整：{reason}")
            except Exception as exc:
                last_error = exc
                print(
                    f"  ⚠️ 第 {attempt}/{self.max_retries} 次处理失败："
                    f"{self._friendly_error(exc)}"
                )
                if self._is_fatal_driver_error(exc):
                    raise

        failed = self._record_failed_question(question_num, last_error or "未知错误", self.max_retries)
        print(f"  ❌ 本题连续失败 {self.max_retries} 次，已记录并跳过。")
        return failed, last_error

    def _click_next_with_retry(self, previous_stem):
        for attempt in range(1, self.max_retries + 1):
            if self._is_stopped():
                return False
            try:
                if self.click_next_question(previous_stem):
                    return True
            except Exception as exc:
                if self._is_fatal_driver_error(exc):
                    raise
                print(
                    f"  ⚠️ 下一题按钮第 {attempt}/{self.max_retries} 次尝试异常："
                    f"{self._friendly_error(exc)}"
                )
            if attempt < self.max_retries:
                print(f"  🔄 未成功进入下一题，准备第 {attempt + 1} 次尝试…")
                if not self._sleep_interruptible(1.0):
                    return False
        return False

    def _autosave_if_needed(self, processed_count, force=False):
        if not self.questions_data:
            return
        due = processed_count - self.last_autosave_processed >= self.autosave_interval
        if not force and not due:
            return
        saved = []
        try:
            if "excel" in self.export_formats:
                self._write_excel(self.result_excel)
                saved.append("Excel")
            if "json" in self.export_formats:
                self._write_json(self.result_json)
                saved.append("JSON")
            if "word" in self.export_formats and (force or self.export_formats == {"word"}):
                self._write_word(self.result_word)
                saved.append("Word")
            self.last_autosave_processed = processed_count
            if saved:
                print(f"💾 自动保存完成：已写入 {processed_count} 条记录（{' / '.join(saved)}）")
        except Exception as exc:
            print(f"⚠️ 自动保存失败：{self._friendly_error(exc)}")

    def login_manually(self, url, target_question=1):
        print("\n" + "=" * 50)
        print("🔐 请在浏览器中手动登录")
        print("=" * 50)

        nav_error = None
        for attempt in range(1, self.max_retries + 1):
            try:
                self.driver.get(url)
                nav_error = None
                break
            except TimeoutException as exc:
                nav_error = exc
                print(f"⚠️ 打开页面超时（{attempt}/{self.max_retries}），将重试。")
            except WebDriverException as exc:
                nav_error = exc
                if self._is_fatal_driver_error(exc):
                    raise
                print(
                    f"⚠️ 打开页面失败（{attempt}/{self.max_retries}）："
                    f"{self._friendly_error(exc)}"
                )
            if attempt < self.max_retries and not self._sleep_interruptible(1.5):
                return False

        if nav_error is not None:
            raise RuntimeError(
                "连续多次无法打开题库页面，请检查网络、网址或 Chrome 状态。"
            ) from nav_error

        if target_question > 1:
            print(f"请完成登录，并确认浏览器当前位于第 {target_question} 题。")
        else:
            print("请登录，并进入要抓取的第一道题页面。")

        if self.login_ready_callback:
            try:
                self.login_ready_callback(target_question)
            except TypeError:
                try:
                    self.login_ready_callback()
                except Exception:
                    pass
            except Exception:
                pass

        if self.login_event is not None:
            self.login_event.wait()
            if self._is_stopped():
                print("⏹ 用户在登录阶段停止了任务。")
                return False
        else:
            input("⏎ 确认目标题目已经显示后，按回车继续...")
        return True

    def scrape_questions(self, url, total_questions=50):
        self.start_time = time.time()
        self.task_url = url
        self.total_questions = int(total_questions)
        self.checkpoint_file = self.checkpoint_path(self.save_path, url)
        completed_normally = False
        interrupted_reason = ""
        start_question = 1
        next_question = 1
        last_resume_stem = ""

        checkpoint = self._load_checkpoint(url)
        if checkpoint:
            start_question = max(1, int(checkpoint.get("next_question", 1)))
            next_question = start_question
            last_resume_stem = str(checkpoint.get("resume_stem") or "")
            launch_url = str(checkpoint.get("resume_url") or url)
            checkpoint_total = int(checkpoint.get("total_questions") or total_questions)
            if checkpoint_total != total_questions:
                print(
                    f"ℹ️ 断点原计划为 {checkpoint_total} 题，本次按 {total_questions} 题继续。"
                )
        else:
            launch_url = url

        if start_question > total_questions:
            print("✅ 断点记录显示计划题目已全部处理，将直接整理已有结果。")
            completed_normally = True

        if self.progress_callback:
            try:
                self.progress_callback(min(start_question - 1, total_questions), total_questions)
            except Exception:
                pass

        run_status = "running"
        fatal_exc = None
        try:
            if not completed_normally:
                if not self.login_manually(launch_url, target_question=start_question):
                    run_status = "stopped"
                    return self._build_summary(run_status, interrupted_reason)

                if checkpoint and last_resume_stem:
                    current_stem = self.get_complete_question_stem(silent=True)
                    if current_stem and current_stem != last_resume_stem:
                        print(
                            "⚠️ 当前题干与断点记录不完全一致。"
                            f"请确认你确实位于第 {start_question} 题；程序将按当前页面继续。"
                        )

                print("\n🚀 开始抓取题目...")
                print("=" * 50)
                print(
                    f"🛡️ 稳定性设置：失败最多重试 {self.max_retries} 次；"
                    f"每 {self.autosave_interval} 条记录自动刷新所选轻量结果；每题保存断点。"
                )

                for question_num in range(start_question, total_questions + 1):
                    self.current_question_number = question_num
                    next_question = question_num

                    if self._is_stopped():
                        print("⏹ 检测到停止请求，结束抓取。")
                        run_status = "stopped"
                        break

                    print(f"\n📝 第 {question_num}/{total_questions} 题")
                    print("-" * 40)

                    question_data, question_error = self._process_question_with_retry(question_num)
                    if question_data is None and question_error == "stopped":
                        run_status = "stopped"
                        break

                    self.questions_data.append(question_data)
                    self._emit_result(question_data)
                    if question_data.get("抓取状态") == "成功":
                        print(
                            f"✅ 抓取成功 | 题型: {question_data.get('题型', '未知')} | "
                            f"答案: {question_data.get('正确答案', '未知')}"
                        )

                    next_question = question_num + 1
                    processed_count = len(self.questions_data)
                    self._save_checkpoint(
                        next_question=next_question,
                        total_questions=total_questions,
                        task_url=url,
                        status="running",
                        resume_stem="",
                    )
                    self._autosave_if_needed(processed_count)

                    if self.progress_callback:
                        try:
                            self.progress_callback(question_num, total_questions)
                        except Exception:
                            pass

                    if question_num >= total_questions:
                        completed_normally = True
                        run_status = "completed"
                        break

                    if self._is_stopped():
                        print("⏹ 检测到停止请求，结束抓取。")
                        run_status = "stopped"
                        break

                    previous_stem = question_data.get("题目", "")
                    if not self._click_next_with_retry(previous_stem):
                        interrupted_reason = (
                            f"第 {question_num} 题处理后，连续 {self.max_retries} 次"
                            "都未能进入下一题。"
                        )
                        print(f"⚠️ {interrupted_reason}")
                        run_status = "interrupted"
                        break

                    # 页面已成功移动后再次更新断点。这样意外退出时，恢复 URL/题干更接近下一题。
                    resume_stem = self.get_complete_question_stem(silent=True)
                    self._save_checkpoint(
                        next_question=next_question,
                        total_questions=total_questions,
                        task_url=url,
                        status="running",
                        resume_stem=resume_stem,
                    )

                if completed_normally:
                    run_status = "completed"
                elif self._is_stopped():
                    run_status = "stopped"
                elif run_status == "running":
                    run_status = "interrupted"

            elapsed = time.time() - self.start_time
            print(f"\n⏱️ 总耗时: {elapsed:.2f} 秒")

        except Exception as exc:
            fatal_exc = exc
            run_status = "error"
            interrupted_reason = self._friendly_error(exc)
            print(f"\n❌ 抓取任务发生致命错误：{interrupted_reason}")
            self._write_error_report(exc, self.current_question_number or next_question)
            raise
        finally:
            # 无论正常、停止还是异常，都尽力把内存里的数据落盘。
            try:
                self._autosave_if_needed(len(self.questions_data), force=True)
            except Exception as exc:
                print(f"⚠️ 结束前自动保存失败：{self._friendly_error(exc)}")

            results_saved = False
            try:
                results_saved = bool(self.save_results())
            except Exception as exc:
                print(f"❌ 最终结果保存异常：{self._friendly_error(exc)}")
                if fatal_exc is None:
                    self._write_error_report(exc, self.current_question_number or next_question)

            if run_status == "completed" and results_saved:
                self._clear_checkpoint()
            else:
                if run_status == "completed" and not results_saved:
                    run_status = "interrupted"
                    interrupted_reason = (
                        "题目已处理完成，但所选输出格式没有全部保存成功。"
                        "断点已保留；请关闭可能占用结果文件的程序后再续抓/重试。"
                    )
                    print(f"⚠️ {interrupted_reason}")
                if self.questions_data:
                    self._save_checkpoint(
                        next_question=max(1, next_question),
                        total_questions=total_questions,
                        task_url=url,
                        status=run_status,
                        resume_stem=self.get_complete_question_stem(silent=True)
                        if self.driver and run_status != "error"
                        else "",
                    )
                    print(f"💾 已保留断点：下次可从第 {max(1, next_question)} 题继续。")
                else:
                    try:
                        self.checkpoint_file.unlink(missing_ok=True)
                    except OSError:
                        pass
                    print("ℹ️ 当前还没有已抓取数据，因此不创建空断点。")

            if self.driver:
                try:
                    self.driver.quit()
                except Exception:
                    pass

        return self._build_summary(run_status, interrupted_reason)

    def _build_summary(self, status, reason=""):
        success_count = sum(1 for q in self.questions_data if q.get("抓取状态") == "成功")
        failed_count = sum(1 for q in self.questions_data if q.get("抓取状态") == "失败")
        return {
            "status": status,
            "reason": reason,
            "processed": len(self.questions_data),
            "success": success_count,
            "failed": failed_count,
            "total": self.total_questions,
            "excel": str(self.result_excel),
            "word": str(self.result_word),
            "json": str(self.result_json),
            "media": str(self.media_dir),
            "checkpoint": str(self.checkpoint_file),
        }

    def get_current_question_data(self, question_num):
        stem = self.wait_for_question_stem()
        question_type = self.detect_question_type()

        data = {
            "编号": question_num,
            "题型": question_type,
            "题目": stem,
        }

        if question_type in ("选择题", "多选题", "判断题"):
            option_data = self.get_choice_options()
            if question_type != "判断题" or option_data:
                data.update(option_data)

        if self.capture_formulas:
            formulas = self.extract_formulas()
            data["_formulas"] = formulas
            data["公式"] = "\n".join(
                f"{item.get('位置', '题目')}：{item.get('LaTeX') or item.get('文本', '')}"
                for item in formulas if item.get('LaTeX') or item.get('文本')
            )
        else:
            data["公式"] = ""

        if self.capture_images:
            media = self.capture_question_images(question_num)
            data["_media"] = media
            data["图片"] = "\n".join(item.get("相对路径", "") for item in media if item.get("相对路径"))
        else:
            data["图片"] = ""

        existing_answer = self.get_real_correct_answer(timeout=0.6)
        if existing_answer:
            answer = existing_answer
        elif question_type in ("选择题", "多选题", "判断题"):
            answer = self.click_and_get_correct_answer(question_type)
        else:
            # 填空/简答不随意填写内容，只尝试“查看答案/提交”后读取参考答案。
            self.click_submit_answer_button()
            answer = self.get_real_correct_answer(timeout=min(self.wait_timeout, 3)) or ""
        data["正确答案"] = answer

        data["解析"] = self.get_answer_analysis(timeout=2.5) if self.capture_analysis else ""
        return data

    def _candidate_content_elements(self):
        elements = []
        seen = set()
        for selector in self.QUESTION_SELECTORS + self.OPTION_SELECTORS:
            for element in self._visible_elements(By.CSS_SELECTOR, selector):
                try:
                    key = element.id
                except Exception:
                    key = None
                if key and key in seen:
                    continue
                if key:
                    seen.add(key)
                elements.append(element)
        return elements

    def capture_question_images(self, question_num):
        """保存题干/选项中的可见图片截图，避免鉴权 URL 或 blob 图片丢失。"""
        self.media_dir.mkdir(parents=True, exist_ok=True)
        image_elements = []
        seen = set()
        for container in self._candidate_content_elements():
            try:
                candidates = container.find_elements(By.CSS_SELECTOR, "img, canvas")
            except Exception:
                continue
            for el in candidates:
                try:
                    if not el.is_displayed():
                        continue
                    key = el.id
                    size = el.size
                    if size.get("width", 0) < 8 or size.get("height", 0) < 8:
                        continue
                except Exception:
                    continue
                if key not in seen:
                    seen.add(key)
                    image_elements.append(el)
        # 某些站点题目本身就是图片，题干容器可能抓不到；补充带 question/stem/option 祖先的 img。
        if not image_elements:
            xpath = "//img[ancestor::*[contains(@class,'question') or contains(@class,'stem') or contains(@class,'option')]]"
            image_elements = self._visible_elements(By.XPATH, xpath)

        result = []
        for index, element in enumerate(image_elements[:20], 1):
            filename = f"q{int(question_num):04d}_img_{index:02d}.png"
            path = self.media_dir / filename
            try:
                element.screenshot(str(path))
                src = element.get_attribute("src") or ""
                alt = element.get_attribute("alt") or ""
                result.append({
                    "相对路径": str(path.relative_to(self.save_path)),
                    "文件名": filename,
                    "原始地址": src,
                    "替代文本": alt,
                })
            except Exception as exc:
                print(f"  ⚠️ 第 {index} 张题目图片保存失败：{self._friendly_error(exc)}")
        if result:
            print(f"  🖼️ 已保存 {len(result)} 张题目/选项图片")
        return result

    def extract_formulas(self):
        selectors = [
            "math", ".MathJax", "mjx-container", ".katex", ".katex-mathml",
            "[data-latex]", "[data-tex]", "[data-math]"
        ]
        result, seen = [], set()
        for container in self._candidate_content_elements():
            for selector in selectors:
                try:
                    elements = container.find_elements(By.CSS_SELECTOR, selector)
                except Exception:
                    continue
                for el in elements:
                    try:
                        latex = (el.get_attribute("data-latex") or el.get_attribute("data-tex") or
                                 el.get_attribute("data-math") or el.get_attribute("alttext") or "")
                        if not latex:
                            annotations = el.find_elements(By.CSS_SELECTOR, "annotation[encoding='application/x-tex']")
                            if annotations:
                                latex = annotations[0].get_attribute("textContent") or annotations[0].text
                        text = self._normalize_text(el.get_attribute("aria-label") or el.text or "")
                    except Exception:
                        continue
                    value = self._normalize_text(latex or text)
                    if not value or value in seen:
                        continue
                    seen.add(value)
                    result.append({"位置": "题目/选项", "LaTeX": latex.strip(), "文本": text})
                    if len(result) >= 30:
                        return result
        return result

    def _scan_analysis_once(self):
        selectors = [
            "[class*='analysis']", "[class*='explanation']", "[class*='解析']",
            "[class*='answer-detail']", "[class*='solution']"
        ]
        for selector in selectors:
            for el in self._visible_elements(By.CSS_SELECTOR, selector):
                try:
                    text = self._normalize_text(el.text)
                except Exception:
                    continue
                if 2 <= len(text) <= 5000 and any(k in text for k in ("解析", "详解", "解答", "答案说明", "考点")):
                    return re.sub(r"^(答案)?解析\s*[：:]?\s*", "", text).strip()
        xpath = "//*[contains(normalize-space(.),'答案解析') or contains(normalize-space(.),'题目解析') or contains(normalize-space(.),'参考解析')]"
        for el in reversed(self._visible_elements(By.XPATH, xpath)):
            try:
                text = self._normalize_text(el.text)
            except Exception:
                continue
            if 2 <= len(text) <= 5000:
                return re.sub(r"^(答案|题目|参考)?解析\s*[：:]?\s*", "", text).strip()
        return ""

    def get_answer_analysis(self, timeout=2.5):
        try:
            return WebDriverWait(self.driver, max(0.5, float(timeout)), poll_frequency=0.2).until(
                lambda _: self._scan_analysis_once() or False
            )
        except TimeoutException:
            return ""

    def wait_for_question_stem(self):
        try:
            return WebDriverWait(self.driver, self.wait_timeout).until(
                lambda _: self.get_complete_question_stem(silent=True) or False
            )
        except TimeoutException:
            stem = self.get_complete_question_stem(silent=True)
            return stem or "未找到完整题目"

    def get_complete_question_stem(self, silent=False):
        # 先按较精确的 selector 顺序查找；每组中取第一个可信的可见元素。
        for selector in self.QUESTION_SELECTORS:
            for element in self._visible_elements(By.CSS_SELECTOR, selector):
                try:
                    text = self._normalize_text(element.text)
                except StaleElementReferenceException:
                    continue

                if self._looks_like_question_stem(text):
                    return text
                # 图片题可能几乎没有可见文字。只要可信题干容器中存在可见图片/画布，就保留占位题干。
                try:
                    visuals = element.find_elements(By.CSS_SELECTOR, "img, canvas")
                    visible_visuals = [v for v in visuals if v.is_displayed()]
                    if visible_visuals:
                        alts = [self._normalize_text(v.get_attribute("alt") or "") for v in visible_visuals]
                        alts = [x for x in alts if x]
                        return " ".join(alts) if alts else "[图片题目]"
                except Exception:
                    pass

        if not silent:
            print("  ⚠️ 未找到可靠的题干元素")
        return ""

    @staticmethod
    def _looks_like_question_stem(text):
        if len(text) < 2:
            return False
        if text in ("正确", "错误", "上一题", "下一题", "提交答案"):
            return False
        if "正确答案" in text and len(text) < 80:
            return False
        if re.match(r"^[A-H][\.、\)）:]\s*", text, flags=re.I):
            return False
        # 含多个明显的 A/B/C/D 行时通常是整个选项容器，而非题干。
        option_markers = len(re.findall(r"(?:^|\s)[A-H][\.、\)）:]", text, flags=re.I))
        if option_markers >= 3:
            return False
        return True

    def detect_question_type(self):
        type_xpath = (
            "//*[contains(normalize-space(.), '判断题') or contains(normalize-space(.), '单选题') or "
            "contains(normalize-space(.), '选择题') or contains(normalize-space(.), '多选题') or "
            "contains(normalize-space(.), '填空题') or contains(normalize-space(.), '简答题') or "
            "contains(normalize-space(.), '问答题') or contains(normalize-space(.), '主观题')]"
        )
        for element in self._visible_elements(By.XPATH, type_xpath):
            try:
                text = self._normalize_text(element.text)
            except StaleElementReferenceException:
                continue
            if not text or len(text) > 120:
                continue
            if "判断题" in text: return "判断题"
            if "多选题" in text: return "多选题"
            if "填空题" in text: return "填空题"
            if any(x in text for x in ("简答题", "问答题", "主观题")): return "简答题"
            if "单选题" in text or "选择题" in text: return "选择题"

        option_texts = self._get_visible_option_texts()
        normalized = {self._normalize_text(x) for x in option_texts}
        if "正确" in normalized and "错误" in normalized:
            return "判断题"
        if self._visible_elements(By.CSS_SELECTOR, "input[type='checkbox']"):
            return "多选题"
        if len(option_texts) >= 2 or self._visible_elements(By.CSS_SELECTOR, "input[type='radio']"):
            return "选择题"
        if self._visible_elements(By.CSS_SELECTOR, "textarea, [contenteditable='true']"):
            return "简答题"
        text_inputs = self._visible_elements(By.CSS_SELECTOR, "input[type='text'], input:not([type])")
        if text_inputs:
            return "填空题"
        return "未知题型"

    def _get_visible_option_texts(self):
        for selector in self.OPTION_SELECTORS:
            texts = []
            seen = set()
            for element in self._visible_elements(By.CSS_SELECTOR, selector):
                try:
                    text = self._normalize_text(element.text)
                except StaleElementReferenceException:
                    continue
                if not text:
                    try:
                        visuals = [v for v in element.find_elements(By.CSS_SELECTOR, "img, canvas") if v.is_displayed()]
                        if visuals:
                            alts = [self._normalize_text(v.get_attribute("alt") or "") for v in visuals]
                            text = " ".join(x for x in alts if x) or "[图片选项]"
                    except Exception:
                        pass
                if not self._looks_like_option(text):
                    continue
                key = text.casefold()
                if key not in seen:
                    seen.add(key)
                    texts.append(text)
            if len(texts) >= 2:
                return texts
        return []

    @staticmethod
    def _looks_like_option(text):
        if not text or len(text) > 500:
            return False
        if text in ("上一题", "下一题", "提交答案", "确认答案", "查看答案"):
            return False
        if "正确答案" in text:
            return False
        # 父级容器常把多个选项一次性拼进 text；有多个选项标记时排除。
        markers = len(re.findall(r"(?:^|\s)[A-H][\.、\)）:]", text, flags=re.I))
        if markers >= 2:
            return False
        return True

    def get_choice_options(self):
        texts = self._get_visible_option_texts()
        data = {}

        for index, text in enumerate(texts[:8]):
            match = re.match(r"^([A-H])[\.、\)）:]?\s*(.*)$", text, flags=re.I)
            if match:
                letter = match.group(1).upper()
                content = match.group(2).strip()
                display = f"{letter}. {content}" if content else letter
            else:
                letter = chr(65 + index)
                display = f"{letter}. {text}"
            data[f"选项{letter}"] = display

        if not data:
            print("  ⚠️ 未提取到选择题选项")
        return data

    def _find_clickable_option_elements(self):
        for selector in self.OPTION_SELECTORS:
            candidates = []
            for element in self._visible_elements(By.CSS_SELECTOR, selector):
                try:
                    text = self._normalize_text(element.text)
                    enabled = element.is_enabled()
                except StaleElementReferenceException:
                    continue
                if not text:
                    try:
                        visuals = [v for v in element.find_elements(By.CSS_SELECTOR, "img, canvas") if v.is_displayed()]
                        if visuals:
                            alts = [self._normalize_text(v.get_attribute("alt") or "") for v in visuals]
                            text = " ".join(x for x in alts if x) or "[图片选项]"
                    except Exception:
                        pass
                if enabled and self._looks_like_option(text):
                    candidates.append((element, text))
            if len(candidates) >= 2:
                return candidates
        inputs = self._visible_elements(By.CSS_SELECTOR, "input[type='radio'], input[type='checkbox']")
        return [(element, "") for element in inputs]

    def click_choice_option(self):
        candidates = self._find_clickable_option_elements()
        if not candidates:
            return False
        return self._safe_click(candidates[0][0])

    def click_judgment_option(self):
        candidates = self._find_clickable_option_elements()
        if not candidates:
            return False

        for element, text in candidates:
            if self._normalize_text(text) == "正确" or "正确" in self._normalize_text(text):
                if self._safe_click(element):
                    return True
        return self._safe_click(candidates[0][0])

    def click_and_get_correct_answer(self, question_type):
        if question_type == "判断题":
            clicked = self.click_judgment_option()
        elif question_type in ("选择题", "多选题"):
            clicked = self.click_choice_option()
        else:
            print("  ⚠️ 未知题型，不自动点击答案")
            return "未知题型"

        if not clicked:
            return "未能点击选项"

        # 有些练习页点选后立即显示答案；先短等待一次。
        answer = self.get_real_correct_answer(timeout=2)
        if answer:
            return answer

        # 另一些页面需要“提交答案/查看答案”等按钮才展示结果。
        if self.click_submit_answer_button():
            answer = self.get_real_correct_answer(timeout=self.wait_timeout)
            if answer:
                return answer

        return "未找到正确答案"

    def click_submit_answer_button(self):
        xpath = "//*[(self::button or @role='button' or self::a)]"
        for element in self._visible_elements(By.XPATH, xpath):
            try:
                text = self._normalize_text(element.text)
                enabled = element.is_enabled()
            except StaleElementReferenceException:
                continue
            if enabled and any(keyword in text for keyword in self.SUBMIT_KEYWORDS):
                print(f"  ℹ️ 检测到“{text}”，尝试提交以显示正确答案")
                return self._safe_click(element)
        return False

    @staticmethod
    def _extract_answer_from_text(text):
        compact = re.sub(r"\s+", " ", text or "").strip()
        if not compact:
            return ""
        m = re.search(r"(?:正确答案|参考答案|标准答案|答案)\s*[：:]?\s*(.+)", compact, flags=re.I)
        payload = (m.group(1) if m else compact).strip()
        # 常见结果行会把“你的答案 / 解析 / 得分”拼在正确答案后面，先截断这些附加字段。
        payload = re.split(r"(?:你的答案|我的答案|答案解析|题目解析|解析|得分|收藏|上一题|下一题)\s*[：:]?", payload, maxsplit=1)[0].strip()
        if len(payload) > 1500:
            payload = payload[:1500]
        no_space = re.sub(r"\s+", "", payload)
        if "正确" in no_space and not re.search(r"[A-H]", no_space, flags=re.I):
            return "正确"
        if "错误" in no_space and not re.search(r"[A-H]", no_space, flags=re.I):
            return "错误"
        # 只有答案区域明显是字母选择时才归一化为 ABC，避免简答文本中的英文字母被误判。
        if re.fullmatch(r"[A-Ha-h\s,，、;/|]+", payload):
            letters = re.findall(r"[A-H]", payload.upper())
            unique = []
            for letter in letters:
                if letter not in unique: unique.append(letter)
            if unique: return "".join(unique)
        return payload if m else ""

    def _scan_answer_once(self):
        # 1) 原网站专用结构优先。
        for line in self._visible_elements(By.CSS_SELECTOR, ".yxtulcdsdk-examing__result-line"):
            try:
                line_text = self._normalize_text(line.text)
            except StaleElementReferenceException:
                continue
            if not any(k in line_text for k in ("正确答案", "参考答案", "标准答案")):
                continue

            right_parts = []
            try:
                right_parts = line.find_elements(
                    By.CSS_SELECTOR, ".yxtulcdsdk-examing__result-line-right"
                )
            except Exception:
                pass

            for part in right_parts:
                try:
                    answer = self._extract_answer_from_text(part.text)
                except StaleElementReferenceException:
                    continue
                if answer:
                    return answer

            answer = self._extract_answer_from_text(line_text)
            if answer:
                return answer

        # 2) 通用结果区域。
        for selector in self.RESULT_SELECTORS[1:]:
            for element in self._visible_elements(By.CSS_SELECTOR, selector):
                try:
                    text = self._normalize_text(element.text)
                except StaleElementReferenceException:
                    continue
                if any(k in text for k in ("正确答案", "参考答案", "标准答案", "答案")):
                    answer = self._extract_answer_from_text(text)
                    if answer:
                        return answer

        # 3) 最后只搜索含“正确答案”的可见元素，限制文本长度避免抓整个页面。
        xpath = "//*[contains(normalize-space(.), '正确答案') or contains(normalize-space(.), '参考答案') or contains(normalize-space(.), '标准答案')]"
        matches = self._visible_elements(By.XPATH, xpath)
        for element in reversed(matches):
            try:
                text = self._normalize_text(element.text)
            except StaleElementReferenceException:
                continue
            if 0 < len(text) <= 1800:
                answer = self._extract_answer_from_text(text)
                if answer:
                    return answer

        return ""

    def get_real_correct_answer(self, timeout=None):
        timeout = self.wait_timeout if timeout is None else max(0.5, float(timeout))
        try:
            return WebDriverWait(self.driver, timeout, poll_frequency=0.2).until(
                lambda _: self._scan_answer_once() or False
            )
        except TimeoutException:
            return ""

    def click_next_question(self, previous_stem=""):
        if self.stop_event is not None and self.stop_event.is_set():
            return False

        candidate_elements = []

        # 精确文本优先。
        for keyword in self.NEXT_KEYWORDS:
            xpath = (
                "//*[self::button or self::a or @role='button']"
                f"[contains(normalize-space(.), '{keyword}')]"
            )
            candidate_elements.extend(self._visible_elements(By.XPATH, xpath))

        # 兼容原脚本常见 class。
        for selector in (".next-btn", ".next", ".next-question"):
            candidate_elements.extend(self._visible_elements(By.CSS_SELECTOR, selector))

        seen = set()
        for element in candidate_elements:
            try:
                element_id = element.id
                text = self._normalize_text(element.text)
                enabled = element.is_enabled()
            except StaleElementReferenceException:
                continue
            if element_id in seen or not enabled:
                continue
            seen.add(element_id)
            if text and not any(keyword in text for keyword in self.NEXT_KEYWORDS):
                continue

            old_url = self.driver.current_url
            if not self._safe_click(element):
                continue

            # 成功点击后，等待 URL 或题干发生变化。
            if previous_stem:
                try:
                    WebDriverWait(self.driver, self.wait_timeout, poll_frequency=0.2).until(
                        lambda _: self.driver.current_url != old_url
                        or (
                            (new_stem := self.get_complete_question_stem(silent=True))
                            and new_stem != previous_stem
                        )
                    )
                except TimeoutException:
                    print("  ⚠️ 已点击下一题，但未检测到题干变化；将继续尝试读取当前页面")
            else:
                try:
                    WebDriverWait(self.driver, 2).until(
                        lambda _: self.driver.current_url != old_url
                        or bool(self.get_complete_question_stem(silent=True))
                    )
                except TimeoutException:
                    pass
            return True

        return False

    def _ordered_columns(self):
        base_columns = ["编号", "抓取状态", "题型", "题目"]
        option_columns = sorted(
            {key for question in self.questions_data for key in question.keys() if key.startswith("选项")},
            key=lambda name: name.replace("选项", ""),
        )
        return base_columns + option_columns + ["正确答案", "解析", "公式", "图片", "错误信息"]

    def _write_excel(self, excel_file):
        excel_file = Path(excel_file); excel_file.parent.mkdir(parents=True, exist_ok=True)
        temp_file = excel_file.with_name(excel_file.stem + ".autosave_tmp" + excel_file.suffix)
        ordered = self._ordered_columns()
        workbook = Workbook(); worksheet = workbook.active; worksheet.title = "题库"
        worksheet.append(ordered)
        for question in self.questions_data:
            worksheet.append([question.get(column, "") for column in ordered])
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions
        for column_cells in worksheet.columns:
            max_len = max((len(str(c.value or "")) for c in column_cells), default=0)
            worksheet.column_dimensions[column_cells[0].column_letter].width = min(max(max_len + 2, 10), 60)
        try:
            workbook.save(temp_file); os.replace(temp_file, excel_file)
        finally:
            try: workbook.close()
            except Exception: pass
            if temp_file.exists():
                try: temp_file.unlink()
                except OSError: pass

    def _json_safe_question(self, q):
        item = dict(q)
        item["图片详情"] = item.pop("_media", item.get("图片详情", []))
        item["公式详情"] = item.pop("_formulas", item.get("公式详情", []))
        return item

    def _write_json(self, json_file):
        payload = {
            "schema_version": 2,
            "tool": "题库抓取工具",
            "generated_at": datetime.now().isoformat(timespec="seconds"),
            "task_url": self.task_url,
            "total": self.total_questions,
            "processed": len(self.questions_data),
            "questions": [self._json_safe_question(q) for q in self.questions_data],
        }
        self._atomic_write_json(Path(json_file), payload)

    def _add_media_to_word(self, doc, q):
        media = q.get("_media") or []
        for item in media:
            rel = item.get("相对路径", "") if isinstance(item, dict) else str(item)
            if not rel: continue
            path = self.save_path / rel
            if not path.exists(): continue
            try:
                doc.add_picture(str(path), width=Inches(5.6))
                p = doc.paragraphs[-1]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            except Exception as exc:
                doc.add_paragraph(f"   【图片】{rel}（嵌入失败：{self._friendly_error(exc)}）")

    def _write_word(self, word_file):
        word_file = Path(word_file); word_file.parent.mkdir(parents=True, exist_ok=True)
        temp_file = word_file.with_name(word_file.stem + ".autosave_tmp" + word_file.suffix)
        doc = Document(); title = doc.add_heading("题库整理", 0); title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        groups = [
            ("选择题", "单项选择题"), ("多选题", "多项选择题"), ("判断题", "判断题"),
            ("填空题", "填空题"), ("简答题", "简答题 / 主观题"), ("未知题型", "其他题型"),
            (self.FAILED_TYPE, "抓取失败题目"),
        ]
        section_index = 0; chinese_nums = ["一","二","三","四","五","六","七","八"]
        for question_type, heading_text in groups:
            questions = [q for q in self.questions_data if q.get("题型") == question_type]
            if not questions: continue
            section_index += 1; number = chinese_nums[min(section_index-1, len(chinese_nums)-1)]
            doc.add_heading(f"{number}、{heading_text}（共{len(questions)}题）", level=1)
            for i, q in enumerate(questions, 1):
                original_number=q.get("编号", i)
                if question_type == self.FAILED_TYPE:
                    doc.add_paragraph(f"{i}. 原题号 {original_number}：抓取失败")
                    doc.add_paragraph(f"   【失败原因】{q.get('错误信息','')}"); doc.add_paragraph(); continue
                suffix=" （请判断正误）" if question_type=="判断题" else ""
                doc.add_paragraph(f"{i}. {q.get('题目','')}{suffix}")
                self._add_media_to_word(doc, q)
                for key in sorted([k for k in q.keys() if k.startswith("选项")], key=lambda name:name.replace("选项","")):
                    doc.add_paragraph(f"   {q[key]}")
                if q.get("公式"): doc.add_paragraph(f"   【公式】{q.get('公式')}")
                doc.add_paragraph(f"   【正确答案】{q.get('正确答案','')}")
                if q.get("解析"): doc.add_paragraph(f"   【解析】{q.get('解析')}")
                doc.add_paragraph()
        try:
            doc.save(temp_file); os.replace(temp_file, word_file)
        finally:
            if temp_file.exists():
                try: temp_file.unlink()
                except OSError: pass

    def save_results(self):
        if not self.questions_data:
            print("\n❌ 没有抓取到可保存的题目数据"); return False
        results = {}
        writers = {
            "excel": (self.result_excel, self._write_excel, "📊 Excel"),
            "word": (self.result_word, self._write_word, "📝 Word"),
            "json": (self.result_json, self._write_json, "🧩 JSON"),
        }
        for fmt in ("excel", "word", "json"):
            if fmt not in self.export_formats: continue
            path, writer, label = writers[fmt]
            try:
                writer(path); results[fmt] = True; print(f"{label} 已保存: {path}")
            except PermissionError as exc:
                results[fmt] = False; print(f"❌ {label} 保存失败：文件可能被占用。详情：{exc}")
            except Exception as exc:
                results[fmt] = False; print(f"❌ {label} 保存失败: {self._friendly_error(exc)}")
        print("\n📊 抓取统计:")
        success_count=sum(1 for q in self.questions_data if q.get("抓取状态")=="成功")
        failed_count=sum(1 for q in self.questions_data if q.get("抓取状态")=="失败")
        print(f"  已处理: {len(self.questions_data)} 题\n  成功: {success_count} 题\n  失败: {failed_count} 题")
        stats=Counter(q.get("题型","未知题型") for q in self.questions_data if q.get("抓取状态")!="失败")
        for type_name,count in stats.most_common(): print(f"  {type_name}: {count} 题")
        return bool(results) and all(results.values())


def main():
    import sys

    if len(sys.argv) < 2:
        print("请使用 main.py 启动程序，或传入题库 URL 进行调试。")
        return

    url = sys.argv[1]
    total = int(sys.argv[2]) if len(sys.argv) > 2 else 20
    scraper = QuestionScraper(headless=False)
    scraper.scrape_questions(url, total)


if __name__ == "__main__":
    main()
