# -*- coding: utf-8 -*-
"""PDF 转 Word 桌面工具。"""

import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from pdf2docx import Converter
from pdf2docx.converter import ConversionException


class ProgressConverter(Converter):
    """支持进度回调的 PDF 转换器。"""

    def parse_pages(self, **kwargs):
        """逐页解析 PDF，并在每页开始时触发进度回调。"""
        # 从配置中取出回调，避免传给 page.parse() 引发未知参数错误
        progress_callback = kwargs.pop('progress_callback', None)

        pages = [page for page in self._pages if not page.skip_parsing]
        num_pages = len(pages)

        for i, page in enumerate(pages, start=1):
            # 每页开始解析前报告进度（page 为当前页序号，total 为总页数）
            if progress_callback:
                progress_callback(i, num_pages)

            page_id = page.id + 1
            try:
                page.parse(**kwargs)
            except Exception as exc:
                if kwargs.get('raw_exceptions'):
                    raise
                if not kwargs.get('debug') and kwargs.get('ignore_page_error'):
                    continue
                raise ConversionException(
                    f'解析第 {page_id} 页时出错: {exc}'
                ) from exc

        return self


class PdfToWordApp:
    """PDF 转 Word 图形界面应用。"""

    WINDOW_WIDTH = 500
    WINDOW_HEIGHT = 300
    DEFAULT_OUTPUT_HINT = '默认：与 PDF 同目录'

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title('PDF 转 Word 工具')
        self.root.geometry(f'{self.WINDOW_WIDTH}x{self.WINDOW_HEIGHT}')
        self.root.resizable(False, False)

        # 当前选择的 PDF 路径
        self.pdf_path = tk.StringVar(value='')
        # 自定义保存目录（为空时使用 PDF 同目录）
        self._custom_output_dir = ''
        self.output_display = tk.StringVar(value=self.DEFAULT_OUTPUT_HINT)
        # 状态文字
        self.status_text = tk.StringVar(value='就绪')
        # 是否正在转换
        self.is_converting = False

        # 线程与主线程之间的进度消息队列
        self.progress_queue = queue.Queue()

        self._build_ui()
        self._poll_progress_queue()

    def _build_ui(self):
        """构建界面控件。"""
        main_frame = ttk.Frame(self.root, padding=16)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 标题
        title_label = ttk.Label(
            main_frame,
            text='PDF 转 Word 工具',
            font=('Microsoft YaHei UI', 16, 'bold')
        )
        title_label.pack(pady=(0, 12))

        # 文件路径区域
        path_frame = ttk.Frame(main_frame)
        path_frame.pack(fill=tk.X, pady=(0, 10))

        self.path_entry = ttk.Entry(
            path_frame,
            textvariable=self.pdf_path,
            state='readonly'
        )
        self.path_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))

        select_button = ttk.Button(
            path_frame,
            text='选择文件',
            command=self._select_pdf_file,
            width=10
        )
        select_button.pack(side=tk.RIGHT)

        # 保存位置区域
        output_frame = ttk.Frame(main_frame)
        output_frame.pack(fill=tk.X, pady=(0, 10))

        self.output_entry = ttk.Entry(
            output_frame,
            textvariable=self.output_display,
            state='readonly'
        )
        self.output_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))

        output_button_frame = ttk.Frame(output_frame)
        output_button_frame.pack(side=tk.RIGHT)

        select_output_button = ttk.Button(
            output_button_frame,
            text='选择目录',
            command=self._select_output_dir,
            width=8
        )
        select_output_button.pack(side=tk.LEFT, padx=(0, 4))

        reset_output_button = ttk.Button(
            output_button_frame,
            text='默认',
            command=self._reset_output_dir,
            width=5
        )
        reset_output_button.pack(side=tk.LEFT)

        # 进度条
        self.progress_bar = ttk.Progressbar(
            main_frame,
            orient=tk.HORIZONTAL,
            mode='determinate',
            maximum=100
        )
        self.progress_bar.pack(fill=tk.X, pady=(0, 6))

        # 状态标签
        self.status_label = ttk.Label(
            main_frame,
            textvariable=self.status_text,
            anchor=tk.CENTER
        )
        self.status_label.pack(fill=tk.X, pady=(0, 12))

        # 开始转换按钮（居中显眼）
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(fill=tk.X)

        self.convert_button = ttk.Button(
            button_frame,
            text='开始转换',
            command=self._start_convert,
            width=18
        )
        self.convert_button.pack(anchor=tk.CENTER)

    def _select_output_dir(self):
        """选择自定义保存目录。"""
        if self.is_converting:
            messagebox.showinfo('提示', '正在转换中，请稍候完成后再修改保存位置。')
            return

        folder_path = filedialog.askdirectory(title='选择 Word 文件保存目录')
        if folder_path:
            self._custom_output_dir = folder_path
            self.output_display.set(folder_path)

    def _reset_output_dir(self):
        """恢复为默认保存位置（与 PDF 同目录）。"""
        if self.is_converting:
            messagebox.showinfo('提示', '正在转换中，请稍候完成后再修改保存位置。')
            return

        self._custom_output_dir = ''
        self.output_display.set(self.DEFAULT_OUTPUT_HINT)

    def _resolve_docx_path(self, pdf_path: str) -> str:
        """根据用户设置解析 Word 输出路径。"""
        file_name = os.path.splitext(os.path.basename(pdf_path))[0] + '.docx'

        if self._custom_output_dir:
            return os.path.join(self._custom_output_dir, file_name)

        return os.path.splitext(pdf_path)[0] + '.docx'

    def _select_pdf_file(self):
        """打开文件对话框，选择单个 PDF 文件。"""
        if self.is_converting:
            messagebox.showinfo('提示', '正在转换中，请稍候完成后再选择文件。')
            return

        file_path = filedialog.askopenfilename(
            title='选择 PDF 文件',
            filetypes=[('PDF 文件', '*.pdf')]
        )
        if file_path:
            self.pdf_path.set(file_path)
            self.status_text.set('就绪')
            self.progress_bar['value'] = 0

    def _start_convert(self):
        """校验输入后，在后台线程启动转换。"""
        if self.is_converting:
            return

        pdf_path = self.pdf_path.get().strip()
        if not pdf_path:
            messagebox.showwarning('提示', '请先选择一个 PDF 文件。')
            return

        if not os.path.isfile(pdf_path):
            messagebox.showerror('错误', '所选文件不存在，请重新选择。')
            return

        if not pdf_path.lower().endswith('.pdf'):
            messagebox.showwarning('提示', '请选择扩展名为 .pdf 的文件。')
            return

        docx_path = self._resolve_docx_path(pdf_path)
        if self._custom_output_dir:
            if not os.path.isdir(self._custom_output_dir):
                messagebox.showerror('错误', '自定义保存目录不存在，请重新选择。')
                return
            if not os.access(self._custom_output_dir, os.W_OK):
                messagebox.showerror('错误', '自定义保存目录没有写入权限，请重新选择。')
                return

        self.is_converting = True
        self.convert_button.config(state=tk.DISABLED)
        self.status_text.set('准备转换...')
        self.progress_bar['value'] = 0

        worker = threading.Thread(
            target=self._convert_worker,
            args=(pdf_path, docx_path),
            daemon=True
        )
        worker.start()

    def _convert_worker(self, pdf_path: str, docx_path: str):
        """后台线程执行的实际转换逻辑。"""
        try:
            converter = ProgressConverter(pdf_path)

            def on_progress(page: int, total: int):
                """转换进度回调（在子线程中调用）。"""
                percent = int(page / total * 100) if total > 0 else 0
                self.progress_queue.put({
                    'type': 'progress',
                    'page': page,
                    'total': total,
                    'percent': percent
                })

            self.progress_queue.put({
                'type': 'status',
                'text': '正在转换，请稍候...'
            })

            converter.convert(
                docx_path,
                progress_callback=on_progress,
                multi_processing=False
            )
            converter.close()

            self.progress_queue.put({
                'type': 'success',
                'docx_path': os.path.abspath(docx_path)
            })

        except ConversionException as exc:
            self._enqueue_error(self._friendly_conversion_error(str(exc)))
        except PermissionError:
            self._enqueue_error('没有写入权限，请检查文件是否被占用或目录是否只读。')
        except OSError as exc:
            self._enqueue_error(f'文件操作失败：{exc}')
        except Exception as exc:
            self._enqueue_error(f'转换失败：{exc}')

    def _enqueue_error(self, message: str):
        """向主线程投递错误消息。"""
        self.progress_queue.put({
            'type': 'error',
            'message': message
        })

    @staticmethod
    def _friendly_conversion_error(raw_message: str) -> str:
        """将底层异常信息转换为用户可读的提示。"""
        lower_msg = raw_message.lower()

        if 'password' in lower_msg or 'encrypted' in lower_msg:
            return '该 PDF 已加密或需要密码，当前版本不支持加密文件转换。'
        if 'parsing page' in lower_msg or 'parse' in lower_msg:
            return f'PDF 文件可能已损坏或格式异常：{raw_message}'
        if 'no parsed pages' in lower_msg:
            return '未能解析任何页面，请确认 PDF 文件是否有效。'

        return raw_message

    def _poll_progress_queue(self):
        """主线程定时轮询队列，安全更新 GUI。"""
        try:
            while True:
                message = self.progress_queue.get_nowait()
                self._handle_progress_message(message)
        except queue.Empty:
            pass

        self.root.after(100, self._poll_progress_queue)

    def _handle_progress_message(self, message: dict):
        """根据队列消息更新界面或弹出提示。"""
        msg_type = message.get('type')

        if msg_type == 'progress':
            page = message['page']
            total = message['total']
            percent = message['percent']
            self.progress_bar['value'] = percent
            self.status_text.set(f'正在转换第 {page} 页，共 {total} 页')

        elif msg_type == 'status':
            self.status_text.set(message['text'])

        elif msg_type == 'success':
            self.progress_bar['value'] = 100
            self.status_text.set('转换完成')
            self.is_converting = False
            self.convert_button.config(state=tk.NORMAL)

            docx_path = message['docx_path']

            messagebox.showinfo(
                '转换成功',
                f'Word 文件已保存至：\n{docx_path}'
            )
            self._reveal_output_file(docx_path)

        elif msg_type == 'error':
            self.progress_bar['value'] = 0
            self.status_text.set('转换失败')
            self.is_converting = False
            self.convert_button.config(state=tk.NORMAL)
            messagebox.showerror('转换失败', message['message'])

    @staticmethod
    def _reveal_output_file(file_path: str):
        """在文件管理器中打开文件夹并选中生成的 Word 文件。"""
        try:
            normalized_path = os.path.normpath(file_path)
            if sys.platform.startswith('win'):
                subprocess.run(
                    ['explorer', '/select,', normalized_path],
                    check=False
                )
            elif sys.platform == 'darwin':
                subprocess.run(['open', '-R', normalized_path], check=False)
            else:
                folder_path = os.path.dirname(normalized_path)
                subprocess.run(['xdg-open', folder_path], check=False)
        except Exception:
            messagebox.showwarning(
                '提示',
                f'文件已生成，但无法自动打开并选中文件：\n{file_path}'
            )


def main():
    """程序入口。"""
    root = tk.Tk()
    PdfToWordApp(root)
    root.mainloop()


if __name__ == '__main__':
    main()
