"""与 Word / WPS 通信（COM）。每个线程调用前需要 CoInitialize，这里在每个函数内部处理。"""
import pythoncom
import win32com.client

# 依次尝试：Microsoft Word、WPS 文字
PROG_IDS = ["Word.Application", "KWPS.Application", "WPS.Application"]


class DocSnapshot:
    def __init__(self, name, head, before, after, total_len):
        self.name = name          # 文档名
        self.head = head          # 文档开头（通常含标题/设定）
        self.before = before      # 光标前的文本（续写依据）
        self.after = after        # 光标后的少量文本（判断是否在中间插写）
        self.total_len = total_len

    @property
    def key(self):
        """用于判断内容是否变化的指纹"""
        return (self.name, self.total_len, self.before[-300:])


def _get_app():
    for pid in PROG_IDS:
        try:
            return win32com.client.GetActiveObject(pid)
        except Exception:
            continue
    return None


def _clean(t: str) -> str:
    if not t:
        return ""
    # Word 段落符是 \r，统一为 \n；去掉表格/域等控制字符
    t = t.replace("\r\n", "\n").replace("\r", "\n").replace("\x07", "").replace("\x0b", "\n")
    return "".join(ch for ch in t if ch == "\n" or ch == "\t" or ord(ch) >= 32)


def read_active(context_chars=3000, head_chars=500):
    """读取当前活动文档。返回 DocSnapshot 或 None（未打开 Word / 无文档）。"""
    pythoncom.CoInitialize()
    try:
        app = _get_app()
        if app is None:
            return None
        try:
            if app.Documents.Count == 0:
                return None
            doc = app.ActiveDocument
        except Exception:
            return None

        end = doc.Content.End
        try:
            cursor = app.Selection.End
            # 光标不在当前文档时（极少见）兜底到末尾
            if cursor > end or cursor < 0:
                cursor = end
        except Exception:
            cursor = end

        start = max(0, cursor - context_chars)
        before = _clean(doc.Range(start, cursor).Text)
        after = _clean(doc.Range(cursor, min(end, cursor + 200)).Text)
        head = ""
        if start > head_chars:  # 只有上下文没覆盖开头时才额外带开头
            head = _clean(doc.Range(0, head_chars).Text)
        return DocSnapshot(doc.Name, head, before, after, end)
    finally:
        pythoncom.CoUninitialize()


def insert_at_cursor(text: str) -> bool:
    """在 Word 光标处插入文本。"""
    pythoncom.CoInitialize()
    try:
        app = _get_app()
        if app is None or app.Documents.Count == 0:
            return False
        sel = app.Selection
        sel.Collapse(0)  # wdCollapseEnd
        sel.TypeText(text)
        return True
    except Exception:
        return False
    finally:
        pythoncom.CoUninitialize()
