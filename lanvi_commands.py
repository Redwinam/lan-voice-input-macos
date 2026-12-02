import re
from collections import deque
from dataclasses import dataclass

CLEAR_BACKSPACE_MAX = 200
HISTORY_MAX_LEN = 300


@dataclass
class CommandResult:
    handled: bool
    display_text: str = ""
    output: object = ""


class CommandProcessor:
    def __init__(self):
        self.paused = False
        self.history = deque(maxlen=HISTORY_MAX_LEN)
        self.alias = {"豆号": "逗号", "都好": "逗号", "据号": "句号", "聚好": "句号", "句点": "句号"}
        self.punc_map = {"逗号": "，", "句号": "。", "问号": "？", "感叹号": "！", "冒号": "：", "分号": "；", "顿号": "、"}

    def normalize(self, text: str) -> str:
        text = (text or "").strip()
        for k, v in self.alias.items():
            text = text.replace(k, v)
        return text

    def parse_delete_n(self, text: str):
        m = re.search(r"(删除|退格)\s*(\d+)\s*(个字|次)?", text)
        return int(m.group(2)) if m else None

    def handle(self, raw_text: str) -> CommandResult:
        text = self.normalize(raw_text)

        if text in ["暂停输入", "暂停", "停止输入"]:
            self.paused = True
            return CommandResult(True, "⏸ 已暂停输入", "")

        if text in ["继续输入", "继续", "恢复输入"]:
            self.paused = False
            return CommandResult(True, "▶️ 已恢复输入", "")

        if self.paused:
            return CommandResult(True, f"⏸(暂停中) {raw_text}", "")

        if text in ["换行", "回车", "下一行", "enter", "ENTER", "回车键", "enter键", "Enter"]:
            return CommandResult(True, "↩️ 换行", ("__ENTER__", 1))

        if text in ["tab", "TAB", "制表符", "制表", "tab键", "TAB键", "Tab"]:
            return CommandResult(True, "↹ TAB", ("__TAB__", 1))

        if text in ["esc", "ESC", "escape", "ESC键", "esc键", "Escape"]:
            return CommandResult(True, "⎋ ESC", ("__ESC__", 1))

        if text in self.punc_map:
            return CommandResult(True, f"⌨️ {text}", self.punc_map[text])

        if text in ["删除上一句", "撤回上一句", "撤销上一句", "删掉上一句"]:
            if not self.history:
                return CommandResult(True, "⚠️ 没有可删除的内容", "")
            last = self.history.pop()
            return CommandResult(True, f"⌫ 删除上一句：{last}", ("__BACKSPACE__", len(last)))

        n = self.parse_delete_n(text)
        if n is not None:
            return CommandResult(True, f"⌫ 删除 {n} 个字", ("__BACKSPACE__", n))

        if text in ["清空", "清除全部", "全部删除"]:
            return CommandResult(True, "🧹 清空", ("__BACKSPACE__", CLEAR_BACKSPACE_MAX))

        return CommandResult(False, raw_text, raw_text)

    def record_output(self, out: str):
        if out and out != "\n":
            out = str(out)
            if len(out) > 4000:
                out = out[:4000]
            self.history.append(out)
