"""OpenAI 兼容接口（DeepSeek / 通义千问 / Kimi / 智谱 / OpenAI / 本地 Ollama 等均可）。"""
import json
import requests

SYSTEM_PROMPT = (
    "你是一位资深的网络小说/文学小说写作搭档。你的任务是紧接着作者已写的文字，"
    "续写【一段】自然衔接的正文。要求：\n"
    "1. 严格保持原文的人称、时态、文风、用词习惯和叙事节奏；\n"
    "2. 从原文最后一个字之后直接接着写，不要重复原文，不要总结前文；\n"
    "3. 推进情节或深化人物，可以有细节描写、对话或心理活动，避免空泛套话；\n"
    "4. 只输出续写正文本身，不要任何解释、标题、引号包裹或“续写：”之类前缀；\n"
    "5. 篇幅约 {length} 字，只写一段。"
)


def build_messages(snap, cfg):
    sys_p = SYSTEM_PROMPT.format(length=cfg.get("paragraph_length", 200))
    notes = (cfg.get("story_notes") or "").strip()
    if notes:
        sys_p += "\n\n【作品设定 / 人物 / 大纲（作者提供，请遵守）】\n" + notes
    style = (cfg.get("extra_instruction") or "").strip()
    if style:
        sys_p += "\n\n【额外要求】\n" + style

    parts = []
    if snap.head:
        parts.append("【作品开头（供参考题材与设定）】\n" + snap.head + "\n……（中略）……")
    parts.append("【光标前的正文（请从最后一个字之后续写）】\n" + snap.before)
    if snap.after.strip():
        parts.append("【光标后已有的正文（续写内容需能衔接到这里）】\n" + snap.after)
    return [
        {"role": "system", "content": sys_p},
        {"role": "user", "content": "\n\n".join(parts)},
    ]


def stream_completion(messages, cfg, stop_flag=lambda: False):
    """生成器：逐块产出文本。出错抛出异常。"""
    base = cfg["api_base"].rstrip("/")
    url = base + "/chat/completions" if not base.endswith("/chat/completions") else base
    headers = {"Content-Type": "application/json"}
    if cfg.get("api_key"):
        headers["Authorization"] = "Bearer " + cfg["api_key"]
    body = {
        "model": cfg["model"],
        "messages": messages,
        "temperature": cfg.get("temperature", 0.9),
        "max_tokens": cfg.get("max_tokens", 800),
        "stream": True,
    }
    with requests.post(url, headers=headers, json=body, stream=True, timeout=(10, 120)) as r:
        if r.status_code != 200:
            raise RuntimeError(f"HTTP {r.status_code}: {r.text[:300]}")
        r.encoding = "utf-8"
        for line in r.iter_lines(decode_unicode=True):
            if stop_flag():
                return
            if not line or not line.startswith("data:"):
                continue
            data = line[5:].strip()
            if data == "[DONE]":
                return
            try:
                obj = json.loads(data)
                delta = obj["choices"][0].get("delta", {})
                # 推理模型的思考内容（reasoning_content）不展示
                piece = delta.get("content")
                if piece:
                    yield piece
            except (ValueError, KeyError, IndexError):
                continue
