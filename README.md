# Audio-Transcribe-Docx

一个基于本地 OpenAI Whisper 语音识别、大语言模型（LLM）语义纠错与结构化重构，以及 Python-Docx 自动化排版的智能会议纪要与语音转文字工具链。

本项目能将杂乱、多错别字的原始会议/问答语音，一键转化为排版精美、字体统一、逻辑清晰的专业 Word 文档（`.docx`）。

---

## 🌟 核心功能

1.  **本地高精度语音识别**：
    *   集成 **OpenAI Whisper** 模型进行本地离线推理，无需将音频上传至第三方云端，保障数据隐私与安全。
    *   自动处理音频文件解码与时长检测，默认在 CPU 上稳定运行，防止 GPU 推理溢出。
2.  **大语言模型语义纠错与重组**：
    *   **消除 ASR 识别通病**：自动识别并修正语音转写中的同音字错误（如将“五子系统”修正为“BOSS系统”，“套客”修正为“拓客”，“vmax”修正为“MiniMax”）。
    *   **口语过滤**：自动剔除冗余的语气词、口头禅及重复杂音（如长段重复的“AI AI AI”）。
    *   **结构化重构**：将松散的口语交流自动提炼为包含“会议背景/方案”、“核心问答 Q&A”及“下一步代办事项 (Todo List)”的专业标准会议纪要。
3.  **专业级 Word 排版与编译**：
    *   自动设置标准公文页边距（上下左右均为 1 英寸 / 2.54 cm）。
    *   支持多级标题、无序列表、有序列表以及加粗文本样式转换。
    *   **中西文字体完美统一**：通过操作底层 OpenXML Schema 属性（补全 `w:ascii`、`w:hAnsi` 和 `w:eastAsia`），彻底解决 `python-docx` 无法统一中文字体而导致回退为宋体的缺陷，实现**中英文、数字、标点全部统一为微软雅黑（Microsoft YaHei）**。

---

## 📂 项目结构

```text
├── LICENSE                 # GPL 3.0 开源许可证
├── README.md               # 项目使用说明
└── scripts/
    └── transcribe_helper.py # 核心 Python 执行脚本（包含转写与 DOCX 编译子命令）
```

---

## 🛠️ 安装与配置

### 1. 系统依赖项
运行本项目需要安装 `FFmpeg` 用于音频解封装，以及 `Whisper` 命令行工具。

*   **macOS** (使用 Homebrew 安装):
    ```bash
    brew install ffmpeg
    ```
*   **Python 及依赖库**：
    确保您的 Python 环境中已安装以下库：
    ```bash
    pip install python-docx
    ```
    *注：语音识别工具默认调用本地 `/opt/anaconda3/bin/whisper`，您也可以将其配置为系统 PATH 中的任意 Whisper 版本。*

---

## 🚀 使用指南

工具链支持模块化操作，主要分为**语音转写**和**文档编译**两个步骤。

### 第一步：语音转写 (Transcribe)
运行 Whisper CLI 将 `.m4a` 或其他格式的音频转写为带时间戳的原始文本：

```bash
python scripts/transcribe_helper.py transcribe \
    --audio "/path/to/your/audio.m4a" \
    --output-dir "./output" \
    --model "base" \
    --language "Chinese"
```

该命令将在指定输出目录生成 `.txt`、`.json`、`.srt` 等识别文件。

### 第二步：语义纠错与文本美化 (LLM Refinement)
将第一步生成的原始 `.txt` 文本，输入到您的 LLM（大语言模型）中，并配合以下提示词进行智能清洗与排版：

```text
提示词示例：
你是一个专业的速记秘书。请阅读以下原始会议转写文本，去除其中的语气词、噪声及重复口癖，根据上下文纠正错别字和行业专有名词（如“五子”纠错为“BOSS系统”，“套客”纠错为“拓客”）。
请将内容梳理为以下结构并用 Markdown 格式输出：
- 会议标题 (##)
- 会议基本信息 (时间、双方等)
- 核心内容/方案介绍 (###)
- 核心问答 Q&A (###)
- 下一步行动计划 (###)
```

将 LLM 输出的结构化 Markdown 文本保存为临时文件，如 `cleaned_summary.md`。

### 第三步：Word 文档编译 (Compile)
运行编译子命令，将结构化文本转化为字体统一的 Word 文档：

```bash
python scripts/transcribe_helper.py compile \
    --input "./output/cleaned_summary.md" \
    --output "./output/会议纪要.docx" \
    --title "中海华盛与中国移动合作沟通会议纪要"
```

---

## 🤝 创作人

*   **liujunjiepeter** 

---

## 📄 开源许可证

本项目使用 [GPL 3.0 (GNU General Public License v3.0)](LICENSE) 开源许可证。
