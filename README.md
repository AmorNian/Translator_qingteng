# Translator Qingteng

本地 Word 翻译工具：把中文 `.docx` 研究计划书翻译成日语，并输出新的 `.docx` 文件。

## 安装

```powershell
pip install -r requirements.txt
```

## 配置 DeepSeek

复制 `.env.example` 为 `.env`，填入你的 DeepSeek API Key：

```powershell
Copy-Item .env.example .env
```

然后编辑 `.env`：

```env
DEEPSEEK_API_KEY=你的 key
DEEPSEEK_MODEL=deepseek-chat
```

也可以直接在当前 PowerShell 会话里设置：

```powershell
$env:DEEPSEEK_API_KEY="你的 key"
```

## 图形界面使用

```powershell
python translator_qingteng.py
```

打开窗口后选择中文 Word 文档，再选择输出路径，点击开始翻译。

## 命令行使用

```powershell
python translator_qingteng.py input.docx -o output_ja.docx
```

## Git 使用

首次下载仓库：

```powershell
git clone https://github.com/AmorNian/Translator_qingteng.git
cd Translator_qingteng
pip install -r requirements.txt
Copy-Item .env.example .env
```

然后在 `.env` 中填入自己的 `DEEPSEEK_API_KEY`。`.env` 已经被 `.gitignore` 排除，不要把 API Key 提交到仓库。

提交和推送修改：

```powershell
git status
git add README.md translator_qingteng.py requirements.txt .env.example .gitignore run_gui.bat
git commit -m "Update translator tool"
git push origin main
```

## 说明

- 支持 `.docx`，不支持旧版 `.doc`。
- 会翻译普通正文、表格、页眉页脚，以及 Word XML 中能识别到的段落。
- 会尽量保留段落、表格和基础格式，但图片内文字、批注等非文本内容不会被翻译。
- 翻译完成后会自动整理字体和行距：主标题 `Yu Mincho` 12 号加粗居中，`研究背景`、`先行研究`、`研究方法` 这类短章节小标题 `Yu Mincho` 11 号加粗；小标题即使带 `1.`、`一、`、`第1章` 这类普通编号也会识别，但不会改成带圈数字。正文 `Yu Mincho` 10.5 号；正文和参考文献会使用紧凑固定行距。
- 从第二个短章节小标题开始，小标题前会自动空一行；正文分点标题里的 `（1）`、`(1)`、`1)` 会自动改成 `①` 形式并加粗，但前面不空行。
- `参考文献` 标题本身使用 `Yu Mincho` 11 号加粗；标题下面列出的文献条目使用 `Times New Roman` 10.5 号。
