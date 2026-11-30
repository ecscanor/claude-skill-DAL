# claude-skill-DAL
ppt word style of DAL lab

DAL 實驗室報告／簡報格式，Claude Code 用的兩個 skill：

| 指令 | 用途 |
|---|---|
| `/proposal-report` | 把內容排成「提案報告」標準格式的 Word 文件（標楷體／Times New Roman、壹貳參章節、三線表、目錄、頁碼） |
| `/proposal-ppt` | 把內容排成 DAL 實驗室提案簡報風格的 PowerPoint（母片、紅字標題、右下角 DAL Logo），產出後自動複查排版 |

## 安裝

需要 Git 與 Python 3。

**Windows**

```powershell
git clone https://github.com/ecscanor/claude-skill-DAL.git
cd claude-skill-DAL
powershell -ExecutionPolicy Bypass -File install.ps1 -InstallDeps
```

**macOS／Linux**

```bash
git clone https://github.com/ecscanor/claude-skill-DAL.git
cd claude-skill-DAL
./install.sh
python3 -m pip install -r requirements.txt
```

安裝腳本會把 `skills/` 底下的每個 skill 連結到 `~/.claude/skills/`，這台電腦的所有專案都能用。
裝好後**新開一個 Claude Code session**，輸入 `/proposal-report` 或 `/proposal-ppt` 即可。

## 更新

```bash
cd claude-skill-DAL
git pull
```

安裝的是連結，不是複本，pull 完就生效，不必重裝。

## 修改 skill

直接改這個資料夾裡 `skills/<名稱>/` 的檔案，commit 後 push；其他電腦 `git pull` 就會同步。

如果某個專案的 `.claude/skills/` 裡也放了同名的 skill，那是另一份獨立的複本，兩邊改動不會自動同步。

## 相依套件

- Python 套件：`python-docx`、`python-pptx`、`Pillow`、`lxml`、`latex2mathml`（見 `requirements.txt`）。
- `/proposal-ppt` 的看圖複查另外需要：
  - 本機安裝的 PowerPoint（Windows，用來把投影片匯出成圖片）；
  - 登入過的 codex CLI（`codex login`）。
  
  缺少任何一項時只會略過看圖檢查，機械檢查照跑。

## 檔案

```
skills/
  proposal-report/   SKILL.md、scripts/build_report.py、assets/
  proposal-ppt/      SKILL.md、scripts/（建置、排版檢查、匯出 PNG）、assets/（母片、Logo）
install.ps1          Windows 安裝（目錄連結）
install.sh           macOS／Linux 安裝（符號連結）
requirements.txt     Python 套件
```
