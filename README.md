# WHU Academic PPT Generator (`academic-ppt-generator`)

面向武汉大学卫星导航定位技术研究中心（GNSS Center）的学术汇报 PPT 自动生成技能，**同时兼容 Antigravity 与 OpenAI Codex**。基于官方 16:9 模板（Layout 6），输出 **100% 原生可编辑** 的 `python-pptx` 矢量流程图、架构卡片与文档剖析页，避免截图粘贴和纯文字堆砌。

---

## 生成效果预览

### 1. 左主右辅闭环流程 + 格式示例页
> 左侧主流程折返闭环（含虚线人工校验回流），右侧紧凑字段卡，全灰框 `RGB(199,199,199)` + 蓝顶栏 `RGB(47,89,149)` + 纯黑 `1.5pt` 箭头。

![左主右辅闭环流程与格式示例](./assets/preview_pipeline_closed_loop.png)

### 2. 纯 Word 报告原稿 + 逐段平齐结构解析页
> 左侧还原标准技术报告排版，右侧四张行对齐解释卡配水平虚线引出，文字仅使用黑/红/白三色。

![纯 Word 报告原稿与逐段结构解析](./assets/preview_word_report_anatomy.png)

---

## 核心视觉与排版规范

| 维度 | 强制规范 |
| :--- | :--- |
| **母版与画幅** | 16:9 宽屏（`13.33" × 7.50"`），保留武大 Layout 6 左上蓝色装饰块、顶部分割线与右上角校徽 |
| **三层骨架** | ① 顶标题（`微软雅黑 28pt` 加粗）→ ② 单行导语（`17–20pt`，严格不换行）→ ③ 原生矢量可视化区 |
| **字体与字号** | 全套统一 **`微软雅黑`**（同步写入 `latin / ea / cs`），正文与节点字号 **`≥ 16pt`** |
| **字体颜色** | 仅限 **纯黑 `#000000`**、**强调红 `#C00000`**、**蓝底反白 `#FFFFFF`** 三色，禁止其他彩色文字 |
| **框体与标题栏** | 阶段/板块顶栏与编号徽章统一 **`RGB(47, 89, 149)`（`#2F5995`）**；所有内容框与卡片边框统一 **`RGB(199, 199, 199)`（`#C7C7C7`）** |
| **线条与箭头** | **纯黑 `#000000`**、**`1.5pt`**、90° 正交走线 + 标准实心三角中号箭头（`triangle`, `w="med", len="med"`） |
| **文案风格** | 通俗直白、去 AI 味，直接写清“是什么、包含什么、下一步做什么”，不用空洞套话 |

---

## 目录结构

```text
academic-ppt-generator/
├── README.md                          # 说明与效果预览
├── SKILL.md                           # Antigravity / Codex 通用技能主入口与强约束门禁
├── agents/
│   └── openai.yaml                    # OpenAI Codex 界面展示元数据
├── references/
│   └── whu_gnss_style_guide.md        # 坐标系、色卡、四大高频版式与去 AI 味对照手册
├── resources/
│   └── template.pptx                  # 武汉大学官方母版（16:9 Layout 6）
├── scripts/
│   └── generate_ppt.py                # 通用 python-pptx 生成脚本参考
└── assets/
    ├── preview_pipeline_closed_loop.png
    └── preview_word_report_anatomy.png
```

---

## 安装与多主机同步（Antigravity + Codex 双端共用一份仓库）

推荐把仓库克隆到 Antigravity 技能目录，再通过**软链接 / 目录联接**映射到 Codex 的 `~/.codex/skills/` 目录。这样两款工具共用同一份 Git 仓库，以后只需 `git pull` 一次，双端自动同步更新。

### macOS / Linux

```bash
# 1. 首次安装到 Antigravity
mkdir -p ~/.gemini/config/skills && cd ~/.gemini/config/skills
[ -d academic-ppt-generator ] && mv academic-ppt-generator academic-ppt-generator.bak
git clone https://github.com/wangzika/whu_ppt.git academic-ppt-generator

# 2. 软链接到 Codex（实现双端共用）
mkdir -p ~/.codex/skills
ln -sfn ~/.gemini/config/skills/academic-ppt-generator ~/.codex/skills/academic-ppt-generator

# 3. 以后一键同步更新（Antigravity 与 Codex 同时生效）
git -C ~/.gemini/config/skills/academic-ppt-generator pull
```

### Windows（PowerShell）

```powershell
# 1. 首次安装到 Antigravity
$agDir = "$env:USERPROFILE\.gemini\config\skills"
New-Item -ItemType Directory -Force -Path $agDir | Out-Null
cd $agDir
if (Test-Path academic-ppt-generator) { Rename-Item academic-ppt-generator academic-ppt-generator.bak }
git clone https://github.com/wangzika/whu_ppt.git academic-ppt-generator

# 2. 创建目录联接映射到 Codex（无需管理员权限，双端共用同一份仓库）
$codexDir = "$env:USERPROFILE\.codex\skills"
New-Item -ItemType Directory -Force -Path $codexDir | Out-Null
cmd /c mklink /J "$codexDir\academic-ppt-generator" "$agDir\academic-ppt-generator"

# 3. 以后一键同步更新（Antigravity 与 Codex 同时生效）
git -C "$env:USERPROFILE\.gemini\config\skills\academic-ppt-generator" pull
```

> 如果某台主机只装了 Codex 没装 Antigravity，也可以直接 `git clone https://github.com/wangzika/whu_ppt.git ~/.codex/skills/academic-ppt-generator`。

拉取或更新完成后，在 Antigravity 或 Codex 中**新开一个对话**即可生效。

---

## 使用方式

- **Antigravity**：直接提出需求（如“按武大模板帮我把这段流程做成一页可编辑 PPT”），会自动加载 `academic-ppt-generator`。
- **OpenAI Codex**：可直接输入 `$academic-ppt-generator` 显式调用，或用自然语言触发，Codex 会自动读取 `SKILL.md` 与 `references/whu_gnss_style_guide.md` 并执行 `python-pptx` 生成与校验。

### 本地依赖

```bash
pip install python-pptx
```
