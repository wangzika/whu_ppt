# WHU Academic PPT Generator (`academic-ppt-generator`)

面向武汉大学卫星导航定位技术研究中心（GNSS Center）的学术汇报 PPT 自动生成技能（Antigravity Skill）。基于官方 16:9 模板（Layout 6），输出 **100% 原生可编辑** 的 `python-pptx` 矢量流程图、架构卡片与文档剖析页，避免截图粘贴和纯文字堆砌。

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
├── SKILL.md                           # Antigravity 技能主入口与强约束门禁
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

## 安装与多主机同步

### Windows（PowerShell）

```powershell
# 首次安装
$skillsDir = "$env:USERPROFILE\.gemini\config\skills"
New-Item -ItemType Directory -Force -Path $skillsDir | Out-Null
cd $skillsDir
if (Test-Path academic-ppt-generator) { Rename-Item academic-ppt-generator academic-ppt-generator.bak }
git clone https://github.com/wangzika/whu_ppt.git academic-ppt-generator

# 后续一键更新
git -C "$env:USERPROFILE\.gemini\config\skills\academic-ppt-generator" pull
```

### macOS / Linux

```bash
# 首次安装
mkdir -p ~/.gemini/config/skills && cd ~/.gemini/config/skills
[ -d academic-ppt-generator ] && mv academic-ppt-generator academic-ppt-generator.bak
git clone https://github.com/wangzika/whu_ppt.git academic-ppt-generator

# 后续一键更新
git -C ~/.gemini/config/skills/academic-ppt-generator pull
```

拉取或更新完成后，在 Antigravity 中**新开一个对话**即可生效。

---

## 使用方式

在对话中直接给出你的研究内容、实验图表或草稿，并说明需要生成学术汇报 PPT（例如：“按武大模板帮我把这段方法流程做成一页可编辑 PPT”），Agent 会自动加载 `SKILL.md` 与 `references/whu_gnss_style_guide.md`，通过 `python-pptx` 生成并执行字体、字号、颜色与边界校验。

### 本地依赖

```bash
pip install python-pptx
```
