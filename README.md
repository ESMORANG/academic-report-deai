# academic-report-deai

中文课程报告、实验报告与学术写作的**六阶段降 AIGC 率与纯黑高校传统排版工具包**。

完整图文教程见知识宝库：[中文课程报告降 AIGC 率全流程（含开源脚本与实战复盘）](https://esmorang.dev/kb/academic-report-deai-guide.html)

## 一、这套工具解决什么问题

很多同学写课程报告或文献综述时，常遇到两个痛点：

1. **一送检测就大面积标红**：要么写成了「由此可见、赋能、抓手、闭环」这类 AI 公文八股，要么为了降 AI 改成满篇网络口语，结果在按学术语料建基线的检测器里反而扣分。
2. **盲目反复送在线平台、越改越乱**：不先在本地排查空格、句长和禁词，拿到报告后又把原本判绿的段落一并重写，导致分数来回波动；或者把 `.pdf` 直接传给检测站，被 PDF 文本抽取器塞进一堆半角空格。

本仓库开源了一套可复刻的**六阶段闭环流程 + 4 个本地脚本 + 文风与复检指南**，先在本地把规则红线和逐段神经打分压下来，再生成纯黑传统高校排版 `.docx` 送免费平台交叉验收，最后「锁绿改红」定向收尾。

## 二、我的课程报告实测数据

> 以下数据来自作者本人一份真实中文课程报告（纯正文约 6,966 字、6 幅自绘高清图、7 篇中英文文献、14 页 Word/PDF）的四轮迭代记录。已隐去学校、课程名、学号和个人身份信息。

| 轮次 | 核心改动 | 实测结果 |
| --- | --- | --- |
| 第 1 轮（初版） | 约 1 万字、14 篇文献，按行业研报深度生成，仅清理少量高频词 | Phrasly.AI **100%**（深度超纲，不像本科生作业） |
| 第 2 轮（压难度+偏口语） | 精简至约 7,200 字、7 篇文献，改写为偏口语化叙述 | 腾讯朱雀测试段 AI 特征 **0%**；整篇送 PaperRR 仍 **77.2%**（中英空格 96 百分位、均句 78.7 字、口语词扣分） |
| 第 3 轮（去空格+拆短句） | 清零中英半角空格、拆短超长逗号句、改回平实学术风 | PaperRR 降至 **62.6%**（句段排版维转为负贡献 `-0.264`，12 段过关）；标题/副标题仍残留 `与` 和 `—` |
| **第 4 轮（终版）** | 全局清零长破折号、`与` 改 `和`、清零 AI 八股与网文俚语双禁区、每段补 2–3 个真实实体锚点、锁死绿段只改红段 | **网易有道学术猹全文 2.0%**（AI 显著字符 197/8,881）；本地规则体检 **0/8 低风险** |

## 三、目录结构

```text
academic-report-deai/
├── README.md                          # 总览与快速上手说明
├── SKILL.md                           # 脱敏版六阶段执行规范（可直接喂给 AI 编程/写作助手）
├── LICENSE                            # MIT 开源协议
├── requirements.txt                   # 可选第三方依赖清单
├── docs/
│   ├── deai-style-guide.md            # 双杀黄金文风与高频词替换对照
│   └── free-detectors-and-audit.md    # 免费中文检测平台清单与「锁绿改红」协议
├── examples/
│   └── sample-report.md               # 最小可运行 Markdown 模板（支持 @META 与 @REF）
└── scripts/
    ├── check_text_metrics.py          # 本地规则体检（零依赖，检测 .docx 需 python-docx）
    ├── local_neural_detect.py         # 本地离线中文神经网络逐段打分（AIGC_detector_zhv3）
    ├── build_report_docx.py           # Markdown 一键生成纯黑高校传统排版 .docx
    └── export_word_pdf.ps1            # Windows Word COM 自动更新目录并防卡死导出 .pdf
```

## 四、六阶段闭环速查

1. **前置对齐**：先敲定年级/深度基准、课程全称、字数/文献/附图要求、真实素材锚点与隐私脱敏红线，不对齐不动笔。
2. **事实与配图先行**：先核实年份、数据、机构报告与 GB/T 7714 文献著录项，绝不编造；配图用 Python（`matplotlib`，300 dpi）绘制并目视检查无重叠。
3. **双杀黄金文风写作**：同时避开 AI 公文八股和网文俚语；中英/中数之间 0 半角空格、全局 0 长破折号 `—`/`——`、非专有名词用 `和` 替代 `与`、每段带 2–3 个真实客观实体锚点、平均句长 38–48 字、自然段 180–250 字。
4. **本地四合一体检**：先跑 `check_text_metrics.py` 扫硬指标，再跑 `local_neural_detect.py` 做离线逐段神经打分，先把高危红段压下来。
5. **纯黑高校排版**：用 `build_report_docx.py` 生成纯黑印刷体 `.docx`（小四宋体、1.5 倍行距、无页眉、极简数字页码、禁写 `w:updateFields=true` 防弹窗），Windows 可用 `export_word_pdf.ps1` 自动更新目录并导出 `.pdf`。
6. **免费平台交叉验证 + 锁绿改红**：优先上传 `.docx`（不要传 `.pdf`），选 2–3 个免费中文平台交叉看重复率与 AIGC 率；绿段一字不动，只改红段，改完重跑本地体检再复检。

## 五、脚本怎么跑

### 1. 环境准备

- Python 3.9+（仅跑 `check_text_metrics.py` 检查 `.md`/`.txt` **不需要安装任何第三方库**）
- 如需生成 `.docx` 或直接体检 `.docx`：
  ```bash
  pip install python-docx
  ```
- 如需运行本地离线神经网络逐段打分：
  ```bash
  pip install torch transformers
  ```

### 2. 本地规则与形态体检（零依赖）

```bash
python scripts/check_text_metrics.py examples/sample-report.md
```

也支持直接检查 `.txt` 或 `.docx`：

```bash
python scripts/check_text_metrics.py your-report.docx
```

### 3. 本地离线神经网络逐段检测

默认模型为 HuggingFace 上的 [`yuchuantian/AIGC_detector_zhv3`](https://huggingface.co/yuchuantian/AIGC_detector_zhv3)（约 390 MB），默认缓存到 `~/.cache/aigc-deai/models`（可用环境变量 `AIGC_MODEL_DIR` 或 `--cache-dir` 指定目录）。

首次运行加 `--download` 拉取模型：

```bash
python scripts/local_neural_detect.py examples/sample-report.md --download
```

下载完成后即可全程离线 CPU 推理（几十段通常只需数秒）：

```bash
python scripts/local_neural_detect.py examples/sample-report.md
```

### 4. Markdown 一键生成纯黑传统排版 Word（`.docx`）

```bash
python scripts/build_report_docx.py examples/sample-report.md -o sample-report.docx \
  --course-name "课程名称示例" \
  --author "张三" \
  --student-id "2024000001" \
  --class-id "示例2401班" \
  --date "2026年12月"
```

也可以直接把 `@COURSE_NAME`、`@AUTHOR`、`@STUDENT_ID`、`@CLASS_ID`、`@DATE` 写在 Markdown 头部（参见 `examples/sample-report.md`）。

### 5. Windows 一键更新目录并导出 PDF（可选）

需要本机已安装 Microsoft Word（macOS/Linux 用户可在 Word、WPS 或 LibreOffice 中打开 `.docx` 手动更新目录后另存为 PDF）：

```powershell
powershell -ExecutionPolicy Bypass -File scripts/export_word_pdf.ps1 -DocxPath .\sample-report.docx
```

## 六、脱敏说明与适用边界

- **脱敏说明**：仓库内全部脚本与文档均已人工复核并通过密钥扫描，不包含任何个人绝对路径、学校/课程信息、学号、教师联系方式或私密凭据。
- **适用边界**：本流程适用于中文课程报告、实验报告、文献综述与学术写作的规范化改写和本地预检。不同 AIGC 检测平台的算法模型与语料基线持续更新，结果存在正常波动，**不保证在所有平台或所有文本上复现相同数值**；如涉及毕业论文或学校硬性查重，最终请以学校官方指定检测系统结果和学术诚信规范为准。

## License

[MIT License](./LICENSE)
