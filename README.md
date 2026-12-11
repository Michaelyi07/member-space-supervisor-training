# 会员空间平台 · 运营主管培训课件（S4-TRAIN-025 交付）

90 分钟运营主管培训：审批处理、带教看板与认证评估。**28 页，每页附讲师备注（逐字稿级）**。
案例、公司、人名、金额全部为虚构示例值；不含任何真实客户信息。

## 交付物

| 文件 | 说明 |
|---|---|
| `member-space-supervisor-training.pptx` | PPTX 源文件（28 页，每页备注可在 PowerPoint 备注窗格查看） |
| `member-space-supervisor-training.pdf` | PDF 导出（与 PPTX 同源生成） |
| `instructor_notes.md` | 讲师备注导出（逐页：时长 + 讲稿 + 教学动作） |
| `page_register.md` | 页面登记表（页 id ↔ 章节 ↔ 标题 ↔ 备注绑定关系） |
| `wireframes/wf_*.svg` | 线框示意图源文件 ×4：审批待办列表 / 带教看板 / 风险预警（本会所）/ 一键转交 |
| `slides/wf_*.png` | 线框图渲染 PNG（嵌入 PPTX 对应页） |
| `content.py` | 课程内容单一正源（术语表 + 28 页内容 + 备注） |
| `build_pptx.py` | PPTX 构建脚本 |
| `verify.py` | 验收标准自动核对脚本 |
| `evidence/verification.log` | verify.py 真实运行输出 |

## 运行与验证

环境：Python 3.11+，依赖 `python-pptx`（构建/验证用；查看交付物本身无需安装）。

```bash
pip install python-pptx
python build_pptx.py   # 从 content.py 重建 PPTX + 页面登记表 + 讲师备注
python verify.py       # 逐条核对验收标准（读取交付 PPTX 本体）
python -m pytest test_acceptance.py -q   # 验收标准 pytest 护栏（9 passed）
```

`verify.py` 退出码 0 = 全部通过；输出示例（真实运行记录见 `evidence/verification.log`）：

```
[PASS] S1a 页数在 25–30 之间  | 实际页数=28
[PASS] S1b 每页有讲师备注  | 缺备注页=无
[PASS] S2 五类审批各有处理标准与时限  | 报价折扣=P8 标准=True 时限=True; ...
[PASS] S3 认证标准表（表头六列 + L1/L2/L3 三行 + 评估人/否决项非空）  | ...
[PASS] S4 离职交接三步且顺序正确  | 步骤一知识萃取访谈=P24; 步骤二一键转交=P25; 步骤三企微继承=P26 页序=[24, 25, 26]
[PASS] S5a 无真实 IP  | 命中=无
[PASS] S5b 无客户/平台名与境外 SDK 名  | 命中=无
[PASS] S6 术语表全部术语出现在课件  | 缺失=无
[PASS] S7 四张线框图源文件存在且嵌页  | png=True svg=True 嵌图数=4
RESULT: 9/9 passed
```

## 验收标准对照

| 验收标准 | 落实位置 |
|---|---|
| 1. 25–30 页且每页讲师备注 | 28 页；备注见 PPTX 备注窗格与 `instructor_notes.md`；绑定关系见 `page_register.md` |
| 2. 5 类审批各有处理标准与时限 | P08 报价折扣（2 小时）/ P09 合同特殊条款（4 小时）/ P10 L1 新人对外发送（1 小时）/ P11 活动预算（1 个工作日）/ P12 数据导出（2 小时）；每页含必填字段、审批边界与陷阱案例 |
| 3. L1/L2/L3 认证标准表 | P20 表格：等级 / 证据 / 门槛（示例值）/ 评估人 / 否决项（红线）/ 复认周期 |
| 4. 离职交接三步 | P24 步骤一 知识萃取访谈 → P25 步骤二 一键转交会员商机与待办 → P26 步骤三 企业微信离职继承 |

## 内容结构（7 章）

① 主管职责与权限范围（P04–P06）② 5 类审批处理标准与时限（P07–P14）③ 带教看板解读与落后干预（P15–P18）④ 认证评估（P19–P21）⑤ 风险预警处置（P22–P23）⑥ 离职交接（P24–P26）⑦ Agent 使用监督（P27）；P01–P03 封面/目标/术语表，P28 收尾考核。

## 约定

- 标注「示例值」的阈值与金额以正式 SOP 为准；金额人工核算、系统以「分」存储。
- 界面均为线框示意图，非最终视觉稿。
