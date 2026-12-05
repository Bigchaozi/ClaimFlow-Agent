# 诉序 ClaimFlow（通用民事起诉与立案材料工作流 Skill）

**诉序 ClaimFlow** 是一套面向中国大陆民事诉讼实务的**通用起诉状与立案材料工作流技能包（Skill-first Domain Blueprint）**，立足原告/申请人视角，围绕“案情要素底座 → 确定性算账校验 → 双版本起诉状及配套文件联动生成”，帮助使用者把零散案情材料整理为结构严谨、格式规范、可直接用于线下或“人民法院在线服务”立案与开庭准备的成套材料。

---

## 一、核心能力与适用范围

### 1. 八大类民事案件全覆盖（可插拔领域包）
1. **合同纠纷（重点深做）**：民间借贷/借款、买卖/货款拖欠、房屋/场地租赁、物业服务、装修/承揽/维修、服务/培训、委托/中介、运输、建设工程、合伙合同等 10 类高频子类。
2. **侵权责任纠纷**：机动车交通事故、人身损害、财产损害、产品责任、医疗损害、饲养动物损害、建筑物及物件脱落坠落、人格权（名誉/隐私/肖像）、网络侵权等。
3. **物权及房地产相关纠纷**：所有权/物权确认、返还原物、排除妨害、消除危险、相邻关系、共有物分割，以及涉房屋买卖/租赁/物业/建工的案由交叉辨析。
4. **婚姻、家庭与继承纠纷**：离婚、子女抚养权/抚养费、探望权、夫妻财产分割、离婚后财产、赡养/扶养费、法定/遗嘱继承及遗产分割（强身份关系与隐私保护）。
5. **劳动、人事争议（强制仲裁前置拦截）**：未签仲裁直接起诉会被系统拦截并引导至《劳动人事争议仲裁申请书》；具备仲裁裁决/不予受理通知书后再转入《民事起诉状》。
6. **公司与商事纠纷**：股权转让、股东出资、股东知情权、公司决议效力、盈余分配、损害公司利益责任、合伙结算等（强制核查工商登记、章程与治理前置程序）。
7. **知识产权及不正当竞争纠纷（首版专项边界模块）**：著作权、商标权、专利权、商业秘密、不正当竞争——优先做专门管辖提示、权属链与公证取证清单，不硬套普通合同模板。
8. **其他常见民事纠纷**：不当得利、无因管理、悬赏广告、保管合同、赠与合同、民间费用返还及通用兜底规则。

### 2. 双版本起诉状同步输出 + 扩展模式
从同一份结构化案情 JSON（`case_intake_schema.json`）同源生成：
- **轨道 A｜传统叙述式《民事起诉状》**：符合法院传统审理习惯的规范长文格式（A4、宋体 + Times New Roman、标准缩进与行距、页脚页码）。
- **轨道 B｜最高法要素式《民事起诉状》**：对齐最高人民法院/司法部/全国律协推广的要素式表格示范文本（含说明、特别提示、当事人及电子送达信息、诉讼请求和依据、约定管辖与诉讼保全、编号化事实和理由、`□`/`☑` 勾选框）。
- **配套全套立案与庭审文件**：
  - 《原告证据目录》（默认 5 列含“来源及形式”，可选 4 列精简版及空白页码版）；
  - 《诉讼请求金额计算清单》（`Decimal` 确定性复算，杜绝模型心算误差）；
  - 《庭审陈述词与抗辩预判提纲》（3–5 分钟口头陈述 + 对方常见抗辩反驳）；
  - 《立案提交核对清单》（A 立案必交 / B 按需触发 / C 开庭配套三层清单）；
  - 可选：《事实与理由补充说明》（复杂案情附页）、《民事上诉状》（15 日上诉期与二审称谓模式）、《劳动人事争议仲裁申请书》。

---

## 二、内置五项实务避坑自动校验

针对真实诉讼文书中最容易出现的低级与致命失误，内置脚本 `calc_claims.py` 与规则层共同执行五重拦截：
1. **主体称谓防写反**：拦截把催告对象、违约方误写成己方（如“催促原告”）。
2. **时间线逻辑校验**：校验日期格式与先后顺序，防止签约日、履约/起算日、起诉日倒挂。
3. **金额公式闭环复算**：使用 Python `Decimal` 逐项重算 `unit_rate`、`daily_penalty`、`annual_interest` 与 `claimed_total`，拦截单价四舍五入或加总偏差。
4. **互斥勾选框校验**：拦截 `一般授权` 与 `特别授权` 同时勾选等互斥冲突。
5. **证据来源与缺口诊断**：按《举证通知书》要求核查证据“来源及形式”与管辖证据链是否闭环。

---

## 三、项目结构

```text
claimflow-skill/
├── AGENT.md                                  # 平台无关角色、确认门禁、隐私与执业边界
├── README.md                                 # 项目总览与各平台接入指南
├── package.json                              # Node.js 依赖 (docx ^9.5.1)
├── skills/claimflow-filing/
│   ├── SKILL.md                              # 主控 Skill：7步闭环工作流与8大类路由
│   ├── references/
│   │   ├── core/                             # L1 通用诉讼底座（5份核心规范）
│   │   └── domains/                          # L2 八大类案由按需规则包（8份文件）
│   ├── templates/
│   │   └── case_intake_schema.json           # L3 统一案情要素 Schema（兼作未来 Agent 状态底座）
│   └── scripts/                              # L4 确定性工具（算账校验 + 双轨 DOCX 生成 + XML 验收）
├── examples/                                 # 100% 虚构脱敏示例（Markdown + DOCX）
├── evals/cases.json                          # 覆盖8大类与红线拦截的回归评测集
└── tests/test_skill.py                       # 自动化单元测试与集成校验
```

---

## 四、在不同 AI 工具中安装与使用

### 1. Google Antigravity
1. 将 `skills/claimflow-filing/` 复制或软链接到工作区的 `.agents/skills/claimflow-filing/`；
2. 在 Customizations 面板确认已识别 `claimflow-filing`；
3. 对话中使用 `/claimflow-filing` 显式调用，或直接描述起诉需求并附材料；
4. 若需生成真实 `.docx`，在仓库根目录执行 `npm install` 确保已安装 `docx` 依赖。

### 2. Claude Code / Cursor / Codex
- **Claude Code**：将 `AGENT.md` 内容接入 `CLAUDE.md`，把 `skills/claimflow-filing/` 放入 `.claude/skills/claimflow-filing/`；
- **Codex**：将 `AGENT.md` 复制为 `AGENTS.md`，将 `skills/claimflow-filing/` 放入 `.agents/skills/claimflow-filing/`；
- 运行环境需具备 Python 3 与 Node.js，以调用确定性计算与 DOCX 生成脚本。

### 3. Kimi / Gemini / WorkBuddy 等通用平台
- 可将 `AGENT.md` 设为系统指令（System Prompt / Gem 说明），上传 `SKILL.md` 及对应案由 `references/` 文档；
- 无本地代码执行环境时，仍可输出结构化案情 JSON 与双版本起诉状文本；具备本地终端时即可完整运行脚本生成标准 Word 文档。

---

## 五、本地校验与测试命令

```bash
# 1. 安装 Node 依赖
npm install

# 2. 对虚构示例执行金额复算与五项避坑校验
python3 skills/claimflow-filing/scripts/calc_claims.py skills/claimflow-filing/scripts/sample_filing_content.json --strict

# 3. 联动生成全套示例 DOCX
node skills/claimflow-filing/scripts/create_filing_docx.js --input skills/claimflow-filing/scripts/sample_filing_content.json --outdir examples

# 4. 对生成的 DOCX 执行 OOXML 样式与结构校验
python3 skills/claimflow-filing/scripts/validate_filing_docx.py examples

# 5. 运行完整自动化测试套件
python3 -m unittest discover -s tests -v
```

---

## 六、如何演进为未来的独立 Agent？

当前 **诉序 ClaimFlow** 虽然以轻量、跨平台的 **Skill** 形态存在，但已为独立 Agent 预留好全部核心底座：
1. `case_intake_schema.json` 中的 `meta.workflow_stage`、`meta.human_confirmed` 与 `meta.pending_confirmations` 可直接映射为独立 Agent 状态机节点与持久化案件档案；
2. `calc_claims.py`、`create_filing_docx.js`、`validate_filing_docx.py` 可直接注册为 Agent Loop 内的确定性 Tool；
3. 未来只需外包一层主循环（调用 LLM API + 管理持久化案件库 + 对接 OCR/法规检索 MCP），即可从 Skill 平滑升级为独立运行的法律诉讼智能体（并与应诉侧的 `CaseFlow` 融合为完整全流程产品）。
