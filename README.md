# AI 产品经理工作台 (AI PM Workbench)

AI 驱动的产品分析工具集，展示 PM 核心能力 × AI Agent 技术。

## 架构

```
用户输入 → ReAct Agent Loop → 自主选择工具 → 流式输出 → 历史持久化
              ┌──────────────────┐
              │  7 个 PM 工具     │
              │  [1] 用户反馈分析  │  情感倾向、痛点提取、需求优先级
              │  [2] PRD 自动生成  │  概述/市场/功能/用户故事/指标/风险
              │  [3] 竞品扫描     │  竞品格局、功能对比维度
              │  [4] SWOT 分析    │  优劣势 + 差异化策略
              │  [5] RICE 优先级  │  触达×影响×把握/工作量，分梯队输出
              │  [6] 行动项提取   │  从会议纪要提取待办 + 决议 + 责任人
              │  [7] 报告格式化   │  整合为结构化 Markdown
              └──────────────────┘
```

Agent 自主决定：用哪些工具、分几步执行、何时结束。用户只需输入原始信息，其余由 Agent 调度。

## 技术栈

| 层 | 技术 |
|----|------|
| AI 引擎 | **DeepSeek Chat API**（OpenAI 兼容协议） |
| Agent 模式 | **ReAct**（Reasoning + Acting），最多 20 步，死循环检测 |
| 前端 | **Gradio 6.x**，5 个 Tab，流式输出，自定义主题 |
| 持久化 | JSON 文件存储历史记录，最多 100 条 |
| 导出 | **python-docx** 生成 Word 文档，表格/标题/粗体完整保留 |

## 快速启动

```bash
# 1. 安装依赖
pip install gradio openai python-docx python-dotenv

# 2. 配置 API Key
cp .env.example .env
# 编辑 .env 填入你的 DeepSeek API Key

# 3. 启动
python 06_project/pm_workbench.py
# 打开 http://localhost:7860
```

## 功能

- **7 个 PM 分析工具**，通过 ReAct Agent 自主调度
- **追问交互**：每个 Tab 支持在分析结果基础上继续提问，Agent 携带完整上下文
- **历史记录**：按模块分类存储，追问嵌套在原始记录下，重启不丢失
- **Word 导出**：生成格式美观的 .docx 文档，包含表格、标题、粗体，适合面试展示

## 项目结构

```
learn/
├── .env.example          # API Key 配置模板
├── .gitignore
└── 06_project/
    ├── pm_workbench.py   # 主程序（~1270 行）
    └── history.json      # 历史记录（运行时生成）
```

## 设计理念

- **Agent 自主性**：不为每个 Tab 硬编码流程，让 LLM 自己决定工具调用顺序
- **结果导向**：工具调用过程静默执行，仅输出最终结果
- **完整闭环**：分析 → 追问 → 保存 → 查看 → 导出，覆盖完整工作流

## License

MIT
