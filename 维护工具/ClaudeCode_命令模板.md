# Claude Code 斜杠命令模板（流程图制作 Harness v2.1）

把以下两段模板按需复制到你的项目或全局 `.claude/commands/` 目录，即可在 Claude Code 中使用 `/画流程图` 和 `/自检流程图`。

---

## 1. `.claude/commands/画流程图.md`

```markdown
---
description: 按《流程图制作Harness》制作标书技术路线图/实验流程图（原生可编辑 PPTX + 9 项机检验收）
argument-hint: <研究主题、模块划分、配色或格式要求>
---

请先读取 `流程图制作Harness/流程图制作.md`（若在当前目录下则读 `流程图制作.md`），并严格按 6 步流程执行：

1. **澄清需求**：缺什么问什么，不编造用户未提供的实验步骤；
2. **选择图式**：按决策树选定式 1–12（或特殊图式），查阅 `参考资料/流程图图式库.md` 对应章节；
3. **选择配色**：查阅 `参考资料/流程图配色体系库.md`（与生信主图同课题联用默认首选 **P01 人民币·真实数据奶白版**），写明方案编号；
4. **原生绘制**：优先调用 `维护工具/pptx_builder_kit.py`（或等价 `python-pptx` 原生形状 + 附着连接符 `stCxn/endCxn`）生成可编辑 `.pptx`，禁止整页栅格化；方法挂箭头、节点只留名词短语；
5. **机检与视觉预览验收**：保存后**必须运行**：
   `python -B -X utf8 维护工具/check_pptx.py <输出.pptx> --style <式N> --palette <PXX> --target-width-cm <最终插入宽度cm>`
   `python -B -X utf8 维护工具/render_preview.py <输出.pptx> --dpi 200`
   若存在任何 V1–V5 一票否决、Q7 越界或视觉重叠/裁切，必须修复后复检直至 `PASS`；
6. **交付**：输出主 `.pptx`、预览图（如环境支持导出）及标准交付说明（含图式、配色、画布、机检摘要与可修改点）。

用户任务：$ARGUMENTS
```

---

## 2. `.claude/commands/自检流程图.md`

```markdown
---
description: 对已有 .pptx 流程图执行九项交付自检（5 项一票否决 + 4 项质量核对）
argument-hint: <pptx路径> [--style 式N] [--palette PXX] [--target-width-cm 16.0]
---

请运行以下零依赖机检脚本并结合《流程图绘制审美指南.md》第 13 节给出逐条整改建议：

```bash
python -B -X utf8 维护工具/check_pptx.py $ARGUMENTS
```

输出要求：
1. 先原样汇报机检结果（一票否决 5 项 + 质量检查 4 项）；
2. 对每一条 `FAIL` 或 `WARN` 给出具体到对象名/页码的修改步骤；
3. 如用户同意修改，直接改写 `.pptx` 并复跑 `check_pptx.py` 验证通过。
```
