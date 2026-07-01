# Contract Review

专业合同审核 Claude Skill —— 把成熟的合同审核方法论编码为可执行流程。

## 特性

- **7步工作流**：客户识别 → 通读 → 效力审查优先 → 问题清单 → 逐条审核 → 条款提取
- **5类审查门禁**：效力 / 主体 / 条款 / 一致性 / 输出
- **15标签风险体系** + **风险六维度评价**
- **正反两面法**逐条审核 + **修订方式路由决策树**
- **终稿三件套**：批注版合同（.docx）+ 法律意见书 + 法律分析
- Word 修订（Track Changes + Comments）基于 `python-docx` 实现，OOXML 标准

## 安装

```bash
git clone https://github.com/malnlda/contract-review.git ~/.claude/skills/contract-review
pip install -r ~/.claude/skills/contract-review/requirements.txt
```

## 使用

在 Claude Code 中上传合同并说明审核需求即可，例如：

```
帮我审核这份《技术开发合同》，我代表甲方（委托方），市场地位平等，标准审核。
```

技能按 7 步工作流执行，终稿输出在 `output/` 下。

## 致谢

方法论体系源自陈石律师的合同审核实践，特此致谢。

## License

MIT
