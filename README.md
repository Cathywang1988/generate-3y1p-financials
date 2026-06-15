# generate-3y1p-financials

OpenCode skill：财务尽职调查中把客户的 Excel 财报机械汇总到事务所标准的"三年一期"模板。

## 用途

支持两种场景：
- **小企业准则 → 企业准则**：跨准则科目映射（基于 CAS 2014 + 小企业 2013 截至 2026.6）
- **企业准则 → 企业准则**：同准则模板对齐

**这是纯格式搬运工具**，不做会计准则判断、不做审计复核、不做数据真实性核对。

## 触发词

财务尽调、三年一期、报表汇总、跨准则汇总、小准则转企准则、年报汇总、多期报表合并、审计模板填充

## 安装

把整个目录放到你的 OpenCode skills 路径下：

- 项目级：`<project>/.opencode/skills/generate-3y1p-financials/`
- 全局：`~/.config/opencode/skills/generate-3y1p-financials/`

或克隆本仓库：

```powershell
git clone https://github.com/Cathywang1988/generate-3y1p-financials.git .opencode/skills/generate-3y1p-financials
```

## 目录结构

```
generate-3y1p-financials/
├── SKILL.md                                  # skill 主文档（含 6 步 workflow）
├── reference/
│   ├── 三年一期底稿模板.xlsx                  # 标准空白模板
│   ├── 映射表-小准则到企准则.md               # 跨准则科目对照
│   └── 映射表-企准则到企准则.md               # 同准则模板清单
└── templates/
    ├── _extract.py.tpl                       # 客户报表提取脚本骨架
    └── _fill.py.tpl                          # 模板填充脚本骨架
```

## 工作流（6 步）

1. **识别准则**：读客户报表表头判断小准则 / 企准则
2. **复制模板**：永远 copy 为 `审计年度财务报表-{客户名}-汇总版.xlsx`，绝不改原模板
3. **提取数据**：按映射表从客户报表抓数据
4. **填入模板**：按 4 期列填，公式合计行不覆盖
5. **校验**：资产负债表平衡、合计与客户原值一致
6. **未匹配科目处理**：客户有但模板无的科目，停下问用户

## 自我进化

skill 在 4 类场景下会主动询问是否沉淀新规则：
- 遇到映射表中没有的科目
- 客户报表结构异常需特殊处理
- 用户多次手动修正同一类问题
- 发现新的会计准则更新

所有规则更新前会展示 diff，用户确认后才写入。

## 不做什么

- 不做正式审计的准则转换调整（涉及职业判断）
- 不处理 PDF / 扫描件（仅 Excel）
- 不处理模板结构未知或非标准模板
- 不做数据真实性核对

## 维护

- 映射表基于 CAS 2014 + 小企业 2013（截至 2026.6）
- 准则更新时通过 PR 或 issue 提交新规则
- 详细规则参见 `SKILL.md`

## License

MIT
