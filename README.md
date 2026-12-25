# 北京市建设用地功能混合使用和A类用地供应政策

首版资料截至2026年12月25日。项目名为 bj-land-policy，主分支为 main。成果供政策研究和工作交流。未使用发文机关标识、代拟机关文号或印章。

## 从哪里开始

- [报告及附件（PDF）](deliverables/北京市建设用地功能混合使用和A类用地供应政策情况报告.pdf)与[编辑稿（Word）](deliverables/北京市建设用地功能混合使用和A类用地供应政策情况报告.docx)。第1至4页为正文，第5至8页为分类和供地条件，第9至10页为办理要点，第11至14页为政策文件和项目公示索引。
- [合订本](deliverables/情况报告及核心政策原文选编.pdf)在报告后加一页可点击的目录和13份核心文件。电子版第15页可直接跳转。
- [检索表](deliverables/用地分类和政策文件检索表.xlsx)提供用地分类、供地方式、混合使用、文件目录四个筛选表。
- [分件原文](deliverables/政策原文)分四组。文件编号与报告附件3对应。35至40为项目公示与核准批复，提供政府网页链接。
- [核验及后续事项](docs/核验及后续事项.md)记录范围、原件比对和仍需留意的口径。

## 更新入口

1. 修改 [报告正文](docs/情况报告.md)。单个井号为题名行，两个和三个井号为实际的一、二级标题，日期前置 @，三条短横线标记建议换页点。
2. 校准 [分类](sources/分类.tsv)、[供地](sources/供地.tsv)、[混合](sources/混合.tsv)、[目录](sources/目录.tsv) 及 [链接](sources/链接.json)。代码须作文本保存以保留前导零。现行码是功能对照，不能批量改写已批规划。文件编号宜保持稳定。
3. 原始PDF在分件原文目录。网页原文保存在 [网页正文](sources/网页正文)，其排印版注明出处。校验值、网址和页数见 [原文清单](sources/原文清单.tsv)。仅更新报告时不必重做原文。新增文件须同步调整目录行数、分组、页码、核验边界和选编条目。
4. 文档排版、表后说明和分页见 src/report.cjs。汇编目录及跳转由 src/volume.py 维护。Excel 表头、列宽和筛选由 src/register.mjs 管理。

## 在本机重建

依赖本机 Node、docx 9.6.1、@oai/artifact-tool 2.8.268、Python 3、PyMuPDF、lxml、LibreOffice、fontconfig 以及方正小标宋、黑体、楷体、仿宋等字体。node_modules 是本机已安装依赖的软链接，不入库。重新排印网页时另需 BeautifulSoup、Playwright 和 Chrome。

```bash
bash src/render.sh
node src/register.mjs
python3 src/volume.py
python3 src/check.py
python3 src/package.py
```

最后一步默认生成到 build/分发。压缩包收录单件原文、两版报告、检索表和索引，合订本单列以减少重复。需要重排网页时先运行 `python3 src/archive.py`。从已下载的政府页面重新导入时，可传入按链接键命名的 HTML 和 PDF 所在目录作为参数。导入前须核验页面与正文范围。校验脚本按首版数量及结构设计，增补条目时须对应修订。

发布前应复核关键政策的现行状态，核对 PDF 每页和跳转，再提交 Git。资料目录不保存联系人信息或私人对话。
