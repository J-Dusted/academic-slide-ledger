# 接口与复跑

Academic Slide Ledger 1.0。自编 Python 脚本，使用 Python 3.10+、python-pptx 1.0.2（含 lxml、Pillow 依赖）。可联网的本机使用 python -m pip install python-pptx==1.0.2 PyMuPDF==1.25.5。渲染另装 LibreOffice Impress，将 soffice 放入 PATH 或设 SOFFICE 为可执行文件路径。缺 PyMuPDF 时使用 Poppler 的 pdftotext，装有 pdftoppm 时另存 PNG。平台优先用预装工具，不依赖联网。没有 python-pptx 时可用现有 Office 自动化工具或 zipfile 与 XML 按原对象修改并手工记录同等证据，保持关系、布局和备注关联。没有渲染器时明确预览缺失。示例使用 python-pptx 内置空模板，实际任务仅使用授权输入。

## 输入计划

在工作目录运行。路径按当前目录解析。先运行 python /skills/weekly-skill/ledger.py scan base.pptx > scan.json。以下为虚构的单页示例。把 sample.txt 写成一行 Table A. Error rate: A 15%, B 12%. No replicates. 并在工作目录执行 python -c "from pptx import Presentation; Presentation().save('base.pptx')"。

```json
{
  "case_id":"example-only","base":"base.pptx","count":1,"seconds":20,
  "pages":[{
    "layout":1,"role":"结果与局限","claim":"本次 B 的错误率较低","seconds":20,
    "blocks":[{"slot":0,"text":"本次测试中 B 的错误率较低"},
              {"slot":1,"text":"A 为 15%，B 为 12%（表 A）。\n没有重复实验，差异能否复现尚不确定。"}],
    "notes":"先看同一指标下两组的错误率。由于没有重复实验，还需要在独立测试中确认排序。",
    "evidence":[{"file":"sample.txt","loc":"表 A 与末句","quote":"Error rate: A 15%, B 12%. No replicates.","exact":["15%","12%"]}],
    "limits":"仅一次比较","reason":"给出两组原值及复现边界"
  }]
}
```

保存为 plan.json。运行 python /skills/weekly-skill/ledger.py build plan.json delivery --render。示意输出为 delivery/deck.pptx、deck.pdf、ledger.json 和可用时的逐页 PNG。报告 pages[0] 中可见来源哈希、原页、现页、变更对象、备注和核对项。review 为空只表示未触发这些自动规则。完整的两页正负例可在独立空目录执行 python /skills/weekly-skill/example.py --render，生成 v1、v2 和故意改错的 negative。该命令会覆盖同名示例文件。

## 编辑语法

- pages 的顺序就是成稿顺序。保留原页用 from 从 1 计数，未编辑页用 blocks 空数组，省略 notes 即保留，locked 为 true 时检查全页快照。新页用 scan 给出的 master 和 layout 零基下标。删原页必须明确设置顶层 allow_drop 为 true。只在任务允许时删除，另查章节、跳转、隐藏页和动画引用。
- 用 {"id":4,"run":[0,1,"更新值"]} 精修第一个段落第二个文字片段，先检查实际 runs。整框 text 按换行分段，每段继承首个片段样式，可能丢失混排、超链接或域，复杂公式、动态页码和多格式内容勿整框替换。以 slot 定位占位符，id 是页内 shape_id。remove 为 true 删除对象。不要改母版。脚本不遍历组内子对象。
- 新对象指定 box 为 [左,上,宽,高]，单位英寸，沿用 scan 中的网格。可写 text 和 pt，或 rows 二维字符串数组生成原生表格，也可用 image 指定实际图片路径等比放入。先核对表头、行列、有效位数和单位。原生图表需单独编辑数据工作簿和图表缓存，检查系列顺序和轴范围。图片不直接替换同 id 对象，先核准删除再新增。图注另用文本框。复杂对象手工编辑后运行 python /skills/weekly-skill/ledger.py audit plan.json delivery --render，仅复核现有 deck.pptx。
- evidence 每项写 file、loc、quote，PDF 再写物理页 page（从 1 起）。loc 细至印刷页、节、图号及分面或表格行列。exact 只放应同时逐字出现于引文和页面文本的关键量。不同证据分项写。派生量另记公式、分母与原值，人工重算。图像证据补充裁切坐标、原图哈希及人工核对结果，OCR 或无文本资料保留人工复核告警。PDF 双栏、连字符、连字和表格可能造成误报。数字出现不能证明组别正确。
- 在新版本目录运行，render 会清理该目录原有 deck.pdf 和 page-数字.png。外部保留原件与上一版。脚本不裁决科学结论、遮挡或主题视觉一致性。母版 XML 字节差异需进一步查看是否仅序列化变化。核对缺字体时先找同字族，替换需记录字体名并重查换行。记录工具版本、时间和每轮实际修复页。
