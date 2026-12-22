# 全屋定制报价体检 MVP(2026-12-23)

业主把2-3家全屋定制报价(Excel/CSV)发来,工具统一口径、挑缺项、生成能拿去跟商家谈的报告。
验证模式:9.9元/份,工具出初稿+人工核一遍;跑满10份真实单再决定自助化/涨价/砍掉。

## 怎么跑
```bash
python3 quote_check.py 商家A.xlsx 商家B.csv --names 商家A 商家B -o report.md
python3 test_quote_check.py   # 回归测试
```
列:项目,规格,单位,数量,单价,金额(表头可换序、可不在首行,按表头名识别;无表头按此序)\nXLSX标准库直读(零依赖):多sheet自动挑报价表、合计行自动排除、公式读缓存值、无缓存按数量x单价估算并提示核对;.xls需另存.xlsx

## 已实现
- 口径陷阱识别:投影/展开/延米/套餐/另计/赠送,每种给追问句
- 缺项预警:8类柜体必查子项(铰链/拉手/见光板/收口条/踢脚线/拉直器/水槽/龙头/抽屉等),同义词归一(箱体=柜体、掩门=柜门、洗菜盆=水槽...)
- 独有项:只报标准子项,整柜打包行不刷屏
- 同项价差:同单位才比,差>=20%标红旗
- 算术核验:数量x单价与金额对不上时提示
- 谈判话术:4句照着念

## 样例
- sample_a.csv 低价套餐型(21948元,缺项11处) vs sample_b.csv 明细型(46746元):sample-report.md
- synth_c.csv 整柜打包型(Hollow luna合成30行):report-ac.md

## 截图OCR入口(2026-12-23新增)
本地RapidOCR(PP-OCR ONNX版,中英默认,图片不上传):表头定位分列、行聚类、误读纠正(门->内/平->本/万字换算)、低置信度与算术对不上告警、多页合并、报告带未核验横幅
```bash
python3 -m venv ~/workspace/.venv-ocr && ~/workspace/.venv-ocr/bin/pip install rapidocr onnxruntime pillow
~/workspace/.venv-ocr/bin/python ocr_quote.py 商家A截图.png -o a.csv
~/workspace/.venv-ocr/bin/python ocr_quote.py A1.png A2.png --compare 商家B.xlsx --names 商家A 商家B -o report.md
~/workspace/.venv-ocr/bin/python test_ocr_quote.py
```
实测:干净截图识别与原表一致(合计21948);缩小+倾斜1.8度+模糊+JPEG55退化版仍全行正确(合计行金额串行,不影响明细)。已知局限:无表头靠位置粗分、斜拍大角度/印章遮挡/手写批注需人工核对,交付前必须对原图核一遍。

## 离营利还差
1. 10份真实报价单(获客落地包见 ../research/acquisition-pack.md:闲鱼成交闭环+小红书只做内容发现不导流,需瑜明出手一次约38分钟,求助邮件草稿在包内未发)
2. 收单入口:Excel/截图都已能收,验证后再做上传页

## 已知局限(Hollow代码审查P0,见../research/code-review-sol.md)
- 不同口径总价不能直接比,报告已提示但未做归一化换算
- 缺项=未写明,不等于漏报;文案已按此写
- 同标准名多行取金额最大行比价,可能错配

## 网页版(公开可用,2026-12-23升级)
index.html 单文件零依赖:与CLI同等能力(口径/缺项/独有项/价差/算术核验/谈判话术),支持CSV上传(UTF-8/GBK自动回退)、Excel复制粘贴(TSV自动识别)、表头乱序、报告下载/打印,数据不上传。回归:node test_web.js(样例合计/缺项11处/价差33%/TSV乱序/合计排除全过)。可直接托管到任意静态站或GitHub Pages;LICENSE为MIT,开源发布只差建仓推送(需瑜明GitHub账号)。
