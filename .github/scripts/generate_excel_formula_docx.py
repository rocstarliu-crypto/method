from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from pathlib import Path

OUT = Path("outputs/环评常用Excel公式/环评工程师常用Excel公式学习手册_V1.0.docx")
OUT.parent.mkdir(parents=True, exist_ok=True)

doc = Document()
sec = doc.sections[0]
sec.top_margin=sec.bottom_margin=Cm(2)
sec.left_margin=sec.right_margin=Cm(2.2)
for n in ["Normal","Title","Heading 1","Heading 2","Heading 3"]:
    st=doc.styles[n]
    st.font.name="Microsoft YaHei"
    st._element.rPr.rFonts.set(qn("w:eastAsia"),"Microsoft YaHei")
doc.styles["Normal"].font.size=Pt(10.5)

def formula(s):
    p=doc.add_paragraph()
    p.paragraph_format.left_indent=Cm(0.7)
    r=p.add_run(s); r.font.name="Consolas"; r.font.size=Pt(10)

def table(headers, rows):
    t=doc.add_table(rows=1, cols=len(headers)); t.style="Table Grid"; t.alignment=WD_TABLE_ALIGNMENT.CENTER
    for i,h in enumerate(headers):
        t.rows[0].cells[i].text=h
        for r in t.rows[0].cells[i].paragraphs[0].runs: r.bold=True
    for row in rows:
        cs=t.add_row().cells
        for i,v in enumerate(row): cs[i].text=str(v)
    doc.add_paragraph()

p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
r=p.add_run("环评工程师常用 Excel 公式学习手册"); r.bold=True; r.font.size=Pt(22)
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.add_run("Method 学习闭环 · V1.0")
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.add_run("适用：环境影响评价、污染源核算、水平衡、设备清单、标准匹配、台账整理")
doc.add_page_break()

doc.add_heading("0. 五分钟快速认识",1)
doc.add_paragraph("本手册不追求背几百个函数，而是把环评工作中最常见的 Excel 任务归并为 8 类：判断、查找、汇总、筛选、去重、文本清洗、组合逻辑和复杂公式可读化。")
table(["任务类型","优先学习公式","环评典型用途"],[
["条件判断","IF / IFS / IFERROR","是否达标、是否纳入、是否平衡、错误兜底"],
["查找匹配","XLOOKUP / VLOOKUP","污染物→标准限值、物料→系数、设备→参数"],
["条件汇总","SUMIF / SUMIFS / COUNTIF / COUNTIFS","按装置、污染物、去向汇总水量/排放量"],
["动态筛选","FILTER","自动抽取符合条件的整组记录"],
["去重排序","UNIQUE / SORT","生成唯一污染物、设备、用水类别清单"],
["文本处理","LEFT / RIGHT / MID / TEXTBEFORE / TEXTAFTER","拆标准号、编号、单位、复合字段"],
["组合逻辑","AND / OR","多条件达标、多条件纳入"],
["复杂公式可读化","LET","把长公式拆成变量，便于审查和维护"]])
doc.add_paragraph("建议顺序：IF → SUMIFS → XLOOKUP → FILTER → UNIQUE/SORT → 文本函数 → AND/OR → LET。")

doc.add_heading("1. 主题边界",1)
doc.add_paragraph("这里的“环评常用 Excel 公式”指在环境影响评价报告编制和辅助计算中，用 Excel 完成数据判断、匹配、汇总、筛选、整理和校核所需的高频公式。")
doc.add_heading("1.1 典型业务",2)
for x in ["污染源核算：产生量、削减量、排放量、排放浓度、年排放量。","水平衡：新鲜水、损耗、回用、废水去向、平衡差值。","标准匹配：污染物名称匹配标准限值、排放口类别匹配控制要求。","设备/原辅料清单：分类汇总、去重、筛选、编号拆分。","数据一致性：空值、异常值、重复项、条件校验。"]:
    doc.add_paragraph(x,style="List Bullet")

doc.add_heading("2. 知识地图：公式在数据流程中的位置",1)
table(["流程","核心问题","常用公式"],[
["输入","是否为空/格式是否正确","IF、IFERROR、TRIM"],
["清洗","复合文字如何拆开","LEFT、RIGHT、MID、TEXTBEFORE、TEXTAFTER、SUBSTITUTE"],
["匹配","标准/系数在哪里","XLOOKUP、VLOOKUP"],
["判断","是否达标/是否纳入","IF、IFS、AND、OR"],
["汇总","某装置/污染物合计多少","SUMIF、SUMIFS、COUNTIF、COUNTIFS、SUMPRODUCT"],
["筛选","只看符合条件的记录","FILTER"],
["去重","生成唯一清单","UNIQUE、SORT"],
["复杂计算","公式太长难维护","LET、ROUND"]])

doc.add_heading("3. 条件判断：IF / IFS / IFERROR",1)
doc.add_heading("3.1 IF：如果……那么……否则……",2)
formula("=IF(条件, 条件成立时返回什么, 条件不成立时返回什么)")
doc.add_paragraph("水平衡差值 K2 为 0 时："); formula('=IF(K2=0,"平衡","不平衡")')
doc.add_paragraph("排放浓度小于等于标准限值时："); formula('=IF(H2<=I2,"达标","超标")')
doc.add_heading("3.2 IFS：多个等级判断",2); formula('=IFS(ABS(K2)=0,"完全平衡",ABS(K2)<=0.01,"可复核",TRUE,"需检查")')
doc.add_heading("3.3 IFERROR：失败时给出明确提示",2); formula('=IFERROR(XLOOKUP(A2,标准库!A:A,标准库!B:B),"未找到标准")')
doc.add_paragraph("关键原则：错误兜底不能把“未知”伪装成“0”。标准未匹配应明确提示。")

doc.add_heading("4. 条件汇总：SUMIF / SUMIFS / COUNTIF / COUNTIFS",1)
doc.add_heading("4.1 SUMIF：一个条件求和",2); formula('=SUMIF(H:H,"废水",J:J)')
doc.add_paragraph("翻译：H 列等于“废水”的那些行，把对应 J 列加起来。")
doc.add_heading("4.2 SUMIFS：多个条件求和",2); formula('=SUMIFS(排放量列,装置列,"生产装置A",污染物列,"COD")')
doc.add_paragraph("这是环评核算最实用的函数之一：按装置+污染物、废水类别+去向等多条件汇总。")
doc.add_heading("4.3 COUNTIF / COUNTIFS：统计数量",2); formula('=COUNTIFS(装置列,"装置A",是否纳入列,"是")')

doc.add_heading("5. 查找匹配：XLOOKUP / VLOOKUP",1)
doc.add_heading("5.1 XLOOKUP：新表优先",2)
formula('=XLOOKUP(要找的值,去哪里找,找到后返回哪一列,[找不到显示什么])')
formula('=XLOOKUP(A2,标准库!A:A,标准库!D:D,"未匹配")')
doc.add_paragraph("人话：拿 A2 的污染物名称，到标准库 A 列找，找到同一行后返回 D 列标准限值。")
doc.add_heading("5.2 VLOOKUP：老表常见",2); formula('=VLOOKUP(A2,标准库!A:D,4,FALSE)')
doc.add_paragraph("VLOOKUP 要求查找列在区域最左侧，且返回列通过列序号指定；插列后更容易出错。")
doc.add_heading("5.3 常见组合",2); formula('=IF(A2="","",XLOOKUP(A2,标准库!A:A,标准库!D:D,"未找到"))')

doc.add_heading("6. 动态筛选与去重：FILTER / UNIQUE / SORT",1)
doc.add_heading("6.1 FILTER",2); formula('=FILTER(A2:M100,A2:A100="是","无符合记录")')
formula('=FILTER(A2:M100,(A2:A100="是")*(B2:B100="生产用水"),"无符合记录")')
doc.add_paragraph("乘号表示 AND；加号常用于 OR 条件。")
doc.add_heading("6.2 UNIQUE / SORT",2); formula('=SORT(UNIQUE(B2:B1000))')
doc.add_paragraph("适合自动生成污染物、设备、用水类别唯一清单。")

doc.add_heading("7. 文本处理：MID / LEFT / RIGHT / TEXTBEFORE / TEXTAFTER",1)
doc.add_paragraph('假设 A2 = “DA001-废气排放口”。')
formula('=LEFT(A2,5)'); formula('=MID(A2,7,5)'); formula('=TEXTBEFORE(A2,"-")'); formula('=TEXTAFTER(A2,"-")')
doc.add_paragraph("有稳定分隔符时，TEXTBEFORE/TEXTAFTER 通常比按固定字符位置截取更稳。")
doc.add_heading("7.1 清理脏数据",2); formula('=TRIM(A2)'); formula('=SUBSTITUTE(A2,"m³/a","")')
doc.add_paragraph("重要原则：数值和单位最好从源头分列存储，不要长期依赖文本清洗补救表结构。")

doc.add_heading("8. 多条件逻辑：AND / OR",1)
formula('=IF(AND(H2<=I2,J2="正常"),"达标","复核")')
formula('=IF(OR(B2="COD",B2="氨氮"),"重点核查","一般")')

doc.add_heading("9. 数值计算与校核：ROUND / ABS / SUMPRODUCT",1)
formula('=ROUND(产生量*处理效率,3)')
doc.add_paragraph("ROUND 会改变实际数值；只想显示小数位时，应优先改单元格显示格式。")
formula('=IF(ABS(进水-出水-损耗)<=0.001,"平衡","检查")')
formula('=SUMPRODUCT(B2:B10,C2:C10)')
doc.add_paragraph("SUMPRODUCT：逐行相乘后再求和，适合“原料用量×产生系数”等成组计算。")

doc.add_heading("10. 复杂公式可读化：LET",1)
formula('=LET(用量,B2,系数,C2,效率,D2,产生量,用量*系数,排放量,产生量*(1-效率),排放量)')
doc.add_paragraph("LET 的核心价值是给中间量命名，让复杂环评公式可读、可审查、可维护。")

doc.add_heading("11. 环评综合案例",1)
doc.add_heading("11.1 污染物自动匹配排放标准",2)
formula('C2 = XLOOKUP(A2,标准库!A:A,标准库!D:D,"未匹配")')
formula('D2 = IF(C2="未匹配","待核查",IF(B2<=C2,"达标","超标"))')
doc.add_heading("11.2 废水按去向汇总",2)
formula('=SUMIFS(J:J,H:H,"厂区污水站")')
formula('=SUMIFS(J:J,H:H,"回用",A:A,"是")')
doc.add_heading("11.3 自动生成纳入平衡的明细",2)
formula('=FILTER(源数据!A2:M500,源数据!A2:A500="是","无记录")')
doc.add_heading("11.4 设备清单去重并统计",2)
formula('=SORT(UNIQUE(设备明细!B2:B1000))'); formula('=COUNTIF(设备明细!B:B,A2)')
doc.add_heading("11.5 提取排放口编号",2)
formula('=TEXTBEFORE(A2,"-")'); formula('=LEFT(A2,FIND("-",A2)-1)')

doc.add_heading("12. 常见错误与避坑",1)
table(["问题","风险","处理"],[
["名称看起来一样却查不到","#N/A","检查空格/隐藏字符；TRIM 清洗"],
["VLOOKUP 插列","列序号错位","新表优先 XLOOKUP"],
["数字和单位混在一个单元格","求和/匹配困难","数值与单位分列"],
["FILTER 无结果","#CALC!","设置 if_empty 参数"],
["IFERROR 全部变空白","掩盖关键错误","关键核算保留“未匹配”等提示"],
["ROUND 与显示格式混淆","累计误差","只显示时改格式；规则要求时才 ROUND"],
["超长公式","难审查","用辅助列或 LET"],
["名称作为唯一主键","改字即失配","重要库增加稳定编号"]])

doc.add_heading("13. 公式速查表",1)
table(["公式","一句话理解","优先级"],[
["IF","如果……则……否则……","★★★★★"],["SUMIFS","按多个条件求和","★★★★★"],["XLOOKUP","找一项并返回另一列","★★★★★"],
["FILTER","按条件抽取整组记录","★★★★★"],["COUNTIFS","按多个条件计数","★★★★☆"],["UNIQUE","去重","★★★★☆"],
["SORT","排序","★★★★☆"],["IFERROR","错误兜底","★★★★☆"],["TEXTBEFORE/TEXTAFTER","按分隔符拆文字","★★★★☆"],
["LEFT/RIGHT/MID","按字符位置截取","★★★☆☆"],["AND/OR","组合判断","★★★★☆"],["ROUND/ABS","精度与差值校核","★★★★☆"],
["SUMPRODUCT","逐行乘积后求和","★★★☆☆"],["LET","给中间量命名","★★★☆☆"],["VLOOKUP","老项目常见查找","★★★☆☆"]])

doc.add_heading("14. 建议学习路线",1)
for x in ["第1阶段：IF、SUMIFS、XLOOKUP。","第2阶段：FILTER、UNIQUE、SORT、COUNTIFS。","第3阶段：TEXTBEFORE/TEXTAFTER、LEFT/RIGHT/MID、TRIM、SUBSTITUTE。","第4阶段：AND/OR、ROUND/ABS、SUMPRODUCT、LET。"]:
    doc.add_paragraph(x)
doc.add_paragraph("学习标准不是“见过公式”，而是能把公式翻译成人话，并能从实际环评任务反推该用哪类公式。")

doc.add_heading("15. 自测题",1)
qs=["为什么新建表优先 XLOOKUP？","汇总“装置A+COD”的排放量为什么用 SUMIFS？","如何自动抽取 A列=“是”的整行数据？","A2 为 DA001-废气排放口，如何得到 DA001？","为什么标准匹配失败时不建议返回 0？","ABS 在水平衡校核中解决什么问题？","什么时候用 ROUND，什么时候只改显示格式？","LET 对复杂环评公式最大的价值是什么？"]
for i,q in enumerate(qs,1): doc.add_paragraph(f"{i}. {q}")
doc.add_heading("15.1 参考答案",2)
ans=["XLOOKUP 的查找列与返回列独立指定，默认精确匹配，结构调整后通常更稳。","因为同时存在装置和污染物两个条件。",'=FILTER(数据区域,A列范围="是","无记录")。','=TEXTBEFORE(A2,"-")；旧版可用 LEFT+FIND。',"因为“未找到”是未知，不等于零；返回0可能造成错误结论。","把正负差值统一为绝对偏差，便于容差判断。","业务规则要求真实四舍五入时用 ROUND；仅显示时改单元格格式。","把中间变量命名，使公式可读、可审查、可维护。"]
for i,a in enumerate(ans,1): doc.add_paragraph(f"{i}. {a}")

doc.add_heading("16. 知识缺口与下一步",1)
doc.add_paragraph("本手册覆盖公式层。下一步应继续学习：Excel 表结构设计、Power Query/Python 批量数据处理，以及公式依赖和自动化回归测试。最适合的实操成果是一份“环评 Excel 公式练习工作簿”。")

doc.add_heading("17. 参考资料",1)
doc.add_paragraph("函数语义以 Microsoft Excel 官方帮助文档为主要依据，核验日期：2026-09-20。")
for x in ["Microsoft Support：XLOOKUP function","Microsoft Support：VLOOKUP function","Microsoft Support：FILTER function","Microsoft Support：Excel functions by category"]:
    doc.add_paragraph(x,style="List Bullet")

for sec in doc.sections:
    f=sec.footer.paragraphs[0]; f.alignment=WD_ALIGN_PARAGRAPH.CENTER; f.add_run("Method 学习成果 · 环评工程师常用 Excel 公式 · V1.0")

doc.save(OUT)
print(OUT)
