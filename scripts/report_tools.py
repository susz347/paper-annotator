"""V3 report plans, Office Math, visual aids and post-build checks."""
from pathlib import Path
import re
from io import BytesIO
import os
import pymupdf
from docx import Document
from docx.oxml import OxmlElement as E
from docx.oxml.ns import qn
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.opc.constants import RELATIONSHIP_TYPE as RT

def require(ok, message):
    if not ok:
        raise ValueError(message)

def nonblank(val):
    if isinstance(val,list):
        return bool(val) and all(nonblank(item) for item in val)
    return isinstance(val,str) and bool(val.strip())

def element(name, *children):
    obj = E("m:" + name)
    for child in children:
        obj.append(child)
    return obj

def math_nodes(x):
    if isinstance(x, (str, int, float)):
        t = element("t")
        t.text = str(x)
        t.set(qn("xml:space"), "preserve")
        fmt=E("w:rPr")
        font=E("w:rFonts")
        font.set(qn("w:ascii"),"Cambria Math")
        font.set(qn("w:hAnsi"),"Cambria Math")
        fmt.append(font)
        size=E("w:sz")
        size.set(qn("w:val"),"27")
        fmt.append(size)
        return [element("r",fmt,t)]
    if isinstance(x, list):
        return [n for part in x for n in math_nodes(part)]
    require(isinstance(x, dict) and len(x)==1, "公式节点格式有误")
    kind, args = next(iter(x.items()))
    def group(tag, val):
        require(val is not None and val != "" and val != [], "公式缺项")
        return element(tag, *math_nodes(val))
    if kind == "matrix":
        require(args and args[0] and all(len(row)==len(args[0]) for row in args), "矩阵列数不一致")
        mat = element("m", *(element("mr", *(group("e", v) for v in row)) for row in args))
        return [element("d", element("e",mat))]
    if kind == "sum":
        require(isinstance(args,list) and len(args)==3, "求和需下限、上限和表达式")
        op = element("chr")
        op.set(qn("m:val"), "∑")
        return [element("nary",element("naryPr",op),group("sub",args[0]),group("sup",args[1]),group("e",args[2]))]
    formats = {"frac":("f","num","den"),"sub":("sSub","e","sub"),"sup":("sSup","e","sup"),
               "subsup":("sSubSup","e","sub","sup")}
    require(kind in formats, "未知公式节点 "+kind)
    name,*keys = formats[kind]
    require(isinstance(args,list) and len(args)==len(keys),"公式参数数目错误 "+kind)
    return [element(name,*(group(k,v) for k,v in zip(keys,args)))]

def diagram(lines):
    from PIL import Image, ImageFont, ImageDraw
    require(2<=len(lines)<=6, "示意图需 2–6 步")
    fonts=[os.environ.get("PAPER_FONT",""),"C:/Windows/Fonts/msyh.ttc",
           "/System/Library/Fonts/PingFang.ttc","/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"]
    face=next((f for f in fonts if Path(f).is_file()),None)
    require(face,"请用 PAPER_FONT 指向中文字体")
    out=Image.new("RGB",(1680,len(lines)*144+24),"white")
    draw=ImageDraw.Draw(out)
    for i,line in enumerate(lines):
        require(isinstance(line,str) and line.strip() and "\n" not in line,"每步应为单行")
        y=12+144*i
        ink="#12615C" if i==len(lines)-1 else "#233F61"
        draw.rounded_rectangle((20,y,1660,y+114),22,fill="#E4F4F0" if i==len(lines)-1 else "#EDF3FA")
        draw.ellipse((49,y+19,125,y+95),fill=ink)
        font=ImageFont.truetype(face,44)
        draw.text((87,y+54),str(i+1),fill="white",font=font,anchor="mm")
        for size in range(46,33,-2):
            font=ImageFont.truetype(face,size)
            if draw.textlength(line,font=font)<1480:
                break
        else:
            raise ValueError("示意图文字过长，请拆分")
        draw.text((164,y+54),line,fill=ink,font=font,anchor="lm")
        if i<len(lines)-1:
            draw.polygon([(76,y+121),(98,y+121),(87,y+136)],fill=ink)
    buf=BytesIO()
    out.save(buf,format="PNG")
    buf.seek(0)
    return buf

def has_ref(page,ref):
    hit=re.fullmatch(r"(图|表|Fig\.?|Figure|Table)\s*([A-Z]?\d+[a-z]?)",ref,re.I)
    if not hit:
        return False
    token=r"(?:图|Fig(?:ure)?\.?)" if hit[1].lower() in ("图","fig","fig.","figure") else r"(?:表|Table)"
    return bool(re.search(r"(?im)^\s*"+token+r"\s*"+re.escape(hit[2])+r"(?![a-z0-9])",page.get_text()))

def validate(plan,pdf,base):
    mode=plan.get("mode","report")
    require(mode in ("report","full"),"mode 应为 report 或 full")
    entries=plan.get("pages",[])
    ids=[e["page"] for e in entries]
    require(ids and all(type(i)==int and 1<=i<=len(pdf) for i in ids) and ids==sorted(set(ids)), "页码越界、重复、缺失或乱序")
    skip=plan.get("omitted",[])
    omitted=[n for g in skip for n in g["pages"]]
    require(all(g.get("reason","").strip() and g["pages"] for g in skip),"跳页需说明原因")
    require(mode!="full" or not omitted,"精读模式不允许跳页")
    require(sorted(ids+omitted)==list(range(1,len(pdf)+1)),"每页必须恰好出现一次，跳页需写入 omitted")
    require(plan.get("title") and plan.get("header_block"),"缺标题或核心概述")
    for entry in entries:
        parts=entry.get("sections",[])
        require(entry.get("label") and parts and all(nonblank(s.get("body")) for s in parts),"空批注 p."+str(entry["page"]))
        heads=[str(s.get("head","")).lstrip("｜| ") for s in parts]
        require(heads.count("批注")<=1 and all(heads),"小节标题缺失或批注重复")
    pub=plan["publication"]
    status=pub.get("lookup")
    require(status in ("checked","partial","offline","disabled"),"缺文献信息查询状态")
    sources=pub.get("sources",[])
    require(status not in ("checked","partial") or sources,"请提供查询来源，查不到时用 offline 并注明待确认")
    for item in sources:
        require(item["name"] and re.fullmatch(r"https?://[^\s]+",item["url"]) and re.fullmatch(r"\d{4}-\d\d-\d\d",item["accessed"]), "来源需名称、网址和查询日期")
    for item in pub.get("extra",[]):
        if re.search("分区|影响因子|CCF|JCR|JIF|中科院",item["label"],re.I) and not re.search("待确认|不适用|未核实",item["value"]):
            require(re.search(r"20\d\d",item["value"]) and any(s["name"]==item.get("source") for s in sources), "评级需年份和匹配的来源 "+item["label"])
    if status in ("disabled","offline"):
        require(not sources,"未联网时不填写新查询来源")
    notes=[]
    def check_ref(obj):
        page=obj["page"]
        require(page in ids,"引用了未保留的页码 "+str(page))
        if not has_ref(pdf[page-1],obj["ref"]):
            require(obj.get("visual_check","").strip(),f"p.{page} 未定位 {obj['ref']}，请核对截图并记录 visual_check")
            notes.append(f"p.{page} {obj['ref']} 人工核对 {obj['visual_check']}")
    for exp in plan.get("experiments",[]):
        check_ref(exp)
        require(exp.get("priority") in ("必讲","选讲") and exp.get("focus") and exp.get("metrics"),"实验缺优先级、目的或指标")
        require(all(v in ("↑","↓","接近重训","依条件","无方向") for v in exp["metrics"].values()),"指标方向缺失")
        section=next(e for e in entries if e["page"]==exp["page"])["sections"]
        selected=[s for s in section if s.get("ref")==exp["ref"]]
        require(selected,"索引未关联同页实验讲解 "+exp["ref"])
        for name,direction in exp["metrics"].items():
            if direction in ("↑","↓"):
                opposite="↓" if direction=="↑" else "↑"
                require(not any(re.search(re.escape(name)+r"\s*"+opposite,str(s["body"])) for s in selected),"指标方向与右栏冲突 "+name)
    if not plan.get("experiments"):
        require(plan.get("no_experiments_reason"),"缺实验索引或无关键实验的说明")
    blocks=plan.get("lesson",[])
    require(blocks and plan.get("research"),"缺文末讲解或科研思考")
    kinds=[b["kind"] for b in blocks]
    require("step" in kinds and "text" in kinds,"讲解需包含背景和阶段说明")
    for b in blocks:
        k=b["kind"]
        require(k in ("text","step","example","figure","diagram","image","math"),"未知讲解块 "+k)
        if k in ("text","step","example"):
            require(nonblank(b.get("body")),"讲解内容缺失")
            if k=="step":
                require(b.get("head") and b.get("why") and b.get("result") and b.get("page") in ids,"步骤缺标题、动机、结果或来源页")
        elif k=="math":
            require(b.get("label") and b.get("symbols") and b.get("meaning") and b.get("expr") and b.get("page") in ids,"缺公式、来源或解释")
            math_nodes(b["expr"])
        else:
            require(b.get("caption"),"缺图注")
            if k=="figure":
                check_ref(b)
                box=pymupdf.Rect(b["clip"])
                require(not box.is_empty and pdf[b["page"]-1].rect.contains(box),"原图裁剪越界")
            if k=="image":
                require((base/b["file"]).is_file(),"未找到图片 "+b["file"])
    for cap in plan.get("captions",[]):
        require(cap.get("after_page") in [None,"end"]+ids,"图注页码无效")
        if cap.get("image"):
            require((base/cap["image"]).is_file(),"缺图 "+cap["image"])
    return notes


def sources(doc,pub,run):
    p=doc.add_paragraph()
    p.paragraph_format.space_after=Pt(3)
    label={"checked":"已核对","partial":"部分待确认","offline":"未能核实，待确认","disabled":"按要求仅据原文"}[pub["lookup"]]
    run(p,"外部核验　"+label+"　",size=9,bold=True)
    for src in pub.get("sources",[]):
        link=E("w:hyperlink")
        link.set(qn("r:id"),p.part.relate_to(src["url"],RT.HYPERLINK,is_external=True))
        r=run(p,src["name"]+"（"+src["accessed"]+"）  ",size=9)
        r.underline=True
        link.append(r._r)
        p._p.append(link)

def lesson(doc,plan,pdf,base,run,write):
    sec=doc.sections[-1]
    maxw=(sec.page_width-sec.left_margin-sec.right_margin)/360000
    maxh=(sec.page_height-sec.top_margin-sec.bottom_margin)/360000
    def heading(title, new=False):
        write(doc,title,None,head_style="pipe",space_before=8)
        p=doc.paragraphs[-1]
        p.paragraph_format.keep_with_next=True
        if new:
            p.paragraph_format.page_break_before=True
    def center():
        p=doc.add_paragraph()
        p.alignment=Align.CENTER
        p.paragraph_format.space_before=Pt(3)
        p.paragraph_format.space_after=Pt(4)
        return p
    heading(plan.get("lesson_heading","算法解析"),True)
    for b in plan["lesson"]:
        k=b["kind"]
        if k in ("text","step","example"):
            head=b.get("head","")
            if k=="example":
                head="教学示例　"+head
            body=b["body"] if isinstance(b["body"],list) else [b["body"]]
            if k=="step":
                head+=f"　·　p.{b['page']}"
                body=[b["why"],*body,b["result"]]
            start=len(doc.paragraphs)
            write(doc,head,body,size=11.5,space_before=7)
            if k in ("step","example") and sum(len(s) for s in body)<180:
                for part in doc.paragraphs[start:-1]:
                    part.paragraph_format.keep_with_next=True
        elif k=="math":
            p=center()
            p.paragraph_format.keep_with_next=True
            p._p.append(element("oMath",*math_nodes(b["expr"])))
            run(p,f"　{b['label']} · p.{b['page']}",size=9)
            write(doc,None,[b["symbols"],b["meaning"]],size=11)
        else:
            if k=="figure":
                data=pdf[b["page"]-1].get_pixmap(matrix=pymupdf.Matrix(3,3),clip=pymupdf.Rect(b["clip"]),alpha=False)
                source=BytesIO(data.tobytes("png"))
                label=f"原文 p.{b['page']} {b['ref']}"
            elif k=="diagram":
                source=diagram(b["lines"])
                label="教学示意图"
            else:
                source=str(base/b["file"])
                label="辅助示意图"
            p=center()
            p.paragraph_format.keep_with_next=True
            width=min(float(b.get("width_cm",16)),maxw-.25)
            require(width>0,"图片宽度须为正数")
            shape=p.add_run().add_picture(source,width=Cm(width))
            scale=min(1,Cm(maxh*.61)/shape.height)
            shape.width,shape.height=round(shape.width*scale),round(shape.height*scale)
            shape._inline.docPr.set("descr",b["caption"])
            run(center(),label+"　"+b["caption"],size=9.5)
    if plan.get("experiments"):
        heading("重点实验索引")
        for e in sorted(plan["experiments"],key=lambda x:x["priority"]!="必讲"):
            metrics="、".join(n+v for n,v in e["metrics"].items())
            write(doc,f"{e['priority']}　p.{e['page']} {e['ref']}",e["focus"]+"　"+metrics,head_style="inline",size=10.5,indent=False)
    heading("科研思考")
    for b in plan["research"]:
        require(nonblank(b.get("body")) and nonblank(b.get("head")),"科研思考缺标题或正文")
        write(doc,b["head"],b["body"],size=11)
        doc.paragraphs[-1].paragraph_format.keep_together=True

def audit(path,plan,report):
    doc=Document(path)
    body=doc._element.body
    txt="\n".join(body.xpath(".//w:t/text()"))
    items=plan["lesson"]
    images=sum(b["kind"] in ("figure","image","diagram") for b in items)
    eq=sum(b["kind"]=="math" for b in items)
    labels=[f"p.{e['page']}" for e in plan["pages"]]
    rows=[r for t in doc.tables for r in t.rows]
    page_labels=[s for r in rows for s in r.cells[-1]._tc.xpath(".//w:t/text()") if re.fullmatch(r"p\.\d+",s)]
    width=doc.sections[-1].page_width-doc.sections[-1].left_margin-doc.sections[-1].right_margin
    checks={
        "page_sequence":page_labels==labels and report["rendered"]==[e["page"] for e in plan["pages"]],
        "images":len(body.xpath("./w:p//w:drawing"))==images,
        "equations":len(body.xpath(".//m:oMath"))==eq,
        "headings":"｜｜" not in txt,
        "examples":txt.count("教学示例")>=sum(b["kind"]=="example" for b in items),
        "steps":all(b["head"] in txt for b in items if b["kind"]=="step"),
        "index":all(e["focus"] in txt for e in plan.get("experiments",[])),
        "image_width":all(sh.width<=width for sh in doc.inline_shapes),
        "photo_links":all(x.get(qn("r:embed")) in doc.part.rels for x in body.xpath(".//a:blip")),
        "no_blank_rows":not report["empty_cells"] and all(r._tr.xpath(".//w:t") for r in rows),
        "research":"｜科研思考" in txt,
    }
    return {"checks":checks,"ok":all(checks.values()),"lesson_images":images,"native_equations":eq,
            "manual_review":["图表与指标口径","原图完整及分页","公式与符号","示例、假设和作者结论的边界","外部来源与年份"]}
