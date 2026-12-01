import datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.chart import LineChart, Reference
from openpyxl.chart.axis import DateAxis
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule

OUT="/home/user/test/Trainingslog.xlsx"
NAVY="FF1F3864"; GREY="FF555555"
thin=Side(style="thin",color="FFBFBFBF"); BOX=Border(top=thin,bottom=thin,left=thin,right=thin)
YEL=PatternFill("solid",fgColor="FFFFF2CC"); HDR=PatternFill("solid",fgColor="FFF2F2F2"); NAV=PatternFill("solid",fgColor=NAVY)
def F(**k): return Font(name="Arial",**k)
DATEF="DD.MM.YYYY"
wb=Workbook(); wb.remove(wb.active)

def widths(ws,d):
    for k,v in d.items(): ws.column_dimensions[k].width=v
def title(ws,t,sub,last):
    ws["B2"]=t; ws["B2"].font=F(sz=16,b=True,color=NAVY)
    ws["B3"]=sub; ws["B3"].font=F(sz=10,color=GREY); ws["B3"].alignment=Alignment(wrap_text=True,vertical="top")
    ws.merge_cells(f"B3:{last}3"); ws.row_dimensions[3].height=44
def section(ws,r,t,last,c0="B"):
    ws[f"{c0}{r}"]=t; ws.merge_cells(f"{c0}{r}:{last}{r}")
    ws[f"{c0}{r}"].font=F(sz=12,b=True,color="FFFFFFFF"); ws[f"{c0}{r}"].fill=NAV
def header(ws,r,vals,c=2,h=None):
    for i,v in enumerate(vals):
        x=ws.cell(r,c+i,v); x.font=F(b=True); x.fill=HDR; x.border=BOX; x.alignment=Alignment(wrap_text=True,vertical="center")
    if h: ws.row_dimensions[r].height=h
def cell(ws,r,c,v,fmt=None,inp=False,bold=False,wrap=True,border=True,color=None):
    x=ws.cell(r,c,v); x.font=F(b=bold,color=("FF0000FF" if inp else color))
    if inp: x.fill=YEL
    if border: x.border=BOX
    x.alignment=Alignment(wrap_text=wrap,vertical="top")
    if fmt: x.number_format=fmt
    return x
def text(ws,r,t,last,h=None,sz=10,bold=False):
    ws[f"B{r}"]=t; ws[f"B{r}"].font=F(sz=sz,b=bold); ws[f"B{r}"].alignment=Alignment(wrap_text=True,vertical="top")
    ws.merge_cells(f"B{r}:{last}{r}")
    if h: ws.row_dimensions[r].height=h

# ================= START =================
st=wb.create_sheet("Start")
widths(st,{"A":3,"B":40,"C":18,"D":60})
title(st,"Trainingslog — Hannes Schacher",
 "Fußball · Innenverteidiger · 23 Jahre · 192 cm. Winterpause 30.11.2026 – 17.01.2027: stärker, stabiler, schneller in die Rückrunden-Vorbereitung.","D")
section(st,5,"Einstellungen (gelbe Felder = Eingabe)","D")
S_START,S_1RM,S_GR="Start!$C$6","Start!$C$7","Start!$C$8"
for r,(a,v,fmt,n) in enumerate([
  ("Start Winterpause (Montag)",dt.date(2026,11,30),DATEF,"Woche 1 beginnt an diesem Montag. Alle Wochennummern rechnen sich daraus."),
  ("Planungs-1RM Kniebeuge (kg)",131,"0.0","Aus 4×5 @ 112,5 kg am 23.09. (Epley: Gewicht × (1 + Wdh./30)). Die Kniebeuge-Gewichte im Blatt „Plan“ = dieser Wert × %. Nach dem Retest anpassen."),
  ("Körpergröße (m)",1.92,"0.00","Angabe Hannes 01.12.2026 (InBody-Ausdruck hatte fälschlich 187 cm).")],start=6):
    cell(st,r,2,a,bold=True); cell(st,r,3,v,fmt,inp=True); cell(st,r,4,n,color=GREY).font=F(sz=10,color=GREY)
section(st,10,"Kennzahlen (automatisch)","D")
K=[("Aktuelle Woche",f'=IF(TODAY()<{S_START},"vor Start",IF(TODAY()>{S_START}+48,"beendet",INT((TODAY()-{S_START})/7)+1))',"0","Woche 1-7"),
   ("Bestes gesch. 1RM Kniebeuge (kg)","=_xlfn.MAXIFS('Log Kraft'!$S$2:$S$400,'Log Kraft'!$E$2:$E$400,\"Kniebeuge\")","0.0","aus „Log Kraft“"),
   ("Bestes gesch. 1RM Bankdrücken (kg)","=_xlfn.MAXIFS('Log Kraft'!$S$2:$S$400,'Log Kraft'!$E$2:$E$400,\"Bankdrücken\")","0.0","aus „Log Kraft“"),
   ("Kraft-Volumen diese Woche (kg)","=IF(ISNUMBER(C11),SUMIFS('Log Kraft'!$T$2:$T$400,'Log Kraft'!$B$2:$B$400,C11),0)","#,##0","Summe Gewicht × Wdh."),
   ("Lauf-Kilometer diese Woche","=IF(ISNUMBER(C11),SUMIFS('Log Lauf'!$E$2:$E$300,'Log Lauf'!$B$2:$B$300,C11),0)","0.0","aus „Log Lauf“"),
   ("Lauf-Minuten diese Woche","=IF(ISNUMBER(C11),SUMIFS('Log Lauf'!$D$2:$D$300,'Log Lauf'!$B$2:$B$300,C11),0)","0","aus „Log Lauf“"),
   ("Körpergewicht letzte Messung (kg)","=LOOKUP(9.99E+307,'Körperdaten'!$C$8:$C$30)","0.0","aus „Körperdaten“"),
   ("Skelettmuskelmasse letzte Messung (kg)","=LOOKUP(9.99E+307,'Körperdaten'!$D$8:$D$30)","0.0","aus „Körperdaten“"),
   ("Tests verbessert",'=COUNTIF(Tests!$F$6:$F$20,">0")&" von "&COUNT(Tests!$F$6:$F$20)',None,"nach dem Retest am 16.01.")]
for i,(a,f,fmt,n) in enumerate(K):
    r=11+i; cell(st,r,2,a,bold=True); c=cell(st,r,3,f,fmt); c.alignment=Alignment(horizontal="right"); cell(st,r,4,n).font=F(sz=10,color=GREY)
r=21
section(st,r,"So funktioniert das System","D"); r+=1
for t in ["1. „Diese Woche“ zeigt automatisch den Plan der aktuellen Woche (Tag, Übung, Sätze × Wdh. @ Gewicht, RPE). Andere Woche ansehen: Wochennummer ins gelbe Feld dort eintragen.",
          "2. Nach jeder Einheit im Chat Feedback geben: Übung, Gewicht und Wdh. je Satz, RPE bzw. wie viele Wdh. noch gegangen wären, und das Gefühl. Läufe: Dauer, Distanz, ggf. Puls.",
          "3. Die Werte kommen in „Log Kraft“ bzw. „Log Lauf“. Danach werden die nächsten Vorgaben im Blatt „Plan“ angepasst. Übersicht aller Wochen: „Übersicht“.",
          "4. „Verlauf“ zeigt das gesch. 1RM von Kniebeuge und Bankdrücken und die InBody-Werte. „Tests“: Ausgangstest 05.12., Retest 16.01."]:
    text(st,r,t,"D",h=30); r+=1
r+=1; section(st,r,"Progressionsregel","D"); r+=1
for t in ["Alle Sätze im Zielbereich bei RPE ≤ 8 sauber geschafft → nächste Woche wie geplant steigern (Beine +2,5-5 kg, Oberkörper +1,25-2,5 kg).",
          "Wiederholungsziel verfehlt oder RPE 9-10 → Gewicht halten bzw. Woche wiederholen, Technik im Fokus.",
          "Home-Einheiten (Körpergewicht/Bänder/Wackelbrett): Progression über Wdh., Tempo oder Bandstärke."]:
    text(st,r,t,"D",h=28); r+=1
r+=1; section(st,r,"Bausteine (werden im Plan nur mit Namen genannt)","D"); r+=1
for a,b in [("Warm-up Kraft","10 Min. Rad/Rudern locker, Band-Eversion 2×15, Einbeinstand Wackelbrett 2×30 s, 2 Aufwärmsätze der ersten Übung."),
            ("Aufwärmen Lauf/Sprint/Sprung","10 Min. einlaufen, Skippings, Anfersen, Beinschwingen, Seit- und Rückwärtslaufen, 3 Steigerungsläufe."),
            ("Stabi-Zirkel (1 Runde)","Plank 45 s · Seitstütz je 30 s · Dead Bug 10/Seite · Einbeinstand Wackelbrett Augen zu je 30 s · Monster Walk Miniband 15 Schritte/Richtung · Band-Eversion 15/Seite. 1 Min. Pause zwischen Runden."),
            ("Sprunggelenk-Prehab","Wackelbrett 3×30 s/Seite, Theraband-Eversion 3×15, Wadenheben exzentrisch 2×12."),
            ("Cool-down / Mobility","Hamstring-, Hüftbeuger-, Adduktoren-Dehnung je 2×30 s/Seite, 90/90-Hüfte, Sprunggelenk-Mobilisation an der Wand.")]:
    cell(st,r,2,a,bold=True); c=cell(st,r,3,b); st.merge_cells(f"C{r}:D{r}"); st.row_dimensions[r].height=42; r+=1
r+=1; section(st,r,"Ernährung & Regeneration","D"); r+=1
for t in ["Ca. 3.000-3.200 kcal an Trainingstagen, ca. 2.700 kcal an Ruhetagen (InBody-Empfehlung: 3.059 kcal). Eiweiß 150-170 g/Tag (≈ 1,8-2,0 g/kg), auf 3-4 Mahlzeiten verteilt.",
          "Ziel bis Mitte Januar: +0,5-1 kg Muskelmasse bei ~10-12 % Körperfett. 8 h+ Schlaf. Kohlenhydrate vor intensiven Tagen. Gelenkschmerz = abbrechen und melden.",
          "Philosophie und Baustein-Definitionen auch in der Obsidian-Notiz „Trainingsplan (Wochenvorlage)“."]:
    text(st,r,t,"D",h=30); r+=1

# ================= PLAN data =================
MON=dt.date(2026,11,30); TAGE=["Mo","Di","Mi","Do","Fr","Sa","So"]
rows=[]
def add(w,d,einheit,uebung,s=None,wdh=None,pct=None,kg=None,ausf="",rpe="",hinw=""):
    rows.append(dict(w=w,d=d,e=einheit,u=uebung,s=s,wdh=wdh,pct=pct,kg=kg,a=ausf,rpe=rpe,h=hinw))
KB_=[(3,5,.76),(4,6,.78),(4,6,.82),(3,5,.80),(4,5,.86),(4,4,.90),(3,3,.935)]
BSS=[(3,8,24),(3,8,26),(3,8,28),(2,8,26),(3,8,28),(3,6,30),(3,6,30)]
NHC=[(3,5,""),(3,6,""),(4,6,""),(2,5,""),(3,6,""),(3,6,"5 s ablassen"),(2,5,"")]
WAD=[(3,12,""),(3,15,""),(3,15,"mit KH"),(2,12,""),(3,15,"mit KH"),(3,10,"explosiv"),(2,10,"explosiv")]
BOX_=[(3,5,"Boxjumps"),(3,5,"Boxjumps"),(3,5,"Boxjumps"),None,(3,5,"Boxjumps"),(4,4,"Boxjumps, höhere Box"),(3,3,"Boxjumps, max. Höhe")]
STB=[2,3,3,2,3,2,2]
BD=[(3,8,45),(4,8,47.5),(4,8,50),(3,8,47.5),(4,6,52.5),(4,5,55),(3,5,57.5)]
KZ=[(3,8,"Körpergewicht"),(4,8,"Körpergewicht"),(4,6,"+5 kg Zusatz"),(3,8,"Körpergewicht"),(4,6,"+5 kg Zusatz"),(4,5,"+7,5 kg Zusatz"),(3,5,"+7,5 kg Zusatz")]
RDL=[(3,8,26),(3,8,28),(4,8,28),(2,8,26),(3,8,30),(4,6,32),(3,6,32)]
HT=[(3,10,20,""),(3,10,22,""),(3,10,24,""),(2,10,20,""),(3,10,24,""),(3,8,26,"explosiv"),(3,6,26,"explosiv")]
RU=[(3,10),(3,10),(4,10),(2,10),(3,10),(3,8),(3,8)]
CP=[(2,"20 s"),(3,"20 s"),(3,"25 s"),(2,"20 s"),(3,"25 s"),(3,"30 s"),(2,"30 s")]
PP=[(3,10),(3,10),(3,12),(2,10),(3,12),(3,12),(2,12)]
LL=["25-30 Min.","35-40 Min.","40-45 Min.","30 Min. (optional)","40 Min.","30 Min.","25 Min."]
def kraftA(w,d):
    i=w-1; E="Kraft A — Beine/Explosiv"
    add(w,d,E,"Warm-up Kraft",ausf="siehe Start › Bausteine")
    s,r,p=KB_[i]; add(w,d,E,"Kniebeuge",s,r,pct=p,rpe="6-7" if w==1 else ("8" if w>=6 else "7-8"),
        hinw={1:"Wiedereinstieg nach Pause — Technik & Tiefe",4:"Weihnachten: halten, nicht steigern",7:"wenn RPE ≤ 8: danach 1 Satz max. Wdh. @ 115 kg → neues 1RM"}.get(w,""))
    s,r,k=BSS[i]; add(w,d,E,"Bulgarian Split Squat",s,r,kg=k,ausf="KH je Hand, Wdh. pro Seite",rpe="7")
    s,r,a=NHC[i]; add(w,d,E,"Nordic Hamstring Curls",s,r,ausf=("exzentrisch, "+a) if a else "exzentrisch, 3-4 s ablassen",rpe="8",hinw="Hamstring-Schwachstelle")
    s,r,a=WAD[i]; add(w,d,E,"Wadenheben einbeinig",s,r,ausf=("Stufe, "+a) if a else "Stufe",hinw="Sprunggelenk")
    if BOX_[i]: s,r,a=BOX_[i]; add(w,d,E,"Sprünge",s,r,ausf=a,hinw="weich & leise landen")
    add(w,d,E,"Stabi-Zirkel",ausf=f"{STB[i]} Runden (siehe Bausteine)")
def kraftB(w,d):
    i=w-1; E="Kraft B — Oberkörper/Hüfte"
    add(w,d,E,"Warm-up Kraft",ausf="siehe Start › Bausteine")
    s,r,k=BD[i]; add(w,d,E,"Bankdrücken",s,r,kg=k,rpe="7" if w<6 else "8",hinw="Zweikampf-Robustheit")
    s,r,a=KZ[i]; add(w,d,E,"Klimmzüge",s,r,ausf=a,rpe="7-8",hinw="im Wechsel mit Bankdrücken")
    s,r,k=RDL[i]; add(w,d,E,"Rumänisches Kreuzheben",s,r,kg=k,ausf="KH je Hand",rpe="7")
    s,r,k,a=HT[i]; add(w,d,E,"Hip Thrust einbeinig",s,r,kg=k,ausf="Wdh. pro Seite"+(", "+a if a else ""),rpe="7")
    s,r=RU[i]; add(w,d,E,"Rudern",s,r,ausf="KH/Kabel — Gewicht bitte loggen",rpe="7")
    s,a=CP[i]; add(w,d,E,"Copenhagen Plank",s,a+"/Seite",ausf="Knie aufgelegt",hinw="Leiste/Adduktoren")
    s,r=PP[i]; add(w,d,E,"Pallof Press",s,r,ausf="Band, Wdh. pro Seite")
def laufL(w,d):
    E="Lauf locker + Prehab"
    add(w,d,E,"Lauf locker",ausf=LL[w-1]+", Tempo zum Reden",rpe="4-5",hinw="alternativ Rad 45 Min.")
    add(w,d,E,"Sprunggelenk-Prehab",ausf="siehe Bausteine")
    add(w,d,E,"Cool-down / Mobility",ausf="10 Min.")
def mob(w,d): add(w,d,"Pause / Mobility","Cool-down / Mobility",ausf="15 Min. + Rad im Alltag",hinw="kein Krafttraining")
def pause(w,d,h="Erholung: Schlaf, Essen"): add(w,d,"Pause","Pause",hinw=h)
def athC(w,d):
    E="Athletik C — einbeinig/Stabilität"
    add(w,d,E,"Stabi-Zirkel",ausf="3 Runden (siehe Bausteine)")
    add(w,d,E,"Einbein-Kniebeuge auf Bank",3,8,ausf="Wdh. pro Seite, kontrolliert",rpe="7")
    add(w,d,E,"Sprunggelenk-Prehab",ausf="siehe Bausteine")
def schnell(w,d,s):
    E="Schnellkraft (IV-spezifisch)"
    add(w,d,E,"Aufwärmen Lauf/Sprint/Sprung",ausf="siehe Bausteine")
    add(w,d,E,"Kopfball-Sprünge",s,5,ausf="beidbeinig + einbeinig aus 3 Schritten",hinw="max. Höhe, volle Pause")
    add(w,d,E,"Skater Jumps",s,"6/Bein",ausf="seitlich, stabil landen")
    add(w,d,E,"Medizinball-Würfe",s,5,ausf="Brustpass + Überkopf gegen Wand")
    add(w,d,E,"Kniebeuge (schnell)",s,3,pct=.80,ausf="explosiv hoch",rpe="6",hinw="Geschwindigkeit, nicht Gewicht")
def intens(w,d,txt,h=""):
    add(w,d,"Lauf intensiv","Aufwärmen Lauf/Sprint/Sprung",ausf="siehe Bausteine")
    add(w,d,"Lauf intensiv","Lauf intensiv",ausf=txt,rpe="8-9",hinw=h)
def tests(w,d,label):
    E=label
    add(w,d,E,"Aufwärmen Lauf/Sprint/Sprung",ausf="15 Min., siehe Bausteine")
    add(w,d,E,"Test: 30-m-Sprint (10-m-Zwischenzeit)",ausf="3 Versuche, bester zählt, stoppen lassen",hinw="→ Blatt „Tests“")
    add(w,d,E,"Test: Standweitsprung + Jump & Reach",ausf="je 3 Versuche, bester zählt",hinw="→ Blatt „Tests“")
    add(w,d,E,"Test: 3.000-m-Lauf",ausf="auf Zeit",rpe="9",hinw="→ Blatt „Tests“")
    add(w,d,E,"Test: Liegestütze, Plank, Einbein-Kniebeuge",ausf="jeweils max., sauber",hinw="kann auch am Folgetag sein")
# Woche 1
pause(1,0,"Winterpause-Start (vorbei)"); kraftA(1,1); laufL(1,2); kraftB(1,3); mob(1,4); tests(1,5,"Ausgangstests"); pause(1,6)
for w in (2,3):
    kraftA(w,0); laufL(w,1); kraftB(w,2); mob(w,3); athC(w,4)
    intens(w,5,("4" if w==2 else "5")+"×4 Min. @ ~90 % HFmax, 3 Min. Gehpause"); pause(w,6)
kraftA(4,0); laufL(4,1); kraftB(4,2); pause(4,3,"Heiligabend — frei"); pause(4,4,"1. Weihnachtstag — frei"); pause(4,5,"2. Weihnachtstag — frei")
add(4,6,"Lauf (optional)","Lauf intensiv",ausf="Fahrtspiel 30 Min., 8-10 Tempowechsel nach Gefühl",rpe="7",hinw="optional")
kraftA(5,0); laufL(5,1); kraftB(5,2); pause(5,3,"Silvester — frei"); pause(5,4,"Neujahr — frei")
intens(5,5,"4×4 Min. @ ~90 % HFmax + 6×20 m Sprint"); athC(5,6)
kraftA(6,0); laufL(6,1); kraftB(6,2); mob(6,3); schnell(6,4,3)
intens(6,5,"6×10 m Antritt + 6×20 m aus Rückwärtslauf → Drehung → Sprint (2 Min. Pause) + 2×(10×15 s schnell / 15 s Pause)","IV: Stürmer startet hinter dich"); pause(6,6)
kraftA(7,0); laufL(7,1); kraftB(7,2); schnell(7,3,2); mob(7,4); tests(7,5,"Retest"); pause(7,6,"Ende Winterpause — gleich Vorbereitung")

# ================= PLAN sheet =================
pl=wb.create_sheet("Plan")
hd=["Schlüssel","Woche","Datum","Tag","Einheit","Übung","Sätze","Wdh.","% 1RM","Gewicht (kg)","Ausführung","RPE","Hinweis","Vorgabe","Übung|Woche"]
widths(pl,{"A":9,"B":7,"C":11,"D":5,"E":28,"F":34,"G":7,"H":10,"I":8,"J":11,"K":40,"L":7,"M":34,"N":44,"O":14})
header(pl,1,hd,c=1,h=30)
for i,x in enumerate(rows):
    r=i+2
    pl.cell(r,1,f'=B{r}&"|"&COUNTIF(B$2:B{r},B{r})')
    pl.cell(r,2,x["w"]); pl.cell(r,3,MON+dt.timedelta(days=7*(x["w"]-1)+x["d"])).number_format=DATEF
    pl.cell(r,4,TAGE[x["d"]]); pl.cell(r,5,x["e"]); pl.cell(r,6,x["u"])
    pl.cell(r,7,x["s"]); pl.cell(r,8,x["wdh"])
    if x["pct"]:
        pl.cell(r,9,x["pct"]).number_format="0%"
        pl.cell(r,10,f"=ROUND({S_1RM}*I{r}/2.5,0)*2.5").number_format="0.0"
    else:
        pl.cell(r,10,x["kg"]).number_format="0.0"
    pl.cell(r,11,x["a"]); pl.cell(r,12,x["rpe"]); pl.cell(r,13,x["h"])
    pl.cell(r,14,f'=IF(AND(G{r}="",H{r}=""),K{r}&"",G{r}&"×"&H{r}&IF(ISNUMBER(J{r})," @ "&J{r}&" kg","")&IF(K{r}<>""," · "&K{r},""))')
    pl.cell(r,15,f'=F{r}&"|"&B{r}')
    for c in range(1,16):
        x_=pl.cell(r,c); x_.font=F(color=("FF0000FF" if c in (7,8,9,11,12,13) or (c==10 and not rows[i]["pct"]) else None)); x_.border=BOX
        x_.alignment=Alignment(wrap_text=c in (5,6,11,13,14),vertical="top")
NPLAN=len(rows)+1
pl.freeze_panes="C2"; pl.auto_filter.ref=f"A1:O{NPLAN}"
pl.cell(1,9).comment=Comment("Nur Kniebeuge: Gewicht = Planungs-1RM (Start!C7) × %, auf 2,5 kg gerundet.","Claude")
pl.cell(1,1).comment=Comment("Hilfsspalten A und O nicht überschreiben — „Diese Woche“ und „Übersicht“ lesen darüber.","Claude")
for c in "AO": pl.column_dimensions[c].hidden=False

# ================= DIESE WOCHE =================
dw=wb.create_sheet("Diese Woche",1)
widths(dw,{"A":3,"B":6,"C":11,"D":28,"E":34,"F":48,"G":7,"H":36})
dw["B2"]="Diese Woche"; dw["B2"].font=F(sz=16,b=True,color=NAVY)
dw["B4"]="Woche automatisch:"; dw["B4"].font=F(b=True); dw.merge_cells("B4:C4")
dw["D4"]=f"=IF(TODAY()<{S_START},1,MIN(7,INT((TODAY()-{S_START})/7)+1))"; dw["D4"].font=F(b=True)
dw["B5"]="Andere Woche (1-7):"; dw["B5"].font=F(b=True); dw.merge_cells("B5:C5")
dw["D5"].fill=YEL; dw["D5"].font=F(color="FF0000FF"); dw["D5"].border=BOX
dw["E5"]="← leer lassen = aktuelle Woche"; dw["E5"].font=F(sz=10,color=GREY)
dw["B6"]="Angezeigt:"; dw["B6"].font=F(b=True); dw.merge_cells("B6:C6")
dw["D6"]='=IF(ISNUMBER(D5),D5,D4)'; dw["D6"].font=F(b=True,sz=12,color=NAVY)
dw["E6"]=f'="Woche "&D6&":  "&TEXT({S_START}+(D6-1)*7,"DD.MM.")&" – "&TEXT({S_START}+(D6-1)*7+6,"DD.MM.YYYY")'
dw["E6"]=f'="Mo "&DAY({S_START}+(D6-1)*7)&"."&MONTH({S_START}+(D6-1)*7)&". bis So "&DAY({S_START}+(D6-1)*7+6)&"."&MONTH({S_START}+(D6-1)*7+6)&"."'
dw["E6"].font=F(b=True)
dv=DataValidation(type="whole",operator="between",formula1="1",formula2="7",allow_blank=True); dw.add_data_validation(dv); dv.add("D5")
header(dw,8,["Tag","Datum","Einheit","Übung","Vorgabe","RPE","Hinweis"],h=22)
N=40
for i in range(N):
    r=9+i; k=f'$D$6&"|"&{i+1}'
    m=f"MATCH({k},Plan!$A$2:$A${NPLAN},0)"
    def g(col): return f'=IFERROR(INDEX(Plan!${col}$2:${col}${NPLAN},{m})&"","")'
    dw.cell(r,2,f'=IFERROR(IF(INDEX(Plan!$D$2:$D${NPLAN},{m})=IFERROR(INDEX(Plan!$D$2:$D${NPLAN},MATCH($D$6&"|"&{i},Plan!$A$2:$A${NPLAN},0)),"#"),"",INDEX(Plan!$D$2:$D${NPLAN},{m})),"")' if i else g("D"))
    dw.cell(r,3,f'=IF(B{r}="","",INDEX(Plan!$C$2:$C${NPLAN},{m}))').number_format="DD.MM."
    dw.cell(r,4,f'=IF(B{r}="","",INDEX(Plan!$E$2:$E${NPLAN},{m}))')
    dw.cell(r,5,g("F")); dw.cell(r,6,g("N")); dw.cell(r,7,g("L")); dw.cell(r,8,g("M"))
    for c in range(2,9):
        x=dw.cell(r,c); x.font=F(b=c in (2,4)); x.alignment=Alignment(wrap_text=True,vertical="top")
dw.conditional_formatting.add(f"B9:H{8+N}",FormulaRule(formula=[f'$B9<>""'],fill=PatternFill("solid",fgColor="FFDCE6F1")))
dw.conditional_formatting.add(f"B9:H{8+N}",FormulaRule(formula=[f'$E9<>""'],border=Border(bottom=thin)))
dw.freeze_panes="B9"

# ================= ÜBERSICHT =================
ub=wb.create_sheet("Übersicht",2)
widths(ub,{"A":3,"B":30,**{c:17 for c in "CDEFGHI"}})
title(ub,"Übersicht Winterpause — alle 7 Wochen","Liest automatisch aus „Plan“. Phasen: W1 Erholen & Testen · W2-3 Fundament · W4-5 Weihnachten (W4 Erhalt, W5 wieder voll) · W6-7 Kraft → Schnelligkeit, Retest 16.01.","I")
header(ub,5,["Übung"]+[f"W{w}\n{(MON+dt.timedelta(days=7*(w-1))).strftime('%d.%m.')}" for w in range(1,8)],h=30)
groups=[("Kraft A — Beine/Explosiv",["Kniebeuge","Bulgarian Split Squat","Nordic Hamstring Curls","Wadenheben einbeinig","Sprünge"]),
        ("Kraft B — Oberkörper/Hüfte",["Bankdrücken","Klimmzüge","Rumänisches Kreuzheben","Hip Thrust einbeinig","Rudern","Copenhagen Plank","Pallof Press"]),
        ("Schnellkraft (W6-7)",["Kopfball-Sprünge","Skater Jumps","Kniebeuge (schnell)"]),
        ("Laufen",["Lauf locker","Lauf intensiv"])]
r=6
for gname,ex in groups:
    section(ub,r,gname,"I"); r+=1
    for e in ex:
        cell(ub,r,2,e,bold=True)
        for w in range(1,8):
            cell(ub,r,2+w,f'=IFERROR(INDEX(Plan!$N$2:$N${NPLAN},MATCH($B{r}&"|"&{w},Plan!$O$2:$O${NPLAN},0)),"–")').font=F(sz=9)
        ub.row_dimensions[r].height=40 if gname!="Laufen" else 70; r+=1
ub.freeze_panes="C6"

# ================= LOG KRAFT =================
lk=wb.create_sheet("Log Kraft")
hd=["Datum","Woche","Einheit","Ort","Übung"]
for s in range(1,7): hd+= [f"S{s} kg",f"S{s} Wdh"]
hd+=["RPE","Gesch. 1RM (kg)","Volumen (kg)","Notizen","#Kniebeuge","#Bankdrücken"]
header(lk,1,hd,c=1,h=30)
widths(lk,{"A":11,"B":7,"C":9,"D":7,"E":28,**{chr(70+i):6.5 for i in range(12)},"R":6,"S":10,"T":10,"U":60,"V":7,"W":7})
old=[("19.08.2026","A","Gym","Kniebeuge",[(120,4)],8,"Testtermin, noch vor Beginn des strukturierten Plans"),
 ("02.09.2026","A","Gym","Nordic Hamstring Curls",[(None,6),(None,6),(None,5),(None,5)],9,"Bis Muskelversagen, ca. 5-6 Wdh je Satz (4 Sätze)"),
 ("02.09.2026","A","Gym","Kniebeuge",[(102.5,5)]*4,None,"Zielvorgabe exakt getroffen (4x5 @ 102,5 kg) — RPE nicht angegeben"),
 ("02.09.2026","A","Gym","Bulgarian Split Squat",[(28,8)]*3,None,"Kurzhantel(n) 28 kg, im Wechsel mit Rumänischem Kreuzheben"),
 ("02.09.2026","A","Gym","Rumänisches Kreuzheben",[(28,8)]*3,None,"Kurzhantel(n) 28 kg, im Wechsel mit Bulgarian Split Squat"),
 ("03.09.2026","B","Gym","Schrägbankdrücken Kurzhantel",[(24,7)]*3,None,"Kurzhanteln 24 kg je Seite, im Wechsel mit Klimmzügen"),
 ("03.09.2026","B","Gym","Klimmzüge",[(None,10)]*3,None,"Im Wechsel mit Schrägbankdrücken"),
 ("03.09.2026","B","Gym","Bankdrücken",[(40,10)]*6,None,"6 Sätze à 10 Wdh. mit 40 kg"),
 ("03.09.2026","B","Gym","Schulterdrücken",[],None,"3 Sätze — Wiederholungszahl/Gewicht nicht angegeben"),
 ("03.09.2026","B","Gym","Rudern",[],None,"3 Sätze — Wiederholungszahl/Gewicht nicht angegeben"),
 ("03.09.2026","B","Gym","Bauchtraining",[],None,"10 Min., zeitbasiert statt Satz/Wdh."),
 ("16.09.2026","A","Gym","Kniebeuge",[(110,5)]*4,None,"4x5 @ 110 kg — über der Zielvorgabe (~107,5 kg). RPE nicht angegeben. Datum geschätzt (Gym-Tag der Woche 14.–19.09.)."),
 ("23.09.2026","A","Gym","Kniebeuge",[(112.5,5)]*4,None,"4x5 @ 112,5 kg — Progression +2,5 kg nach Regel. Gefühl laut Hannes „okay“ (≈ RPE 7–8)."),
 ("23.09.2026","A","Gym","Nordic Hamstring Curls",[],None,"Durchgeführt, Sätze/Wdh. nicht angegeben."),
 ("23.09.2026","A","Gym","Hip Thrust einbeinig",[(22,None)],None,"Einbeinig mit 22 kg Zusatzgewicht (neu statt Bulgarian Split Squat). Sätze/Wdh. nicht angegeben."),
 ("23.09.2026","A","Gym","Sprünge",[],None,"Boxjumps durchgeführt, Details nicht angegeben."),
 ("24.09.2026","B","Gym","Zusatzblock Oberkörper (Plan)",[],None,"Laut Plan durchgeführt (Bankdrücken, Klimmzüge/Latzug, Pallof Press, Prehab) — Werte nicht angegeben."),
 ("27.09.2026","-","?","Armtraining (MD+1)",[],None,"Am Tag nach dem Spiel, zusätzlich zur Sauna. Umfang nicht angegeben.")]
NL=400
for i in range(NL-1):
    r=i+2
    if i<len(old):
        d,e,o,u,sets,rpe,n=old[i]
        lk.cell(r,1,dt.datetime.strptime(d,"%d.%m.%Y").date()); lk.cell(r,3,e); lk.cell(r,4,o); lk.cell(r,5,u)
        for j,(kg,w) in enumerate(sets): lk.cell(r,6+2*j,kg); lk.cell(r,7+2*j,w)
        lk.cell(r,18,rpe); lk.cell(r,21,n)
    lk.cell(r,1).number_format=DATEF
    lk.cell(r,2,f'=IF(A{r}="","",IF(A{r}<{S_START},"vor WP",INT((A{r}-{S_START})/7)+1))')
    prods=",".join(f"N(F{r})*0+IF(ISNUMBER({chr(70+2*j)}{r}),{chr(70+2*j)}{r}*(1+N({chr(71+2*j)}{r})/30),0)".replace(f"N(F{r})*0+","") for j in range(6))
    lk.cell(r,19,f'=IF(MAX({prods})=0,"",MAX({prods}))').number_format="0.0"
    vol="+".join(f"N({chr(70+2*j)}{r})*N({chr(71+2*j)}{r})" for j in range(6))
    lk.cell(r,20,f'=IF(E{r}="","",{vol})').number_format='#,##0;-#,##0;"-"'
    lk.cell(r,22,f'=IF(E{r}="Kniebeuge",COUNTIF(E$2:E{r},"Kniebeuge"),"")')
    lk.cell(r,23,f'=IF(E{r}="Bankdrücken",COUNTIF(E$2:E{r},"Bankdrücken"),"")')
    for c in range(1,24): lk.cell(r,c).font=F(color=("FF808080" if c in (22,23) else None))
    lk.cell(r,21).alignment=Alignment(wrap_text=False)
lk.freeze_panes="F2"
lk["E1"].comment=Comment("Exakte Übungsnamen aus der Liste verwenden (z. B. „Kniebeuge“, „Bankdrücken“) — Verlauf und Übersicht filtern danach.","Claude")
lk["S1"].comment=Comment("Automatisch: bestes gesch. 1RM (Epley) aus allen Sätzen der Zeile. Nicht überschreiben.","Claude")
lk["V1"].comment=Comment("Hilfsspalten für das Blatt „Verlauf“ — nicht überschreiben.","Claude")

# Listen (hidden)
ls=wb.create_sheet("Listen")
ex=sorted({x["u"] for x in rows if x["s"] is not None or x["u"] in ("Lauf locker",)} | {o[3] for o in old} | {"Kniebeuge","Bankdrücken","Schulterdrücken"})
ex=[e for e in ex if not e.startswith("Test:") and not e.startswith("Lauf")]
ls["A1"]="Übungen"
for i,e in enumerate(ex): ls.cell(i+2,1,e)
ls["C1"]="Einheiten Lauf"
for i,e in enumerate(["locker","Intervalle","Sprints","Fahrtspiel","Test","Rad"]): ls.cell(i+2,3,e)
ls.sheet_state="hidden"
dv=DataValidation(type="list",formula1=f"=Listen!$A$2:$A${len(ex)+1}",allow_blank=True,errorStyle="information",showErrorMessage=True,
                  errorTitle="Neue Übung?",error="Name nicht in der Liste — für die Diagramme exakte Namen verwenden.")
lk.add_data_validation(dv); dv.add(f"E2:E{NL}")

# ================= LOG LAUF =================
lf=wb.create_sheet("Log Lauf")
header(lf,1,["Datum","Woche","Einheit","Dauer (min)","Distanz (km)","Pace (min/km)","Ø Puls","RPE","Notizen"],c=1,h=30)
widths(lf,{"A":11,"B":7,"C":12,"D":10,"E":10,"F":11,"G":8,"H":6,"I":60})
for r in range(2,301):
    lf.cell(r,1).number_format=DATEF
    lf.cell(r,2,f'=IF(A{r}="","",IF(A{r}<{S_START},"vor WP",INT((A{r}-{S_START})/7)+1))')
    lf.cell(r,6,f'=IF(AND(ISNUMBER(D{r}),ISNUMBER(E{r})),IF(E{r}>0,D{r}/E{r}/1440,""),"")').number_format="[m]:ss"
    for c in range(1,10): lf.cell(r,c).font=F()
lf.freeze_panes="C2"
dv2=DataValidation(type="list",formula1="=Listen!$C$2:$C$7",allow_blank=True,errorStyle="information"); lf.add_data_validation(dv2); dv2.add("C2:C300")
lf["F1"].comment=Comment("Automatisch aus Dauer ÷ Distanz.","Claude")

# ================= TESTS =================
ts=wb.create_sheet("Tests")
widths(ts,{"A":3,"B":40,"C":10,"D":16,"E":16,"F":14,"G":44})
title(ts,"Leistungstests Winterpause","Gelbe Felder ausfüllen: Ausgangstest Sa 05.12., Retest Sa 16.01. Verbesserung rechnet automatisch (positiv = besser). Zeiten in Sekunden (3.000 m in 12:30 → 750).","G")
header(ts,5,["Test","Einheit","Ausgang 05.12.","Retest 16.01.","Verbesserung","Hinweis"])
T=[("10-m-Sprint (Antritt)","s",1,"Zwischenzeit beim 30-m-Sprint"),("30-m-Sprint","s",1,"bester von 3"),
   ("Jump & Reach (Kopfballsprung)","cm",0,"Reichhöhe im Sprung minus im Stand"),("Standweitsprung","cm",0,"bester von 3"),
   ("3.000-m-Lauf","s",1,"Zeit in Sekunden"),("Liegestütze max.","Wdh.",0,"saubere Ausführung"),
   ("Plank max.","s",0,"bis Technikverlust"),("Einbein-Kniebeuge auf Bank (schwächere Seite)","Wdh.",0,"kontrolliert"),
   ("Kniebeuge gesch. 1RM","kg",0,"Ausgang = Planungs-1RM, Retest aus Log W7")]
for i,(n,u,low,h) in enumerate(T):
    r=6+i; cell(ts,r,2,n); cell(ts,r,3,u); cell(ts,r,4,None,"0.0",inp=True); cell(ts,r,5,None,"0.0",inp=True); cell(ts,r,7,h).font=F(sz=10,color=GREY)
    a,b=("D","E") if low else ("E","D")
    cell(ts,r,6,f'=IF(AND(ISNUMBER(D{r}),ISNUMBER(E{r})),{a}{r}-{b}{r},"")',"+0.0;-0.0;0")
ts["D14"]=f"={S_1RM}"; ts["D14"].font=F(color="FF008000"); ts["D14"].fill=PatternFill(None)
ts.conditional_formatting.add("F6:F14",CellIsRule(operator="greaterThan",formula=["0"],fill=PatternFill("solid",fgColor="FFC6EFCE")))
ts.conditional_formatting.add("F6:F14",CellIsRule(operator="lessThan",formula=["0"],fill=PatternFill("solid",fgColor="FFFFC7CE")))

# ================= KÖRPERDATEN =================
kd=wb.create_sheet("Körperdaten")
widths(kd,{"A":3,"B":30,"C":13,"D":13,"E":14,"F":12,"G":13,"H":40})
title(kd,"Körperdaten (InBody 570)","Messung 20.08.2026 wurde mit 187 cm erfasst, tatsächlich 192 cm → fettfreie Masse/SMM vermutlich leicht unterschätzt, Körperfett-% leicht überschätzt. Bei der nächsten Messung 192 cm angeben.","H")
header(kd,7,["Messung","Gewicht (kg)","SMM (kg)","Körperfett (%)","EZW/GKW","BMI (echte Größe)","Quelle"])
H=[(dt.date(2019,12,29),74.8,39.9,6.0,0.376),(dt.date(2020,10,3),83.1,42.8,9.9,0.370),(dt.date(2021,12,16),85.2,43.3,10.9,0.375),
   (dt.date(2025,4,20),83.5,43.6,9.3,0.365),(dt.date(2026,8,20),84.7,43.0,11.2,0.373)]
for i in range(10):
    r=8+i
    vals=H[i] if i<len(H) else (None,)*5
    for j,v in enumerate(vals): cell(kd,r,2+j,v,[DATEF,"0.0","0.0","0.0","0.000"][j],inp=(i>=len(H)))
    cell(kd,r,7,f'=IF(ISNUMBER(C{r}),C{r}/{S_GR}^2,"")',"0.0")
    cell(kd,r,8,"InBody-Ausdruck (Foto 01.12.2026)" if i<len(H) else ("nächste Messung ca. Mitte Januar" if i==len(H) else None)).font=F(sz=10,color=GREY)
r=19; kd[f"B{r}"]="Details 20.08.2026"; kd[f"B{r}"].font=F(b=True,sz=12,color=NAVY)
for j,(a,b) in enumerate([("Körperfettmasse","9,5 kg"),("Fettfreie Masse","75,2 kg"),("Viszeraler Fettlevel","3 (Norm 1-9)"),("Grundumsatz","1.995 kcal"),
     ("Empfohlene Kalorienaufnahme","3.059 kcal"),("Magermasse Bein rechts / links","12,04 / 12,17 kg → ausgeglichen"),("Magermasse Arm rechts / links","4,18 / 4,06 kg → ausgeglichen")]):
    cell(kd,20+j,2,a,bold=True); cell(kd,20+j,3,b); kd.merge_cells(f"C{20+j}:E{20+j}")

# ================= VERLAUF =================
vl=wb.create_sheet("Verlauf")
widths(vl,{"A":3,"B":6,"C":11,"D":10,"E":3,"F":6,"G":11,"H":10})
vl["B2"]="Verlauf"; vl["B2"].font=F(sz=16,b=True,color=NAVY)
vl["B3"]="Diagrammdaten lesen automatisch aus „Log Kraft“ (exakte Namen „Kniebeuge“/„Bankdrücken“). Die Diagramme werden bei jedem Log-Update auf die neue Anzahl Einträge erweitert."
vl["B3"].font=F(sz=10,color=GREY); vl["B3"].alignment=Alignment(wrap_text=True); vl.merge_cells("B3:H3"); vl.row_dimensions[3].height=40
header(vl,5,["#","Datum","Kniebeuge 1RM"],c=2); header(vl,5,["#","Datum","Bankdr. 1RM"],c=6)
for k in range(1,41):
    r=5+k
    for c0,col in ((2,"V"),(6,"W")):
        vl.cell(r,c0,k).font=F(color=GREY)
        m=f"MATCH({k},'Log Kraft'!${col}$2:${col}${NL},0)"
        vl.cell(r,c0+1,f"=IFERROR(INDEX('Log Kraft'!$A$2:$A${NL},{m}),\"\")").number_format=DATEF
        vl.cell(r,c0+2,f"=IFERROR(INDEX('Log Kraft'!$S$2:$S${NL},{m}),\"\")").number_format="0.0"
nk=sum(1 for o in old if o[3]=="Kniebeuge"); nb=sum(1 for o in old if o[3]=="Bankdrücken")
def chart(t,ycol,xcol,r1,r2,anchor,ytitle,sheet=vl,series_title=None):
    ch=LineChart(); ch.title=t; ch.style=2; ch.height=7.5; ch.width=16
    ch.y_axis.title=ytitle; ch.x_axis=DateAxis(crossAx=100); ch.x_axis.number_format="dd.mm.yy"; ch.x_axis.majorTimeUnit="days"
    ch.y_axis.crossAx=500
    for yc in ycol:
        ch.add_data(Reference(sheet,min_col=yc,min_row=r1-1,max_row=r2),titles_from_data=True)
    ch.set_categories(Reference(sheet,min_col=xcol,min_row=r1,max_row=r2))
    for s in ch.series: s.marker.symbol="circle"; s.smooth=False
    ch.roundedCorners=False; ch.x_axis.delete=False; ch.y_axis.delete=False
    ch.legend.position="b"; ch.legend.overlay=False; ch.title.overlay=False if hasattr(ch.title,"overlay") else None
    vl.add_chart(ch,anchor)
chart("Kniebeuge — gesch. 1RM (kg)",[4],3,6,5+nk,"J5","kg")
chart("Bankdrücken — gesch. 1RM (kg)",[8],7,6,5+nb,"J21","kg")
chart("InBody — Gewicht & Skelettmuskelmasse (kg)",[3,4],2,8,12,"J37","kg",sheet=kd)

order=["Start","Diese Woche","Übersicht","Plan","Log Kraft","Log Lauf","Tests","Körperdaten","Verlauf","Listen"]
wb._sheets=[wb[n] for n in order]
for ws in wb.worksheets: ws.sheet_view.showGridLines = ws.title in ("Plan","Log Kraft","Log Lauf","Listen")
wb.active=0
for ws in wb.worksheets:
    ws.sheet_properties.pageSetUpPr.fitToPage=True; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0; ws.page_setup.orientation="landscape"
wb.save(OUT)
print(len(rows),"Planzeilen", NPLAN)
