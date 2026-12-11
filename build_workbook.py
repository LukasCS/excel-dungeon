"""Builds excel-dungeon.xlsx from levels/level1.txt.

    python3 build_workbook.py [map.txt] [out.xlsx] [--moves DDDRRR]

The workbook has four sheets:
  Dungeon   the game: type moves in one cell, the map and status update.
  Speedrun  the same game as one LAMBDA formula (needs Excel 365).
  Engine    one row of plain formulas per move (works in Excel 2010 and later,
            and in LibreOffice).
  Map       the level as one character per cell (Power Query can replace it).
"""

import re
import sys
import xlsxwriter

sys.path.insert(0, __file__.rsplit("/", 1)[0] if "/" in __file__ else ".")
from dungeon.reference import ROWS, COLS, START_HP, MAX_HP, load_map, engine_rows, run, view  # noqa: E402

MAX_MOVES = 400
FIRST = 2  # Engine row holding the start state
LAST = FIRST + MAX_MOVES  # Engine row holding the state after the last move
MAP_TOP = 6  # Dungeon sheet row of map row 1
MAP_LEFT = 1  # Dungeon sheet column (0-based) of map column 1, i.e. column B


FUTURE = ["LAMBDA", "LET", "REDUCE", "SEQUENCE", "MAKEARRAY"]
PARAMS = ["st", "rr", "cc", "sr", "sc", "t", "key", "mv", "m", "ok", "tr", "tc", "act", "hp", "gold", "keys",
          "won", "nr", "nc", "vis", "clr", "msg", "moves", "acc", "s"]


def xl(formula):
    """Write a LAMBDA/LET formula the way Excel stores it in the file:
    new functions get the _xlfn. prefix and LAMBDA/LET names get _xlpm.
    Text inside double quotes is left alone."""
    parts = re.split(r'("(?:[^"]|"")*")', formula)
    out = []
    for i, part in enumerate(parts):
        if i % 2 == 0:
            part = re.sub(r"(?<![\w.])(" + "|".join(FUTURE) + r")\(", r"_xlfn.\1(", part)
            part = re.sub(r"(?<![\w.$!])(" + "|".join(PARAMS) + r")(?![\w(!])", r"_xlpm.\1", part)
        out.append(part)
    return "".join(out)


def col(n):
    """0-based column number to letters."""
    s = ""
    n += 1
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def build(map_path, out_path, moves=""):
    grid = load_map(map_path)
    # Results stored next to each formula, so the file looks right in viewers
    # that do not calculate. Excel and LibreOffice recalculate anyway.
    cached = engine_rows(grid, moves, MAX_MOVES)
    final = run(grid, moves)
    shown = view(grid, final)
    wb = xlsxwriter.Workbook(out_path, {"use_future_functions": True})
    wb.set_properties({"title": "Excel Dungeon", "author": "LukasCS"})

    play = wb.add_worksheet("Dungeon")
    speed = wb.add_worksheet("Speedrun")
    eng = wb.add_worksheet("Engine")
    mp = wb.add_worksheet("Map")

    # ---------------- Map sheet ----------------
    hdr = wb.add_format({"bold": True, "font_color": "#888888"})
    mono = wb.add_format({"font_name": "Consolas", "align": "center"})
    for c in range(COLS):
        mp.write(0, c, f"C{c + 1}", hdr)
        mp.set_column(c, c, 3.2)
    for r, line in enumerate(grid):
        for c, ch in enumerate(line):
            mp.write_string(r + 1, c, ch, mono)
    mp.write(17, 0, "Legend: # wall, . floor, @ start, > stairs (exit), $ gold, k key, + potion, ^ trap, g goblin, o orc, D locked door.")
    mp.write(18, 0, "Edit the characters above to make your own level, or load one with the Power Query in the powerquery folder.")
    wb.define_name("MapTiles", f"=Map!$A$2:${col(COLS - 1)}${ROWS + 1}")
    mp.write(20, 0, "Level file for the Power Query (full path on your computer):", hdr)
    mp.write_string(21, 0, "C:\\ExcelDungeon\\levels\\level1.txt")
    wb.define_name("LevelPath", "=Map!$A$22")

    # ---------------- Engine sheet ----------------
    bold = wb.add_format({"bold": True, "bg_color": "#DDDDDD"})
    heads = ["Step", "Move", "Row change", "Col change", "Target row", "Target col", "Map tile",
             "Visited before", "Cleared before", "Tile now", "Active", "Action", "HP", "Gold", "Keys",
             "Won", "Turn", "Row", "Col", "", "Cleared row", "Cleared col", "Message"]
    for i, h in enumerate(heads):
        eng.write(0, i, h, bold)
    eng.set_column(0, 22, 9)
    eng.set_column(22, 22, 40)
    # start state (row FIRST)
    r0 = FIRST
    eng.write(r0 - 1, 0, 0)
    eng.write(r0 - 1, 1, "start")
    eng.write_formula(r0 - 1, 17, '=SUMPRODUCT((MapTiles="@")*(ROW(MapTiles)-ROW(Map!$A$2)+1))', None, cached[0]["R"])
    eng.write_formula(r0 - 1, 18, '=SUMPRODUCT((MapTiles="@")*(COLUMN(MapTiles)-COLUMN(Map!$A$2)+1))', None, cached[0]["S"])
    eng.write(r0 - 1, 12, START_HP)
    eng.write(r0 - 1, 13, 0)
    eng.write(r0 - 1, 14, 0)
    eng.write_boolean(r0 - 1, 15, False)
    eng.write(r0 - 1, 16, 0)
    eng.write_string(r0 - 1, 20, "")
    eng.write_string(r0 - 1, 21, "")
    eng.write(r0 - 1, 22, "Find the stairs (>)")

    for k in range(FIRST + 1, LAST + 1):
        i = k - FIRST
        p = k - 1  # previous row number
        R = lambda letter, row=k: f"{letter}{row}"  # noqa: E731
        P = lambda letter: f"{letter}{p}"  # noqa: E731
        f = {
            "A": f"{i}",
            "B": f'=IF({i}<=LEN(Moves),UPPER(MID(Moves,{i},1)),"")',
            "C": f'=IF({R("B")}="U",-1,IF({R("B")}="D",1,0))',
            "D": f'=IF({R("B")}="L",-1,IF({R("B")}="R",1,0))',
            "E": f"={P('R')}+{R('C')}",
            "F": f"={P('S')}+{R('D')}",
            "G": f'=IF(OR({R("B")}="U",{R("B")}="D",{R("B")}="L",{R("B")}="R"),INDEX(MapTiles,{R("E")},{R("F")}),"")',
            "H": f"=COUNTIFS($R${FIRST}:{P('R')},{R('E')},$S${FIRST}:{P('S')},{R('F')})>0",
            "I": f"=COUNTIFS($U${FIRST}:{P('U')},{R('E')},$V${FIRST}:{P('V')},{R('F')})>0",
            "J": (f'=IF({R("G")}="","",IF({R("G")}="@",".",IF(AND(ISNUMBER(FIND({R("G")},"$k+^")),{R("H")}),".",'
                  f'IF(AND(ISNUMBER(FIND({R("G")},"goD")),{R("I")}),".",{R("G")}))))'),
            "K": f'=AND({R("G")}<>"",{P("M")}>0,NOT({P("P")}))',
            "L": (f'=IF(NOT({R("K")}),"",IF({R("J")}="#","wall",IF(OR({R("J")}="g",{R("J")}="o"),"fight",'
                  f'IF({R("J")}="D",IF({P("O")}>0,"unlock","locked"),"move"))))'),
            "M": (f'=IF({R("L")}="fight",{P("M")}-IF({R("J")}="g",2,4),IF({R("L")}="move",'
                  f'IF({R("J")}="+",MIN({MAX_HP},{P("M")}+4),IF({R("J")}="^",{P("M")}-3,{P("M")})),{P("M")}))'),
            "N": f'={P("N")}+IF(AND({R("L")}="move",{R("J")}="$"),10,0)',
            "O": f'={P("O")}+IF(AND({R("L")}="move",{R("J")}="k"),1,0)-IF({R("L")}="unlock",1,0)',
            "P": f'=OR({P("P")},AND({R("L")}="move",{R("J")}=">"))',
            "Q": f"={P('Q')}+IF({R('K')},1,0)",
            "R": f'=IF({R("L")}="move",{R("E")},{P("R")})',
            "S": f'=IF({R("L")}="move",{R("F")},{P("S")})',
            "U": f'=IF(OR({R("L")}="fight",{R("L")}="unlock"),{R("E")},"")',
            "V": f'=IF(OR({R("L")}="fight",{R("L")}="unlock"),{R("F")},"")',
            "W": (f'=IF({R("L")}="",{P("W")},IF({R("M")}<=0,"You died.",IF({R("L")}="wall","A wall.",'
                  f'IF({R("L")}="fight","You beat the "&IF({R("J")}="g","goblin","orc")&" and lose "&IF({R("J")}="g",2,4)&" HP.",'
                  f'IF({R("L")}="unlock","You unlock the door.",IF({R("L")}="locked","Locked. Find a key.",'
                  f'IF({R("J")}="$","+10 gold.",IF({R("J")}="k","You pick up a key.",IF({R("J")}="+","A potion: +4 HP.",'
                  f'IF({R("J")}="^","A trap! -3 HP.",IF({R("J")}=">","You escape the dungeon!","")))))))))))'),
        }
        for letter, formula in f.items():
            c = ord(letter) - 65
            if letter == "A":
                eng.write_number(k - 1, c, i)
            else:
                eng.write_formula(k - 1, c, formula, None, cached[i][letter])
    eng.freeze_panes(1, 2)
    for name, letter in [("PosR", "R"), ("PosC", "S"), ("ClrR", "U"), ("ClrC", "V")]:
        wb.define_name(name, f"=Engine!${letter}${FIRST}:${letter}${LAST}")
    for name, letter in [("CurR", "R"), ("CurC", "S"), ("CurHP", "M"), ("CurGold", "N"), ("CurKeys", "O"),
                         ("CurWon", "P"), ("CurTurn", "Q"), ("CurMsg", "W")]:
        wb.define_name(name, f"=Engine!${letter}${LAST}")

    # ---------------- Dungeon sheet ----------------
    title = wb.add_format({"bold": True, "font_size": 18})
    note = wb.add_format({"font_color": "#555555", "text_wrap": False})
    inp = wb.add_format({"font_name": "Consolas", "font_size": 12, "bg_color": "#FFF7D6", "border": 1,
                         "align": "left", "valign": "vcenter"})
    lbl = wb.add_format({"bold": True})
    val = wb.add_format({"font_name": "Consolas", "font_size": 12, "align": "left"})
    play.write(0, 1, "Excel Dungeon", title)
    play.write(1, 1, "Type moves in the yellow cell: U up, D down, L left, R right (for example DDDRRR). "
                     "Add letters to keep going. Delete the cell's text to start over.", note)
    play.write(2, 0, "Moves", lbl)
    play.merge_range(2, 2, 2, COLS, moves, inp)
    play.set_row(2, 22)
    wb.define_name("Moves", "=Dungeon!$C$3")
    play.data_validation(2, 2, 2, 2, {
        "validate": "length", "criteria": "<=", "value": MAX_MOVES,
        "input_title": "Your moves", "input_message": "U, D, L or R per step. Other letters are ignored.",
        "error_title": "Too many moves", "error_message": f"The engine reads at most {MAX_MOVES} moves.",
    })
    play.write(4, 1, "Map (you see 2 squares around every square you have stood on)", note)
    cellf = wb.add_format({"font_name": "Consolas", "font_size": 12, "align": "center", "valign": "vcenter",
                           "bg_color": "#20242C", "font_color": "#9AA0A6"})
    play.set_column(0, 0, 7)
    play.set_column(MAP_LEFT, MAP_LEFT + COLS - 1, 2.9)
    for r in range(ROWS):
        play.set_row(MAP_TOP - 1 + r, 18)
        for c in range(COLS):
            rr, cc = r + 1, c + 1
            t = f"INDEX(MapTiles,{rr},{cc})"
            formula = (
                f'=IF(AND({rr}=CurR,{cc}=CurC),"@",'
                f'IF(COUNTIFS(PosR,">="&{rr - 2},PosR,"<="&{rr + 2},PosC,">="&{cc - 2},PosC,"<="&{cc + 2})=0," ",'
                f'IF(AND(ISNUMBER(FIND({t},"$k+^")),COUNTIFS(PosR,{rr},PosC,{cc})>0),".",'
                f'IF(AND(ISNUMBER(FIND({t},"goD")),COUNTIFS(ClrR,{rr},ClrC,{cc})>0),".",'
                f'IF({t}="@",".",{t})))))'
            )
            play.write_formula(MAP_TOP - 1 + r, MAP_LEFT + c, formula, cellf, shown[r][c])
    rng = f"{col(MAP_LEFT)}{MAP_TOP}:{col(MAP_LEFT + COLS - 1)}{MAP_TOP + ROWS - 1}"
    styles = [
        ('"#"', {"bg_color": "#5A5F69", "font_color": "#5A5F69"}),
        ('" "', {"bg_color": "#000000", "font_color": "#000000"}),
        ('"@"', {"bg_color": "#FFD54A", "font_color": "#000000", "bold": True}),
        ('"g"', {"font_color": "#FF6B6B", "bold": True}),
        ('"o"', {"font_color": "#FF3030", "bold": True}),
        ('"$"', {"font_color": "#FFC400", "bold": True}),
        ('"k"', {"font_color": "#4DD0E1", "bold": True}),
        ('"+"', {"font_color": "#66BB6A", "bold": True}),
        ('"^"', {"font_color": "#CE93D8", "bold": True}),
        ('"D"', {"bg_color": "#8D6E63", "font_color": "#FFFFFF", "bold": True}),
        ('">"', {"bg_color": "#2E7D32", "font_color": "#FFFFFF", "bold": True}),
    ]
    for value, fmt in styles:
        # exact (case-sensitive) match, since "d" and "D" would otherwise be the same
        play.conditional_format(rng, {"type": "formula",
                                      "criteria": f"=EXACT({col(MAP_LEFT)}{MAP_TOP},{value})",
                                      "format": wb.add_format(fmt)})

    sc = MAP_LEFT + COLS + 1  # status column
    hp = final["hp"]
    status_text = (f"You escaped! Score: {final['gold'] + 5 * hp}" if final["won"]
                   else "You died. Delete the moves to try again." if hp <= 0 else "Exploring")
    status = [
        ("HP", f'=MAX(0,CurHP)&" / {MAX_HP}  "&REPT("|",MAX(0,CurHP))', f"{max(0, hp)} / {MAX_HP}  " + "|" * max(0, hp)),
        ("Gold", "=CurGold", final["gold"]),
        ("Keys", "=CurKeys", final["keys"]),
        ("Turn", "=CurTurn", final["turn"]),
        ("Moves left", f"=MAX(0,{MAX_MOVES}-LEN(Moves))", max(0, MAX_MOVES - len(moves))),
        ("Last event", "=CurMsg", final["msg"]),
        ("Status", '=IF(CurWon,"You escaped! Score: "&(CurGold+5*CurHP),IF(CurHP<=0,"You died. Delete the moves to try again.","Exploring"))', status_text),
    ]
    play.set_column(sc, sc, 11)
    play.set_column(sc + 1, sc + 1, 44)
    for i, (k, fml, cv) in enumerate(status):
        play.write(MAP_TOP - 1 + i, sc, k, lbl)
        play.write_formula(MAP_TOP - 1 + i, sc + 1, fml, val, cv)
    legend = [
        "@ you      > stairs (win)",
        "$ gold +10      k key",
        "+ potion +4 HP (max 12)",
        "^ trap -3 HP",
        "g goblin: costs 2 HP to beat",
        "o orc: costs 4 HP to beat",
        "D door: uses one key",
        "Walk into a monster or door to fight or unlock it.",
        "Score when you escape = gold + 5 x HP.",
    ]
    for i, line in enumerate(legend):
        play.write(MAP_TOP + 7 + i, sc + 1, line, note)
    play.activate()
    play.select()
    play.set_first_sheet()
    play.hide_gridlines(2)
    play.set_landscape()
    play.fit_to_pages(1, 1)
    play.print_area(0, 0, MAP_TOP + 16, sc + 1)

    # ---------------- LAMBDA functions ----------------
    s_now = ('LAMBDA(st,rr,cc,LET(t,INDEX(MapTiles,rr,cc),key,"|"&rr&","&cc&"|",'
             'IF(t="@",".",IF(AND(ISNUMBER(FIND(t,"$k+^")),ISNUMBER(FIND(key,INDEX(st,8)))),".",'
             'IF(AND(ISNUMBER(FIND(t,"goD")),ISNUMBER(FIND(key,INDEX(st,9)))),".",t)))))')
    s_start = ('LET(sr,SUMPRODUCT((MapTiles="@")*(ROW(MapTiles)-ROW(Map!$A$2)+1)),'
               'sc,SUMPRODUCT((MapTiles="@")*(COLUMN(MapTiles)-COLUMN(Map!$A$2)+1)),'
               f'CHOOSE({{1,2,3,4,5,6,7,8,9,10}},sr,sc,{START_HP},0,0,0,0,"|"&sr&","&sc&"|","|","Find the stairs (>)"))')
    s_step = (
        'LAMBDA(st,mv,LET(m,UPPER(mv),'
        'ok,AND(OR(m="U",m="D",m="L",m="R"),INDEX(st,3)>0,INDEX(st,6)=0),'
        'tr,INDEX(st,1)+IF(m="U",-1,IF(m="D",1,0)),'
        'tc,INDEX(st,2)+IF(m="L",-1,IF(m="R",1,0)),'
        't,IF(ok,DG_NOW(st,tr,tc),""),'
        'key,"|"&tr&","&tc&"|",'
        'act,IF(NOT(ok),"",IF(t="#","wall",IF(OR(t="g",t="o"),"fight",IF(t="D",IF(INDEX(st,5)>0,"unlock","locked"),"move")))),'
        'hp,IF(act="fight",INDEX(st,3)-IF(t="g",2,4),IF(act="move",IF(t="+",MIN(' + str(MAX_HP) + ',INDEX(st,3)+4),IF(t="^",INDEX(st,3)-3,INDEX(st,3))),INDEX(st,3))),'
        'gold,INDEX(st,4)+IF(AND(act="move",t="$"),10,0),'
        'keys,INDEX(st,5)+IF(AND(act="move",t="k"),1,0)-IF(act="unlock",1,0),'
        'won,IF(OR(INDEX(st,6)=1,AND(act="move",t=">")),1,0),'
        'nr,IF(act="move",tr,INDEX(st,1)),'
        'nc,IF(act="move",tc,INDEX(st,2)),'
        'vis,IF(act="move",INDEX(st,8)&tr&","&tc&"|",INDEX(st,8)),'
        'clr,IF(OR(act="fight",act="unlock"),INDEX(st,9)&tr&","&tc&"|",INDEX(st,9)),'
        'msg,IF(hp<=0,"You died.",IF(act="wall","A wall.",IF(act="fight","You beat the "&IF(t="g","goblin","orc")&" and lose "&IF(t="g",2,4)&" HP.",'
        'IF(act="unlock","You unlock the door.",IF(act="locked","Locked. Find a key.",IF(t="$","+10 gold.",IF(t="k","You pick up a key.",'
        'IF(t="+","A potion: +4 HP.",IF(t="^","A trap! -3 HP.",IF(t=">","You escape the dungeon!","")))))))))),'
        'IF(act="",st,CHOOSE({1,2,3,4,5,6,7,8,9,10},nr,nc,hp,gold,keys,won,INDEX(st,7)+1,vis,clr,msg))))'
    )
    s_run = ('LAMBDA(moves,IF(LEN(moves)=0,DG_START,'
             'REDUCE(DG_START,MID(moves,SEQUENCE(LEN(moves)),1),LAMBDA(acc,mv,DG_STEP(acc,mv)))))')
    s_cell = ('LAMBDA(st,rr,cc,IF(AND(rr=INDEX(st,1),cc=INDEX(st,2)),"@",DG_NOW(st,rr,cc)))')
    lambdas = {"DG_NOW": s_now, "DG_START": s_start, "DG_STEP": s_step, "DG_RUN": s_run, "DG_CELL": s_cell}
    for name, body in lambdas.items():
        wb.define_name(name, xl("=" + body))

    # ---------------- Speedrun sheet ----------------
    speed.write(0, 1, "Speedrun: the whole game in one formula", title)
    speed.write(1, 1, "Needs Excel 365 (LAMBDA, LET, REDUCE, MAKEARRAY). The cell engine on the Dungeon sheet works everywhere.", note)
    speed.write(2, 0, "Moves", lbl)
    speed.merge_range(2, 2, 2, COLS, "", inp)
    speed.write_formula(2, 2, "=Moves", inp)
    speed.write(3, 1, "The yellow cell copies your Dungeon moves; type over it to try a route without touching your game.", note)
    labels = ["Row", "Col", "HP", "Gold", "Keys", "Won", "Turn", "Visited", "Cleared", "Last event"]
    for i, h in enumerate(labels):
        speed.write(5, 1 + i, h, lbl)
    speed.write_dynamic_array_formula(6, 1, 6, 10, xl("=DG_RUN($C$3)"))
    speed.write(8, 1, "Full map (no fog), drawn by MAKEARRAY:", note)
    speed.set_column(1, COLS, 3.2)
    speed.set_column(8, 9, 3.2)
    speed.write_dynamic_array_formula(9, 1, 9 + ROWS - 1, COLS,
                                      xl("=LET(st,DG_RUN($C$3),MAKEARRAY(" + f"{ROWS},{COLS}" + ",LAMBDA(rr,cc,DG_CELL(st,rr,cc))))"),
                                      cellf)
    srng = f"B10:{col(COLS)}{9 + ROWS}"
    for value, fmt in styles:
        speed.conditional_format(srng, {"type": "formula", "criteria": f"=EXACT(B10,{value})",
                                        "format": wb.add_format(fmt)})
    speed.write(10 + ROWS, 1, "Do both engines agree on the moves in the Dungeon sheet?", lbl)
    speed.write_formula(
        10 + ROWS, 12,
        xl('=LET(s,DG_RUN(Moves),IF(AND(INDEX(s,1)=CurR,INDEX(s,2)=CurC,INDEX(s,3)=CurHP,INDEX(s,4)=CurGold,'
        'INDEX(s,5)=CurKeys,INDEX(s,6)=IF(CurWon,1,0),INDEX(s,7)=CurTurn,INDEX(s,10)=CurMsg),"Yes, they agree","NO: they disagree"))'),
        val,
    )
    wb.close()


if __name__ == "__main__":
    args = sys.argv[1:]
    moves = ""
    if "--moves" in args:
        i = args.index("--moves")
        moves = args[i + 1]
        del args[i:i + 2]
    map_path = args[0] if args else "levels/level1.txt"
    out = args[1] if len(args) > 1 else "excel-dungeon.xlsx"
    build(map_path, out, moves)
    print(f"wrote {out}")
