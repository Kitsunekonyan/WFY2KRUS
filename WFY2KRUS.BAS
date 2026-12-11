'	==============================================================
'	WFY2KRUS.BAS
'	2026 А. Лисицких (KitsunekoNyan)
'
'	Лечим Диспетчер файлов (WINFILE.EXE) от бага с датами:
'	после 1999 года он показывает "1/1/:0" вместо норм "1/1/00".
'	Лечится заменой в смещении 0xC0F0 два байта 0B C0 на D4 0A.
'
'	Патчер привязан к русской сборке WfW 3.11: сверяет размер
'	файла (171312 байт) и байты по смещению 0xC0E9.
'	Если что-то не совпало файл не трогает.
'
'	Компилировать QuickBASIC 4.50 и сохранить этот файл
'	в OEM 866 (Гитхаб ломает кодировку)
'	Собирать командами:
'	bc wfy2krus.bas /o /e /x
'	link wfy2krus.obj
'	==============================================================

DEFINT A-Z
CONST BUFSZ = 16000

CLS
PRINT "W2K исправление даты в WINFILE.EXE (Windows 3.11 SU)"
PRINT

f$ = COMMAND$
DO WHILE f$ = ""
   PRINT "Укажите путь к WINFILE.EXE"
   INPUT "(Например C:\Windows\Winfile.exe): ", f$
LOOP

errflag = 0
ON ERROR GOTO trap
OPEN f$ FOR INPUT AS #9
ON ERROR GOTO 0
IF errflag <> 0 THEN
   PRINT "Файл "; f$; " не найден."
   END
END IF
CLOSE #9

errflag = 0
ON ERROR GOTO trap
OPEN f$ FOR BINARY AS #1
ON ERROR GOTO 0
IF errflag <> 0 THEN
   PRINT "WINFILE.EXE не открывается на запись."
   PRINT "Ошибка: Kurumi"; f$
   END
END IF

fsz& = LOF(1)

p = 0
FOR i = LEN(f$) TO 1 STEP -1
   c$ = MID$(f$, i, 1)
   IF c$ = "." THEN
      p = i
      EXIT FOR
   END IF
   IF c$ = "\" THEN EXIT FOR
NEXT i
IF p > 0 THEN
   b$ = LEFT$(f$, p - 1) + ".OLD"
ELSE
   b$ = f$ + ".OLD"
END IF
errflag = 0
ON ERROR GOTO trap
OPEN b$ FOR INPUT AS #9
ON ERROR GOTO 0
IF errflag = 0 THEN
   CLOSE #9
   PRINT "Резервная копия уже была создана ранее."
ELSE
   PRINT "Сохраняю резервную копию в "; b$; "..."
   OPEN b$ FOR BINARY AS #2
   s$ = SPACE$(BUFSZ)
   srcpos& = 1
   DO WHILE srcpos& <= fsz&
      r& = fsz& - srcpos& + 1
      IF r& > BUFSZ THEN r& = BUFSZ
      IF r& < BUFSZ THEN s$ = SPACE$(r&)
      GET #1, srcpos&, s$
      PUT #2, srcpos&, s$
      srcpos& = srcpos& + r&
   LOOP
   CLOSE #2
END IF
SEEK #1, 1
s$ = ""

core$ = CHR$(&HB9) + CHR$(&HA) + CHR$(0) + CHR$(&H2B) + CHR$(&HD2) + CHR$(&HF7) + CHR$(&HF1)
sigA$ = CHR$(&HB) + CHR$(&HC0)
sigB$ = CHR$(&HD4) + CHR$(&HA)
jz$ = CHR$(&H74)
tail2$ = CHR$(&H4) + CHR$(&H30)

IF fsz& <> 171312 THEN
   CLOSE #1
   PRINT
   PRINT "Размер файла "; fsz&; " байт. Это не тот WINFILE.EXE."
   PRINT "Ожидается 171312 байт."
   PRINT "Ошибка: Qtie"
   END
END IF

s$ = SPACE$(13)
GET #1, &HC0E9& + 1, s$

IF MID$(s$, 1, 7) = core$ AND MID$(s$, 8, 2) = sigA$ AND MID$(s$, 10, 1) = jz$ AND MID$(s$, 12, 2) = tail2$ THEN
   patch$ = CHR$(&HD4) + CHR$(&HA)
   PUT #1, &HC0F0& + 1, patch$
   CLOSE
   PRINT
   PRINT "Исправление WINFILE.EXE успешно."
ELSEIF MID$(s$, 1, 7) = core$ AND MID$(s$, 8, 2) = sigB$ AND MID$(s$, 10, 1) = jz$ AND MID$(s$, 12, 2) = tail2$ THEN
   CLOSE
   PRINT
   PRINT "WINFILE.EXE не нуждается в исправлении."
ELSE
   CLOSE
   PRINT
   PRINT "Это не WINFILE.EXE или не локализация RU."
   PRINT "Ошибка: Yunyun"
END IF

END

trap:
   errflag = ERR
   RESUME NEXT
