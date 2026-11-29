' corel_pagina2_tiff.vbs
' Cria uma pagina nova no documento CorelDRAW aberto, copia para la tudo da pagina 1
' e troca cada bitmap pelo TIFF melhorado correspondente (mesmo tamanho, posicao,
' rotacao e ordem). A pagina 1 nao e alterada.
'
' Uso: cscript //nologo corel_pagina2_tiff.vbs "<ficheiro.cdr>" "<pasta TIFF>" "<mapa.txt>" [guardar]
'   mapa.txt: uma linha por regra:  <largura>x<altura>;<texto no nome do objeto ou *>;<ficheiro TIFF>
'   (a primeira regra que servir e usada; linhas com # sao comentarios)
Option Explicit
Dim cdrFile, tifDir, mapFile, doSave, app, doc, d, p1, p2, L1, L2, sr, s, i, rules, fso
cdrFile = WScript.Arguments(0) : tifDir = WScript.Arguments(1) : mapFile = WScript.Arguments(2)
doSave = (WScript.Arguments.Count > 3)
Set fso = CreateObject("Scripting.FileSystemObject")
Set app = CreateObject("CorelDRAW.Application")
For Each d In app.Documents
  If LCase(d.FullFileName) = LCase(cdrFile) Then Set doc = d
Next
If IsEmpty(doc) Then Set doc = app.OpenDocument(cdrFile)
doc.Activate
doc.Unit = 3 ' mm

' --- regras de correspondencia
rules = Array()
Dim ts, ln
Set ts = fso.OpenTextFile(mapFile, 1, False, -2)
Do Until ts.AtEndOfStream
  ln = ts.ReadLine
  If Left(ln, 3) = Chr(239) & Chr(187) & Chr(191) Then ln = Mid(ln, 4)   ' BOM UTF-8
  ln = Trim(Replace(ln, ChrW(&HFEFF), ""))
  If Len(ln) > 0 And Left(ln,1) <> "#" Then
    ReDim Preserve rules(UBound(rules)+1) : rules(UBound(rules)) = Split(ln, ";")
  End If
Loop
ts.Close

Dim usado()
Function FindTif(px, nm)
  Dim r, k, a, wh, bw, bh, ar, best, bestD, dd
  FindTif = ""
  If UBound(rules) < 0 Then Exit Function
  ReDim Preserve usado(UBound(rules))
  ' 1) mesmo tamanho em pixeis
  For k = 0 To UBound(rules)
    a = rules(k)
    If a(0) = px Then   ' mesmo tamanho: serve para todas as copias (ex. sangrias do EasyPrint)
      If a(1) = "*" Or (a(1) = "<vazio>" And nm = "") Or (a(1) <> "<vazio>" And InStr(1, nm, a(1), 1) > 0) Then
        FindTif = a(2) : usado(k) = True : Exit Function
      End If
    End If
  Next
  ' 2) o Corel guarda a imagem com outro tamanho (recortada/reamostrada): a mesma proporcao (ate 3%)
  wh = Split(px, "x") : bw = CDbl(wh(0)) : bh = CDbl(wh(1))
  If bw <= 0 Or bh <= 0 Then Exit Function
  ar = bw / bh : best = -1 : bestD = 0.03
  For k = 0 To UBound(rules)
    a = rules(k)
    If Not usado(k) Then
      wh = Split(a(0), "x")
      If UBound(wh) = 1 Then
        If CDbl(wh(1)) > 0 Then
          dd = Abs((CDbl(wh(0)) / CDbl(wh(1))) / ar - 1)
          If dd <= bestD Then bestD = dd : best = k
        End If
      End If
    End If
  Next
  If best >= 0 Then FindTif = rules(best)(2) : usado(best) = True : WScript.Echo "  (por proporcao) " & px & " -> " & rules(best)(0)
End Function

' pedaco recortado (ex.: sangrias "BleedEasy" do EasyPrint): a forma nao tem a proporcao do bitmap -> nao se troca
Function Recortada(sh)
  Dim bw, bh, sw, sh2
  Recortada = False
  If InStr(1, sh.Name, "BleedEasy", 1) > 0 Then Recortada = True : Exit Function
  bw = sh.Bitmap.SizeWidth : bh = sh.Bitmap.SizeHeight
  sw = sh.SizeWidth : sh2 = sh.SizeHeight
  If Abs((sh.RotationAngle Mod 180) - 90) < 1 Then sw = sh.SizeHeight : sh2 = sh.SizeWidth
  If bw > 0 And bh > 0 And sw > 0 And sh2 > 0 Then
    If Abs((sw / sh2) / (bw / bh) - 1) > 0.03 Then Recortada = True
  End If
End Function

' --- pagina 2 = copia da pagina 1 (se ja existir uma pagina "TIFF melhorados (EASY SCAN)", e apagada e refeita)
Set p1 = doc.Pages(1)
For i = doc.Pages.Count To 2 Step -1
  If doc.Pages(i).Name = "TIFF melhorados (EASY SCAN)" Then doc.Pages(i).Delete
Next
Set p2 = doc.AddPages(1)
p2.SetSize p1.SizeWidth, p1.SizeHeight
p2.Name = "TIFF melhorados (EASY SCAN)"
p2.Activate
' tudo numa camada da propria pagina 2 (procurar a camada pelo nome devolvia a da pagina 1 e as trocas
' acabavam por ser feitas na pagina 1)
Set L2 = p2.ActiveLayer
For Each L1 In p1.Layers
  If Not L1.IsSpecialLayer And L1.Shapes.Count > 0 Then
    Set sr = L1.Shapes.All.Duplicate(0, 0)
    sr.MoveToLayer L2
  End If
Next
For Each s In p1.Shapes
  If Left(s.Name, 7) = "YouCam " Then WScript.Echo "AVISO: a pagina 1 ja tem imagens trocadas (" & s.Name & ")"
Next
If L2.Shapes.Count = 0 Then WScript.Echo "ERRO: a copia para a pagina 2 falhou" : WScript.Quit 3
WScript.Echo "Pagina 2 criada com a copia da pagina 1."

' --- trocar bitmaps na pagina 2
Dim list(), n, f, px, r0, cx, cy, w, h, ns, okN, skipN, nw, nh, kk
n = 0
For Each s In L2.Shapes
  If s.Type = 5 Then
    ReDim Preserve list(n) : Set list(n) = s : n = n + 1
  End If
Next
okN = 0 : skipN = 0
For i = 0 To n - 1
  Set s = list(i)
  px = s.Bitmap.SizeWidth & "x" & s.Bitmap.SizeHeight
  f = ""
  If Not Recortada(s) Then f = FindTif(px, s.Name)
  If Recortada(s) Then
    WScript.Echo "  (mantido) " & px & " '" & s.Name & "' - pedaco recortado/sangria"
    skipN = skipN + 1
  ElseIf f = "" Then
    WScript.Echo "  (mantido) " & px & " '" & s.Name & "' - sem TIFF no mapa"
    skipN = skipN + 1
  ElseIf Not fso.FileExists(tifDir & "\" & f) Then
    WScript.Echo "  (mantido) " & px & " '" & s.Name & "' - nao existe " & f
    skipN = skipN + 1
  Else
    r0 = s.RotationAngle
    cx = s.CenterX : cy = s.CenterY
    If r0 <> 0 Then s.RotateEx -r0, cx, cy
    w = s.SizeWidth : h = s.SizeHeight
    p2.Activate : L2.Activate
    L2.Import tifDir & "\" & f, 0, app.CreateStructImportOptions
    Set ns = app.ActiveShape
    If ns.Type <> 5 Then WScript.Echo "ERRO: importacao falhou em " & f : WScript.Quit 2
    ' mantem a proporcao do TIFF (nunca esticar): cabe dentro do tamanho da imagem original, centrado
    nw = ns.SizeWidth : nh = ns.SizeHeight
    If nw > 0 And nh > 0 Then
      kk = w / nw : If h / nh < kk Then kk = h / nh
      ns.SetSize nw * kk, nh * kk
    Else
      ns.SetSize w, h
    End If
    ns.SetPositionEx 9, cx, cy
    If r0 <> 0 Then ns.RotateEx r0, cx, cy
    ns.OrderFrontOf s
    ns.Name = "YouCam " & f
    WScript.Echo "  trocado  " & px & " '" & s.Name & "' -> " & f
    s.Delete
    okN = okN + 1
  End If
Next
doc.ClearSelection
p2.Activate
app.ActiveWindow.ActiveView.ToFitAllObjects
WScript.Echo "Trocados: " & okN & "   mantidos: " & skipN
If doSave Then doc.Save : WScript.Echo "Documento guardado."
