# EasyScan.ps1  -  tira os bitmaps de um ficheiro CorelDRAW / Illustrator / PDF, melhora-os (Upscayl ou YouCam)
# e grava TIFF com transparencia, com um nome dado pelo Claude a partir do que a imagem mostra.
# Abrir com EasyScan.bat (duplo clique) ou arrastar ficheiros .cdr para cima do .bat.
param([Parameter(ValueFromRemainingArguments = $true)][string[]]$Ficheiros)
# aberto pelo botao EasyScan de dentro do CorelDRAW / Illustrator: sem pasta no Ambiente de Trabalho,
# os TIFF vao para uma pasta interna e entram logo na pagina 2
$script:ModoCorel = (@($Ficheiros | Where-Object { $_ -eq '/corel' }).Count -gt 0)
$Ficheiros = @($Ficheiros | Where-Object { $_ -and $_ -ne '/corel' })

$ErrorActionPreference = 'Stop'
trap {
  $m = ($_ | Out-String) + ' (linha ' + $_.InvocationInfo.ScriptLineNumber + ')'
  try { $d = Join-Path $env:APPDATA 'EasyScan'; New-Item -ItemType Directory -Force $d | Out-Null
        Add-Content -LiteralPath (Join-Path $d 'EasyScan.log') -Value ((Get-Date -Format 'HH:mm:ss') + '  ERRO AO ARRANCAR: ' + $m) } catch { }
  try { Add-Type -AssemblyName System.Windows.Forms; [void][System.Windows.Forms.MessageBox]::Show($m, 'EasyScan - erro') } catch { }
  exit 1
}
# esconder a consola do PowerShell, se ficou visivel
try {
  Add-Type -Name Win -Namespace EasyScanNative -MemberDefinition '[DllImport("kernel32.dll")] public static extern IntPtr GetConsoleWindow(); [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int n);'
  $hw = [EasyScanNative.Win]::GetConsoleWindow(); if ($hw -ne [IntPtr]::Zero) { [void][EasyScanNative.Win]::ShowWindow($hw, 0) }
} catch { }
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem

# Repor a transparencia da imagem original na imagem melhorada (algumas placas graficas devolvem o fundo a preto)
Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @'
using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
public static class EsAlpha {
  // devolve 1 se repos o alfa, 0 se a original nao tem transparencia
  public static int Repor(string original, string melhorada) {
    using (var o = new Bitmap(original)) {
      if (!Image.IsAlphaPixelFormat(o.PixelFormat)) return 0;
      byte[] mel; int w, h, stride;
      using (var m0 = new Bitmap(melhorada)) {
        w = m0.Width; h = m0.Height;
        // alfa da original esticado ao tamanho da melhorada
        using (var a = new Bitmap(w, h, PixelFormat.Format32bppArgb)) {
          using (var g = Graphics.FromImage(a)) {
            g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
            g.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality;
            g.CompositingMode = System.Drawing.Drawing2D.CompositingMode.SourceCopy;
            g.DrawImage(o, new Rectangle(0, 0, w, h));
          }
          var ra = a.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
          stride = ra.Stride; byte[] al = new byte[stride * h]; Marshal.Copy(ra.Scan0, al, 0, al.Length); a.UnlockBits(ra);
          using (var m = new Bitmap(w, h, PixelFormat.Format32bppArgb)) {
            using (var g = Graphics.FromImage(m)) { g.CompositingMode = System.Drawing.Drawing2D.CompositingMode.SourceCopy; g.DrawImage(m0, new Rectangle(0, 0, w, h)); }
            var rm = m.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadWrite, PixelFormat.Format32bppArgb);
            mel = new byte[rm.Stride * h]; Marshal.Copy(rm.Scan0, mel, 0, mel.Length);
            bool mudou = false;
            for (int i = 3; i < mel.Length; i += 4) {
              byte na = al[i];
              if (mel[i] != na) { mudou = true; if (na < mel[i] || mel[i] == 255) mel[i] = na; }
            }
            if (!mudou) { m.UnlockBits(rm); return 0; }
            Marshal.Copy(mel, 0, rm.Scan0, mel.Length); m.UnlockBits(rm);
            m0.Dispose();
            m.Save(melhorada, ImageFormat.Png);
          }
        }
      }
      return 1;
    }
  }
}
'@
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
[System.Windows.Forms.Application]::EnableVisualStyles()
try { [System.Windows.Forms.Application]::SetCompatibleTextRenderingDefault($false) } catch { }

$Aqui      = Split-Path -Parent $MyInvocation.MyCommand.Path
$Extrator  = Join-Path $Aqui 'extract_bitmaps_cdr.ps1'
$CorelVbs  = Join-Path $Aqui 'corel_pagina2_tiff.vbs'
$UpsBin    = Join-Path $Aqui 'upscayl\upscayl-bin.exe'
$UpsModels = Join-Path $Aqui 'upscayl\models'
$CfgDir    = Join-Path $env:APPDATA 'EasyScan'
$CfgFile   = Join-Path $CfgDir 'config.json'
$LogFile   = Join-Path $CfgDir 'EasyScan.log'
$YceUrl    = 'https://yce.perfectcorp.com/pt/photo-enhance/result-photo'
$CdpPort   = 9333
$EsVersao  = '5.9'   # numero da versao (para a atualizacao automatica)
$EsProxy   = 'https://www.graphicproducerprinter.pt/api'   # servidor: nomes por IA e Telegram sem chaves no PC do cliente
# TLS 1.2/1.3 - necessario para ligar ao GitHub (atualizacoes) e a Anthropic (nomes por IA) nalguns Windows
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch { }
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor 12288 } catch { }
$Max4K     = 4096
New-Item -ItemType Directory -Force $CfgDir | Out-Null

# ------------------------------------------------------------------ C#: aspeto EasyPrint, TIFF e Chrome
Add-Type -ReferencedAssemblies System.Drawing, System.Windows.Forms -TypeDefinition @'
using System; using System.IO; using System.Text; using System.Threading;
using System.Drawing; using System.Drawing.Drawing2D; using System.Drawing.Imaging; using System.Drawing.Text;
using System.Windows.Forms; using System.Net.WebSockets; using System.Runtime.InteropServices;

public static class ES {
  public static readonly Color Amarelo = Color.FromArgb(255, 199, 0);
  public static readonly Color Painel  = Color.FromArgb(245, 245, 245);
  public static readonly Color Cinza   = Color.FromArgb(160, 160, 160);
  public static readonly Color Claro   = Color.FromArgb(220, 220, 220);   // botoes cinzento claro (tons EasyPrint)
  // carrega sem bloquear o ficheiro (para se poder apagar logo a seguir)
  public static Bitmap Load(string p) {
    using (var ms = new MemoryStream(File.ReadAllBytes(p))) using (var src = Image.FromStream(ms)) {
      var b = new Bitmap(src.Width, src.Height, PixelFormat.Format32bppPArgb); b.SetResolution(96, 96);
      using (var g = Graphics.FromImage(b)) { g.CompositingMode = CompositingMode.SourceCopy; g.DrawImage(src, 0, 0, src.Width, src.Height); }
      return b;
    }
  }
  public static GraphicsPath Round(RectangleF r, float rad) {
    var p = new GraphicsPath(); float d = rad * 2;
    p.AddArc(r.X, r.Y, d, d, 180, 90); p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
    p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90); p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
    p.CloseFigure(); return p;
  }
}

// Janela sem moldura, cantos redondos, barra amarela com titulo e X (como o painel EasyPrint)
public class EasyForm : Form {
  public string Titulo = "EASYSCAN"; public const int Barra = 36;
  bool arrastar; Point off; Rectangle rX; Rectangle rMin; public bool PodeMin = false;
  public EasyForm() {
    FormBorderStyle = FormBorderStyle.None; DoubleBuffered = true; BackColor = ES.Painel;
    StartPosition = FormStartPosition.CenterScreen; Font = new Font("Segoe UI", 9f);
  }
  protected override CreateParams CreateParams { get { var cp = base.CreateParams; cp.ClassStyle |= 0x20000; return cp; } } // sombra
  protected override void OnResize(EventArgs e) {
    base.OnResize(e);
    if (Width > 0 && Height > 0) using (var p = ES.Round(new RectangleF(0, 0, Width, Height), 12)) Region = new Region(p);
    rX = new Rectangle(Width - 38, 0, 38, Barra); rMin = new Rectangle(Width - 76, 0, 38, Barra); Invalidate();
  }
  protected override void OnPaint(PaintEventArgs e) {
    var g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias; g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
    using (var b = new SolidBrush(ES.Amarelo)) g.FillRectangle(b, 0, 0, Width, Barra);
    using (var f = new Font("Segoe UI", 11f, FontStyle.Bold))
    using (var sf = new StringFormat { Alignment = StringAlignment.Near, LineAlignment = StringAlignment.Center, Trimming = StringTrimming.EllipsisCharacter, FormatFlags = StringFormatFlags.NoWrap })
      g.DrawString(Titulo, f, Brushes.Black, new RectangleF(14, 0, (PodeMin ? Width - 90 : Width - 52), Barra), sf);
    using (var black = new SolidBrush(Color.Black)) using (var yel = new Pen(ES.Amarelo, 2.2f)) {
      int cyb = Barra / 2;
      int cx = rX.X + rX.Width / 2;                    // fechar: bola preta com X amarelo
      g.FillEllipse(black, cx - 11, cyb - 11, 22, 22);
      g.DrawLine(yel, cx - 5, cyb - 5, cx + 5, cyb + 5); g.DrawLine(yel, cx + 5, cyb - 5, cx - 5, cyb + 5);
      if (PodeMin) {                                   // minimizar: bola preta com traco amarelo
        int mx = rMin.X + rMin.Width / 2;
        g.FillEllipse(black, mx - 11, cyb - 11, 22, 22);
        g.DrawLine(yel, mx - 5, cyb, mx + 5, cyb);
      }
    }
    using (var pen = new Pen(Color.FromArgb(190, 190, 190))) using (var p = ES.Round(new RectangleF(0, 0, Width - 1, Height - 1), 12)) g.DrawPath(pen, p);
  }
  protected override void OnMouseDown(MouseEventArgs e) {
    if (e.Y < Barra) { if (rX.Contains(e.Location)) { Close(); return; } if (PodeMin && rMin.Contains(e.Location)) { WindowState = FormWindowState.Minimized; return; } arrastar = true; off = e.Location; }
    base.OnMouseDown(e);
  }
  protected override void OnMouseMove(MouseEventArgs e) {
    if (arrastar) Location = new Point(Location.X + e.X - off.X, Location.Y + e.Y - off.Y);
    Cursor = (e.Y < Barra && (rX.Contains(e.Location) || (PodeMin && rMin.Contains(e.Location)))) ? Cursors.Hand : Cursors.Default;
    base.OnMouseMove(e);
  }
  protected override void OnMouseUp(MouseEventArgs e) { arrastar = false; base.OnMouseUp(e); }
}

// Botao preto arredondado com sombra; texto amarelo (Destaque) ou cinzento
public class EasyButton : Control {
  public bool Destaque; bool sobre, carregado;
  public int Estilo;   // 0 = preto, 1 = cinzento claro (texto preto; escolhido = amarelo), 2 = amarelo (texto preto), 3 = cinzento escuro (texto amarelo), 4 = cinzento medio (texto preto)
  public void SetEstilo(int e) { Estilo = e; Invalidate(); }
  public EasyButton() {
    SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer |
             ControlStyles.SupportsTransparentBackColor | ControlStyles.ResizeRedraw, true);
    BackColor = Color.Transparent; Cursor = Cursors.Hand; Font = new Font("Segoe UI", 9.5f, FontStyle.Bold); Size = new Size(250, 36);
  }
  public void SetDestaque(bool d) { Destaque = d; Invalidate(); }
  protected override void OnMouseEnter(EventArgs e) { sobre = true; Invalidate(); base.OnMouseEnter(e); }
  protected override void OnMouseLeave(EventArgs e) { sobre = false; carregado = false; Invalidate(); base.OnMouseLeave(e); }
  protected override void OnMouseDown(MouseEventArgs e) { carregado = true; Invalidate(); base.OnMouseDown(e); }
  protected override void OnMouseUp(MouseEventArgs e) { carregado = false; Invalidate(); base.OnMouseUp(e); }
  protected override void OnEnabledChanged(EventArgs e) { Invalidate(); base.OnEnabledChanged(e); }
  protected override void OnTextChanged(EventArgs e) { Invalidate(); base.OnTextChanged(e); }
  protected override void OnPaint(PaintEventArgs e) {
    var g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias; g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
    float dy = carregado ? 1 : 0;
    var r = new RectangleF(1, 1 + dy, Width - 6, Height - 7);
    int sa = Estilo == 0 ? (carregado ? 40 : 85) : (carregado ? 25 : 50);
    using (var sb = new SolidBrush(Color.FromArgb(sa, 0, 0, 0)))
    using (var sp = ES.Round(new RectangleF(r.X + 2, r.Y + 3 - dy, r.Width, r.Height), 9)) g.FillPath(sb, sp);
    Color fill, tc;
    if (Estilo == 0) {
      fill = !Enabled ? Color.FromArgb(85, 85, 85) : (sobre ? Color.FromArgb(28, 28, 28) : Color.Black);
      tc = !Enabled ? Color.FromArgb(140, 140, 140) : (Destaque ? ES.Amarelo : ES.Cinza);
    } else if (Estilo == 3) {
      fill = !Enabled ? Color.FromArgb(140, 140, 140) : (sobre ? Color.FromArgb(70, 70, 70) : Color.FromArgb(88, 88, 88));
      tc = !Enabled ? Color.FromArgb(170, 170, 170) : ES.Amarelo;
    } else if (Estilo == 4) {
      fill = !Enabled ? Color.FromArgb(200, 200, 200) : (sobre ? Color.FromArgb(160, 160, 160) : Color.FromArgb(176, 176, 176));
      tc = !Enabled ? Color.FromArgb(150, 150, 150) : Color.Black;
    } else {
      bool am = Estilo == 2 || Destaque;
      if (!Enabled) { fill = am ? Color.FromArgb(235, 215, 150) : Color.FromArgb(234, 234, 234); tc = Color.FromArgb(150, 150, 150); }
      else if (am) { fill = sobre ? Color.FromArgb(240, 186, 0) : ES.Amarelo; tc = Color.Black; }
      else { fill = sobre ? Color.FromArgb(205, 205, 205) : ES.Claro; tc = Color.Black; }
    }
    using (var b = new SolidBrush(fill)) using (var p = ES.Round(r, 9)) g.FillPath(b, p);
    using (var tb = new SolidBrush(tc)) using (var sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
      g.DrawString(Text, Font, tb, r, sf);
  }
}

// Zona de arrastar e largar
public class EasyDrop : Control {
  public string L1 = "Arrasta para aqui CorelDRAW, Illustrator, PDF ou imagens"; public string L2 = "(.cdr  .ai  .pdf  .jpg  .png  .tif)  ou clica para escolher"; public bool Quente;
  public EasyDrop() {
    SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer |
             ControlStyles.SupportsTransparentBackColor | ControlStyles.ResizeRedraw, true);
    BackColor = Color.Transparent; AllowDrop = true; Cursor = Cursors.Hand;
  }
  public void Textos(string a, string b) { L1 = a; L2 = b; Invalidate(); }
  public void SetQuente(bool q) { Quente = q; Invalidate(); }
  protected override void OnPaint(PaintEventArgs e) {
    var g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias; g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
    var r = new RectangleF(1, 1, Width - 3, Height - 3);
    using (var b = new SolidBrush(Quente ? Color.FromArgb(255, 246, 204) : Color.FromArgb(246, 246, 246))) using (var p = ES.Round(r, 10)) g.FillPath(b, p);
    using (var pen = new Pen(Quente ? ES.Amarelo : Color.FromArgb(120, 120, 120), 2f) { DashStyle = DashStyle.Dash })
    using (var p = ES.Round(r, 10)) g.DrawPath(pen, p);
    using (var f1 = new Font("Segoe UI", 10f, FontStyle.Bold)) using (var f2 = new Font("Segoe UI", 8.5f))
    using (var sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center, Trimming = StringTrimming.EllipsisCharacter }) {
      g.DrawString(L1, f1, Brushes.Black, new RectangleF(8, 0, Width - 16, Height * 0.62f), sf);
      using (var gb = new SolidBrush(Color.FromArgb(110, 110, 110))) g.DrawString(L2, f2, gb, new RectangleF(8, Height * 0.48f, Width - 16, Height * 0.4f), sf);
    }
  }
}

// Barra de progresso cinzento claro com enchimento amarelo
// Aviso pequeno com o design EasyScan (cinzento claro, cantos redondos, sombra, logotipo)
public class EasyAviso : Form {
  public EasyAviso(string titulo, string sub) : this(titulo, sub, Color.FromArgb(240, 240, 240)) { }
  public EasyAviso(string titulo, string sub, Color fundo) {
    FormBorderStyle = FormBorderStyle.None; StartPosition = FormStartPosition.CenterScreen; ShowInTaskbar = false; TopMost = true;
    BackColor = fundo; DoubleBuffered = true;
    int m = 22;   // margem igual a toda a volta
    var ft = new Font("Segoe UI", 14, FontStyle.Bold); var fs = new Font("Segoe UI", 9.5f);
    Size st = TextRenderer.MeasureText(titulo ?? "", ft); Size ss = string.IsNullOrEmpty(sub) ? Size.Empty : TextRenderer.MeasureText(sub, fs);
    int cw = Math.Max(70, Math.Max(st.Width, ss.Width)); int W = cw + 2 * m;
    var lg = new EasyLogo(); lg.Location = new Point((W - 74) / 2 + 3, m); Controls.Add(lg);
    int y = m + 70 + 14;
    var t = new Label(); t.Text = titulo; t.Font = ft; t.AutoSize = false; t.TextAlign = ContentAlignment.MiddleCenter;
    t.Size = new Size(W, st.Height); t.Location = new Point(0, y); t.BackColor = Color.Transparent; Controls.Add(t); y += st.Height;
    Label v = null;
    if (!string.IsNullOrEmpty(sub)) {
      v = new Label(); v.Text = sub; v.Font = fs; v.ForeColor = Color.FromArgb(90, 90, 90); v.AutoSize = false; v.TextAlign = ContentAlignment.MiddleCenter;
      v.Size = new Size(W, ss.Height); v.Location = new Point(0, y); v.BackColor = Color.Transparent; Controls.Add(v); y += ss.Height;
    }
    ClientSize = new Size(W, y + m);
    var tm = new System.Windows.Forms.Timer(); tm.Interval = 2800; tm.Tick += delegate { tm.Stop(); Close(); }; tm.Start();
    Click += delegate { Close(); }; t.Click += delegate { Close(); }; lg.Click += delegate { Close(); }; if (v != null) v.Click += delegate { Close(); };
  }
  protected override CreateParams CreateParams { get { var cp = base.CreateParams; cp.ClassStyle |= 0x20000; return cp; } }   // sombra
  protected override void OnResize(EventArgs e) {
    base.OnResize(e);
    using (var p = ES.Round(new RectangleF(0, 0, Width, Height), 16)) Region = new Region(p);
  }
}

// Caixa de mensagem com o design EasyScan: branca, cantos redondos, sombra, logotipo em cima
public static class EasyBox {
  public static DialogResult Show(string text) { return Show(text, "EasyScan", MessageBoxButtons.OK, MessageBoxIcon.None); }
  public static DialogResult Show(string text, string caption) { return Show(text, caption, MessageBoxButtons.OK, MessageBoxIcon.None); }
  public static DialogResult Show(string text, string caption, MessageBoxButtons b) { return Show(text, caption, b, MessageBoxIcon.None); }
  public static DialogResult Show(string text, string caption, MessageBoxButtons b, MessageBoxIcon i) {
    using (var f = new EasyMsgForm(text, b)) { return f.ShowDialog(); }
  }
}
public class EasyMsgForm : Form {
  MessageBoxButtons bt;
  public EasyMsgForm(string text, MessageBoxButtons b) {
    // mesmo estilo do aviso 'Atualizado': cinzento claro, compacta, margem igual a toda a volta
    bt = b; FormBorderStyle = FormBorderStyle.None; StartPosition = FormStartPosition.CenterScreen; ShowInTaskbar = false; TopMost = true;
    BackColor = Color.FromArgb(240, 240, 240); DoubleBuffered = true; KeyPreview = true;
    int m = 22; var fnt = new Font("Segoe UI", 10.5f); text = text ?? "";
    bool dois = b != MessageBoxButtons.OK; int bw = 104, bh = 36, gap = 8;
    int botoes = dois ? 2 * bw + gap : bw;
    Size ts = TextRenderer.MeasureText(text, fnt, new Size(300, 2000), TextFormatFlags.WordBreak);
    int cw = Math.Max(Math.Max(74, botoes), ts.Width); int W = cw + 2 * m;
    var lg = new EasyLogo(); lg.Location = new Point((W - 74) / 2 + 3, m); Controls.Add(lg);
    int y = m + 70 + 14;
    var t = new Label(); t.Text = text; t.Font = fnt; t.AutoSize = false; t.TextAlign = ContentAlignment.MiddleCenter; t.BackColor = Color.Transparent;
    t.Size = new Size(cw, ts.Height + 4); t.Location = new Point(m, y); Controls.Add(t); y += ts.Height + 4 + 14;
    var bf = new Font("Segoe UI", 9.5f, FontStyle.Bold); int x0 = (W - botoes) / 2;
    if (!dois) {
      var o = new EasyButton(); o.SetEstilo(2); o.Text = "OK"; o.Font = bf; o.Size = new Size(bw, bh); o.Location = new Point(x0, y);
      o.Click += delegate { DialogResult = DialogResult.OK; }; Controls.Add(o);
    } else {
      bool yn = b != MessageBoxButtons.OKCancel;
      var s1 = new EasyButton(); s1.SetEstilo(2); s1.Text = yn ? "SIM" : "OK"; s1.Font = bf; s1.Size = new Size(bw, bh); s1.Location = new Point(x0, y);
      s1.Click += delegate { DialogResult = yn ? DialogResult.Yes : DialogResult.OK; };
      var n1 = new EasyButton(); n1.SetEstilo(4); n1.Text = yn ? "N\u00C3O" : "CANCELAR"; n1.Font = bf; n1.Size = new Size(bw, bh); n1.Location = new Point(x0 + bw + gap, y);
      n1.Click += delegate { DialogResult = yn ? DialogResult.No : DialogResult.Cancel; };
      Controls.Add(s1); Controls.Add(n1);
    }
    ClientSize = new Size(W, y + bh + m);
  }
  protected override void OnKeyDown(KeyEventArgs e) {
    base.OnKeyDown(e);
    bool yn = bt == MessageBoxButtons.YesNo || bt == MessageBoxButtons.YesNoCancel;
    if (e.KeyCode == Keys.Escape) DialogResult = bt == MessageBoxButtons.OK ? DialogResult.OK : (yn ? DialogResult.No : DialogResult.Cancel);
    else if (e.KeyCode == Keys.Enter) DialogResult = yn ? DialogResult.Yes : DialogResult.OK;
  }
  protected override CreateParams CreateParams { get { var cp = base.CreateParams; cp.ClassStyle |= 0x20000; return cp; } }   // sombra
  protected override void OnResize(EventArgs e) {
    base.OnResize(e);
    using (var p = ES.Round(new RectangleF(0, 0, Width, Height), 16)) Region = new Region(p);
  }
}

// Cartao branco com cantos redondos e sombra suave (o painel inclui a margem da sombra)
public class EasyCartao : Panel {
  public int Sombra = 12;
  public EasyCartao() {
    SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer |
             ControlStyles.SupportsTransparentBackColor | ControlStyles.ResizeRedraw, true);
    BackColor = Color.Transparent;
  }
  protected override void OnPaint(PaintEventArgs e) {
    var g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias; int s = Sombra;
    for (int k = s; k >= 1; k--) {
      int a = (int)(34.0 * (s - k + 1) / s / 2.2);
      using (var b = new SolidBrush(Color.FromArgb(a, 0, 0, 0)))
      using (var p = ES.Round(new RectangleF(s - k + 1, s - k + 4, Width - 2 * s + 2 * k - 2, Height - 2 * s + 2 * k - 6), 14 + k)) g.FillPath(b, p);
    }
    using (var p2 = ES.Round(new RectangleF(s, s, Width - 2 * s - 1, Height - 2 * s - 1), 14)) g.FillPath(Brushes.White, p2);
  }
}

public class EasyCaixa : Panel {
  public EasyCaixa() { BackColor = Color.White; DoubleBuffered = true; }
  protected override void OnResize(EventArgs e) {
    base.OnResize(e);
    using (var p = ES.Round(new RectangleF(0, 0, Width, Height), 14)) Region = new Region(p);
  }
}

public class EasyProgress : Control {
  int v; System.Windows.Forms.Timer tmr; int fase; bool pulsar, ativo; int anim;
  public int Value { get { return v; } set { v = Math.Max(0, Math.Min(100, value)); if (v > 0) pulsar = false; Invalidate(); } }
  public EasyProgress() {
    SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer |
             ControlStyles.SupportsTransparentBackColor | ControlStyles.ResizeRedraw, true);
    BackColor = Color.Transparent; Height = 12;
  }
  public void Iniciar() {
    pulsar = true; ativo = true; fase = 0; anim = 0;
    if (tmr == null) { tmr = new System.Windows.Forms.Timer(); tmr.Interval = 40; tmr.Tick += delegate { anim = (anim + 2) % 1000000; if (pulsar && fase < 960) { fase += Math.Max(1, (960 - fase) / 120); } Invalidate(); }; }
    tmr.Start();
  }
  public void Parar() { pulsar = false; ativo = false; if (tmr != null) tmr.Stop(); Invalidate(); }
  protected override void OnPaint(PaintEventArgs e) {
    var g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias;
    var r = new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f); float rad = (Height - 1.5f) / 2;
    using (var fb = new SolidBrush(Color.FromArgb(217, 217, 217))) using (var p = ES.Round(r, rad)) g.FillPath(fb, p);
    float nivel = pulsar ? fase / 10f : v;
    if (nivel > 0) {
      float w = Math.Max(Height, (Width - 5) * nivel / 100f);
      var rr = new RectangleF(2.5f, 2.5f, w, Height - 5.5f);
      using (var b = new SolidBrush(ES.Amarelo)) using (var p = ES.Round(rr, (Height - 5.5f) / 2)) {
        g.FillPath(b, p);
        if (ativo) {   // riscas a andar por dentro do nivel: mostra que esta a trabalhar
          var st = g.Save(); g.SetClip(p);
          using (var sb = new SolidBrush(Color.FromArgb(90, 255, 255, 255))) {
            float passo = 16f, off = anim % passo;
            for (float x = -Height - passo + off; x < w + Height; x += passo) {
              var pts = new PointF[] { new PointF(x, Height), new PointF(x + 7, Height), new PointF(x + 7 + Height, 0), new PointF(x + Height, 0) };
              g.FillPolygon(sb, pts);
            }
          }
          g.Restore(st);
        }
      }
    }
  }
}

// Logotipo EasyScan: quadrado preto, EASY amarelo e "Scan" amarelo fino por baixo, alinhado a direita com o Y
public class EasyLogo : Control {
  public string Sub = "Scan";
  public EasyLogo() {
    SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer |
             ControlStyles.SupportsTransparentBackColor | ControlStyles.ResizeRedraw, true);
    BackColor = Color.Transparent; Size = new Size(74, 70);
  }
  protected override void OnPaint(PaintEventArgs e) { Desenhar(e.Graphics, new RectangleF(1, 1, Width - 7, Height - 7), Sub, true); }

  // Desenha o logotipo (quadrado amarelo, EASY e "Scan" por baixo) - usado na janela e no icone.
  // Se sub for vazio, desenha so "EASY" grande e centrado (para icones pequenos, fica nitido).
  public static void Desenhar(Graphics g, RectangleF r, string sub, bool sombraCaixa) { Desenhar(g, r, sub, sombraCaixa, true); }
  public static void Desenhar(Graphics g, RectangleF r, string sub, bool sombraCaixa, bool sombraTexto) {
    g.SmoothingMode = SmoothingMode.AntiAlias; g.TextRenderingHint = TextRenderingHint.AntiAlias;
    sombraTexto = false;   // fundo preto: a sombra preta do texto nao se ve
    float rad = Math.Max(2f, r.Width * 0.12f);
    if (sombraCaixa)
      using (var sb = new SolidBrush(Color.FromArgb(70, 0, 0, 0))) using (var sp = ES.Round(new RectangleF(r.X + 3, r.Y + 4, r.Width, r.Height), rad)) g.FillPath(sb, sp);
    using (var b = new SolidBrush(Color.Black)) using (var p = ES.Round(r, rad)) g.FillPath(b, p);
    var sf = StringFormat.GenericTypographic;
    bool so2 = !string.IsNullOrEmpty(sub);
    using (var fe = new FontFamily("Arial Black")) using (var fs = new FontFamily("Segoe UI"))
    using (var pe = new GraphicsPath()) using (var ps = new GraphicsPath()) {
      pe.AddString("EASY", fe, (int)FontStyle.Regular, 100f, PointF.Empty, sf);
      var b0 = pe.GetBounds(); float k = (r.Width * (so2 ? 0.80f : 0.88f)) / b0.Width;
      pe.Reset(); pe.AddString("EASY", fe, (int)FontStyle.Regular, 100f * k, PointF.Empty, sf);
      var be = pe.GetBounds();
      if (!so2) {
        // so "EASY", centrado no quadrado
        float topE = r.Y + (r.Height - be.Height) / 2f, exE = r.X + (r.Width - be.Width) / 2f;
        using (var m = new Matrix()) { m.Translate(exE - be.X, topE - be.Y); pe.Transform(m); }
        if (sombraTexto) { float sh2 = Math.Max(0.6f, r.Width * 0.03f);
          using (var sh = new SolidBrush(Color.FromArgb(110, 0, 0, 0))) using (var m = new Matrix()) {
            m.Translate(sh2, sh2); using (var c = (GraphicsPath)pe.Clone()) { c.Transform(m); g.FillPath(sh, c); } } }
        using (var yb = new SolidBrush(ES.Amarelo)) g.FillPath(yb, pe); return;
      }
      ps.AddString(sub, fs, (int)FontStyle.Regular, be.Height * 1.35f, PointF.Empty, sf);
      var bs = ps.GetBounds();
      float gap = be.Height * 0.22f, total = be.Height + gap + bs.Height;
      float top = r.Y + (r.Height - total) / 2f, ex = r.X + (r.Width - be.Width) / 2f;
      using (var m = new Matrix()) { m.Translate(ex - be.X, top - be.Y); pe.Transform(m); }
      using (var m = new Matrix()) { m.Translate(ex + be.Width - bs.Width - bs.X, top + be.Height + gap - bs.Y); ps.Transform(m); }
      if (sombraTexto) { float so = Math.Max(0.6f, r.Width * 0.022f);
        using (var sh = new SolidBrush(Color.FromArgb(110, 0, 0, 0))) using (var m = new Matrix()) {
          m.Translate(so, so); using (var c = (GraphicsPath)pe.Clone()) { c.Transform(m); g.FillPath(sh, c); } } }
      using (var yb = new SolidBrush(ES.Amarelo)) { g.FillPath(yb, pe); g.FillPath(yb, ps); }
    }
  }

  // Grava um .ico (256, 64, 48, 32, 24, 16 px, em PNG) com o logotipo
  public static void GravarIcone(string path, string sub) {
    int[] tam = { 256, 64, 48, 32, 24, 16 };
    var pngs = new byte[tam.Length][];
    for (int i = 0; i < tam.Length; i++) {
      int s = tam[i];
      using (var bmp = new Bitmap(s, s, PixelFormat.Format32bppArgb)) {
        using (var g = Graphics.FromImage(bmp)) {
          g.Clear(Color.Transparent);
          float mg = s * 0.05f, extra = s * 0.04f;   // logotipo completo (EASY + Scan) em todos os tamanhos, sem sombra no texto
          Desenhar(g, new RectangleF(mg, mg, s - 2 * mg - extra, s - 2 * mg - extra), sub, true, false);
        }
        using (var ms = new MemoryStream()) { bmp.Save(ms, ImageFormat.Png); pngs[i] = ms.ToArray(); }
      }
    }
    using (var fs = new FileStream(path, FileMode.Create)) using (var w = new BinaryWriter(fs)) {
      w.Write((ushort)0); w.Write((ushort)1); w.Write((ushort)tam.Length);
      int off = 6 + 16 * tam.Length;
      for (int i = 0; i < tam.Length; i++) {
        w.Write((byte)(tam[i] >= 256 ? 0 : tam[i])); w.Write((byte)(tam[i] >= 256 ? 0 : tam[i]));
        w.Write((byte)0); w.Write((byte)0); w.Write((ushort)1); w.Write((ushort)32);
        w.Write((uint)pngs[i].Length); w.Write((uint)off); off += pngs[i].Length;
      }
      foreach (var p in pngs) w.Write(p);
    }
  }
}

// Comparador ANTES / DEPOIS com barra deslizante (como no YouCam), zoom e mover
public class BeforeAfter : Control {
  Bitmap L, R, Lfit, Rfit; string ln = "ANTES", rn = "DEPOIS";
  int fw = 1, fh = 1; float div = 0.5f, zoom = 0, cx, cy; int modo = 0; Point last;
  TextureBrush xadrez;
  public BeforeAfter() {
    SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer |
             ControlStyles.ResizeRedraw | ControlStyles.Selectable, true);
    BackColor = Color.FromArgb(58, 58, 58);
    var cb = new Bitmap(16, 16);
    using (var g = Graphics.FromImage(cb)) { g.Clear(Color.FromArgb(200, 200, 200));
      using (var b = new SolidBrush(Color.FromArgb(235, 235, 235))) { g.FillRectangle(b, 0, 0, 8, 8); g.FillRectangle(b, 8, 8, 8, 8); } }
    xadrez = new TextureBrush(cb);
  }
  void Livrar() { if (Lfit != null) { Lfit.Dispose(); Lfit = null; } if (Rfit != null) { Rfit.Dispose(); Rfit = null; } }
  public void SetFrame(int w, int h) { fw = Math.Max(1, w); fh = Math.Max(1, h); zoom = 0; cx = fw / 2f; cy = fh / 2f; Livrar(); Invalidate(); }
  public void SetLeft(Bitmap b, string n) { if (Lfit != null) { Lfit.Dispose(); Lfit = null; } L = b; ln = n; Invalidate(); }
  public void SetRight(Bitmap b, string n) { if (Rfit != null) { Rfit.Dispose(); Rfit = null; } R = b; rn = n; Invalidate(); }
  public void Clear() { Livrar(); L = null; R = null; }
  public void ZoomFit() { zoom = 0; Invalidate(); }
  float Fit() { return Math.Max(0.0001f, Math.Min((Width - 20f) / fw, (Height - 20f) / fh)); }
  float Z() { return zoom <= 0 ? Fit() : zoom; }
  void Centrar() {
    if (zoom <= 0) { cx = fw / 2f; cy = fh / 2f; return; }
    float hw = Width / 2f / zoom, hh = Height / 2f / zoom;
    cx = (fw * zoom <= Width) ? fw / 2f : Math.Max(hw, Math.Min(fw - hw, cx));
    cy = (fh * zoom <= Height) ? fh / 2f : Math.Max(hh, Math.Min(fh - hh, cy));
  }
  static Bitmap Reduzir(Bitmap src, int w, int h) {
    var b = new Bitmap(Math.Max(1, w), Math.Max(1, h), PixelFormat.Format32bppPArgb);
    using (var g = Graphics.FromImage(b)) {
      g.InterpolationMode = InterpolationMode.HighQualityBicubic; g.PixelOffsetMode = PixelOffsetMode.HighQuality;
      g.CompositingMode = CompositingMode.SourceCopy;
      using (var wa = new ImageAttributes()) { wa.SetWrapMode(WrapMode.TileFlipXY);
        g.DrawImage(src, new Rectangle(0, 0, b.Width, b.Height), 0, 0, src.Width, src.Height, GraphicsUnit.Pixel, wa); }
    }
    return b;
  }
  void Lado(Graphics g, Bitmap img, ref Bitmap fit, RectangleF fs, float z) {
    if (img == null) return;
    if (zoom <= 0) {
      int w = (int)Math.Round(fs.Width), h = (int)Math.Round(fs.Height);
      if (fit == null || fit.Width != w || fit.Height != h) { if (fit != null) fit.Dispose(); fit = Reduzir(img, w, h); }
      g.DrawImageUnscaled(fit, (int)Math.Round(fs.X), (int)Math.Round(fs.Y)); return;
    }
    var vis = RectangleF.Intersect(fs, new RectangleF(0, 0, Width, Height));
    if (vis.Width <= 0 || vis.Height <= 0) return;
    float sx = img.Width / (float)fw, sy = img.Height / (float)fh;
    float fx0 = (vis.X - fs.X) / z, fy0 = (vis.Y - fs.Y) / z, fx1 = fx0 + vis.Width / z, fy1 = fy0 + vis.Height / z;
    int x0 = Math.Max(0, (int)Math.Floor(fx0 * sx)), y0 = Math.Max(0, (int)Math.Floor(fy0 * sy));
    int x1 = Math.Min(img.Width, (int)Math.Ceiling(fx1 * sx)), y1 = Math.Min(img.Height, (int)Math.Ceiling(fy1 * sy));
    if (x1 <= x0 || y1 <= y0) return;
    var dest = new RectangleF(fs.X + x0 / sx * z, fs.Y + y0 / sy * z, (x1 - x0) / sx * z, (y1 - y0) / sy * z);
    g.InterpolationMode = zoom >= 4 ? InterpolationMode.NearestNeighbor : InterpolationMode.HighQualityBicubic;
    g.PixelOffsetMode = PixelOffsetMode.Half;
    using (var wa = new ImageAttributes()) { wa.SetWrapMode(WrapMode.TileFlipXY);
      g.DrawImage(img, Rectangle.Round(dest), x0, y0, x1 - x0, y1 - y0, GraphicsUnit.Pixel, wa); }
  }
  void Etiqueta(Graphics g, string t, float x, bool esquerda) {
    using (var f = new Font("Segoe UI", 9f, FontStyle.Bold)) {
      var sz = g.MeasureString(t, f); float w = sz.Width + 16, h = 26;
      var r = new RectangleF(esquerda ? x - 6 - w : x + 6, 10, w, h);
      using (var b = new SolidBrush(Color.FromArgb(200, 70, 70, 70))) using (var p = ES.Round(r, 4)) g.FillPath(b, p);
      using (var sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center }) g.DrawString(t, f, Brushes.White, r, sf);
    }
  }
  protected override void OnPaint(PaintEventArgs e) {
    var g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias; g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
    Centrar(); float z = Z();
    var fs = new RectangleF(Width / 2f - cx * z, Height / 2f - cy * z, fw * z, fh * z);
    var area = RectangleF.Intersect(fs, new RectangleF(0, 0, Width, Height));
    g.FillRectangle(xadrez, area);
    int dx = (int)(div * Width);
    var st = g.Save();
    g.SetClip(new Rectangle(0, 0, dx, Height)); Lado(g, L, ref Lfit, fs, z);
    g.SetClip(new Rectangle(dx, 0, Width - dx, Height)); Lado(g, R, ref Rfit, fs, z);
    g.Restore(st);
    g.SmoothingMode = SmoothingMode.AntiAlias;
    using (var pen = new Pen(Color.White, 2f)) g.DrawLine(pen, dx, 0, dx, Height);
    float hy = Height - 46;
    using (var sh = new SolidBrush(Color.FromArgb(80, 0, 0, 0))) g.FillEllipse(sh, dx - 17, hy - 15, 36, 36);
    g.FillEllipse(Brushes.White, dx - 18, hy - 18, 36, 36);
    using (var pen = new Pen(Color.FromArgb(60, 60, 60), 2f)) {
      g.DrawLines(pen, new PointF[] { new PointF(dx - 4, hy - 6), new PointF(dx - 10, hy), new PointF(dx - 4, hy + 6) });
      g.DrawLines(pen, new PointF[] { new PointF(dx + 4, hy - 6), new PointF(dx + 10, hy), new PointF(dx + 4, hy + 6) });
    }
    Etiqueta(g, ln, dx, true); Etiqueta(g, rn, dx, false);
    string zt = "Zoom " + Math.Round(z * 100) + "%" + (zoom <= 0 ? " (ajustado)" : "");
    using (var f = new Font("Segoe UI", 8.5f)) {
      var sz = g.MeasureString(zt, f); var r = new RectangleF(Width - sz.Width - 18, Height - 28, sz.Width + 10, 20);
      using (var b = new SolidBrush(Color.FromArgb(180, 0, 0, 0))) using (var p = ES.Round(r, 4)) g.FillPath(b, p);
      g.DrawString(zt, f, Brushes.White, r.X + 5, r.Y + 2);
    }
  }
  void Barra(int x) { div = Math.Max(0f, Math.Min(1f, x / (float)Math.Max(1, Width))); Invalidate(); }
  protected override void OnMouseEnter(EventArgs e) { Focus(); base.OnMouseEnter(e); }
  bool PertoBarra(int x, int y) { int dx = (int)(div * Width); return Math.Abs(x - dx) <= 16 || (Math.Abs(x - dx) <= 22 && Math.Abs(y - (Height - 46)) <= 22); }
  // Botao esquerdo: na barra (ou no circulo) mexe a barra; no resto da imagem arrasta a imagem (pan).
  // Sem zoom, clicar fora da barra muda a barra de sitio. Botao do meio / direito: arrastar sempre a imagem.
  protected override void OnMouseDown(MouseEventArgs e) {
    Focus(); last = e.Location;
    if (e.Button == MouseButtons.Left && (PertoBarra(e.X, e.Y) || zoom <= 0)) { modo = 1; Barra(e.X); Cursor = Cursors.SizeWE; }
    else if (zoom > 0) { modo = 2; Cursor = Cursors.SizeAll; }
    base.OnMouseDown(e);
  }
  protected override void OnMouseMove(MouseEventArgs e) {
    if (modo == 1) Barra(e.X);
    else if (modo == 2) { cx -= (e.X - last.X) / zoom; cy -= (e.Y - last.Y) / zoom; last = e.Location; Invalidate(); }
    else Cursor = PertoBarra(e.X, e.Y) ? Cursors.SizeWE : (zoom > 0 ? Cursors.Hand : Cursors.Default);
    base.OnMouseMove(e);
  }
  protected override void OnMouseUp(MouseEventArgs e) { modo = 0; Cursor = PertoBarra(e.X, e.Y) ? Cursors.SizeWE : (zoom > 0 ? Cursors.Hand : Cursors.Default); base.OnMouseUp(e); }
  // setas do teclado tambem mexem a imagem; + e - fazem zoom; 0 ajusta
  protected override bool IsInputKey(Keys k) { return k == Keys.Left || k == Keys.Right || k == Keys.Up || k == Keys.Down || base.IsInputKey(k); }
  protected override void OnKeyDown(KeyEventArgs e) {
    float passo = 80f / Z();
    if (e.KeyCode == Keys.Left && zoom > 0) { cx -= passo; Invalidate(); e.Handled = true; }
    else if (e.KeyCode == Keys.Right && zoom > 0) { cx += passo; Invalidate(); e.Handled = true; }
    else if (e.KeyCode == Keys.Up && zoom > 0) { cy -= passo; Invalidate(); e.Handled = true; }
    else if (e.KeyCode == Keys.Down && zoom > 0) { cy += passo; Invalidate(); e.Handled = true; }
    else if (e.KeyCode == Keys.Add || e.KeyCode == Keys.Oemplus) { ZoomEm(Z() * 1.25f, Width / 2, Height / 2); e.Handled = true; }
    else if (e.KeyCode == Keys.Subtract || e.KeyCode == Keys.OemMinus) { ZoomEm(Z() * 0.8f, Width / 2, Height / 2); e.Handled = true; }
    base.OnKeyDown(e);
  }
  void ZoomEm(float novo, int mx, int my) {
    Centrar(); float z0 = Z();
    float px = (mx - (Width / 2f - cx * z0)) / z0, py = (my - (Height / 2f - cy * z0)) / z0;
    if (novo <= Fit() * 1.001f) zoom = 0;
    else { zoom = Math.Min(novo, 16f); cx = px - (mx - Width / 2f) / zoom; cy = py - (my - Height / 2f) / zoom; }
    Invalidate();
  }
  protected override void OnMouseWheel(MouseEventArgs e) { ZoomEm(Z() * (e.Delta > 0 ? 1.25f : 0.8f), e.X, e.Y); base.OnMouseWheel(e); }
  protected override void OnMouseDoubleClick(MouseEventArgs e) { if (zoom > 0) ZoomFit(); else ZoomEm(1f, e.X, e.Y); base.OnMouseDoubleClick(e); }
}

// Resultado melhorado + transparencia do original -> TIFF RGBA, LZW, 300 dpi (igual ao youcam_para_tiff.ps1)
public static class YcTiff {
  static byte[] Bytes(Bitmap b, out int stride) {
    var d = b.LockBits(new Rectangle(0, 0, b.Width, b.Height), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
    stride = d.Stride; var a = new byte[d.Stride * b.Height]; Marshal.Copy(d.Scan0, a, 0, a.Length); b.UnlockBits(d); return a;
  }
  static Bitmap To32(Image i, int w, int h) {
    var b = new Bitmap(w, h, PixelFormat.Format32bppArgb);
    using (var g = Graphics.FromImage(b)) {
      g.CompositingMode = CompositingMode.SourceCopy; g.InterpolationMode = InterpolationMode.HighQualityBicubic;
      g.PixelOffsetMode = PixelOffsetMode.HighQuality; g.SmoothingMode = SmoothingMode.HighQuality;
      using (var wa = new ImageAttributes()) { wa.SetWrapMode(WrapMode.TileFlipXY);
        g.DrawImage(i, new Rectangle(0, 0, w, h), 0, 0, i.Width, i.Height, GraphicsUnit.Pixel, wa); }
    }
    return b;
  }
  public static string Go(string result, string original, string outFile) { return Go(result, original, outFile, "tif"); }
  public static string Go(string result, string original, string outFile, string fmt) {
    using (var r = Image.FromFile(result)) {
      int W = r.Width, H = r.Height;
      using (var rb = To32(r, W, H)) {
        int rs; var px = Bytes(rb, out rs);
        if (original != null) {
          using (var o = Image.FromFile(original)) using (var ob = To32(o, W, H)) {
            int os; var op = Bytes(ob, out os);
            for (int y = 0; y < H; y++) for (int x = 0; x < W; x++) px[y * rs + x * 4 + 3] = op[y * os + x * 4 + 3];
          }
        }
        var outB = new Bitmap(W, H, PixelFormat.Format32bppArgb);
        var d = outB.LockBits(new Rectangle(0, 0, W, H), ImageLockMode.WriteOnly, PixelFormat.Format32bppArgb);
        for (int y = 0; y < H; y++) Marshal.Copy(px, y * rs, d.Scan0 + y * d.Stride, W * 4);
        outB.UnlockBits(d);
        outB.SetResolution(300, 300);
        if (fmt == "png") { outB.Save(outFile, ImageFormat.Png); }
        else if (fmt == "jpg") {
          // JPEG nao tem transparencia: fundo branco, qualidade 95
          using (var j = new Bitmap(W, H, PixelFormat.Format24bppRgb)) {
            j.SetResolution(300, 300);
            using (var g = Graphics.FromImage(j)) { g.Clear(Color.White); g.DrawImageUnscaled(outB, 0, 0); }
            var jc = Array.Find(ImageCodecInfo.GetImageEncoders(), c => c.MimeType == "image/jpeg");
            var jp = new EncoderParameters(1); jp.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, 95L);
            j.Save(outFile, jc, jp);
          }
        } else {
          var codec = Array.Find(ImageCodecInfo.GetImageEncoders(), c => c.MimeType == "image/tiff");
          var ep = new EncoderParameters(1); ep.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Compression, (long)EncoderValue.CompressionLZW);
          outB.Save(outFile, codec, ep);
        }
        outB.Dispose();
      }
      return W + "x" + H;
    }
  }
}

// Ligacao minima ao Chrome (DevTools Protocol) por WebSocket
public class Cdp : IDisposable {
  ClientWebSocket ws = new ClientWebSocket(); int id = 0;
  public void Connect(string url) { ws.ConnectAsync(new Uri(url), CancellationToken.None).Wait(10000); if (ws.State != WebSocketState.Open) throw new Exception("Nao consegui ligar ao Chrome"); }
  public string Call(string method, string paramsJson, int timeoutSec) {
    int my = ++id;
    string msg = "{\"id\":" + my + ",\"method\":\"" + method + "\",\"params\":" + (string.IsNullOrEmpty(paramsJson) ? "{}" : paramsJson) + "}";
    var bytes = Encoding.UTF8.GetBytes(msg);
    ws.SendAsync(new ArraySegment<byte>(bytes), WebSocketMessageType.Text, true, CancellationToken.None).Wait();
    var limite = DateTime.UtcNow.AddSeconds(timeoutSec); var buf = new byte[1 << 16];
    string prefixo = "{\"id\":" + my + ",";
    while (true) {
      var ms = new MemoryStream(); WebSocketReceiveResult r;
      do {
        int falta = (int)(limite - DateTime.UtcNow).TotalMilliseconds;
        if (falta <= 0) throw new TimeoutException("O Chrome nao respondeu a " + method);
        var t = ws.ReceiveAsync(new ArraySegment<byte>(buf), CancellationToken.None);
        if (!t.Wait(falta)) throw new TimeoutException("O Chrome nao respondeu a " + method);
        r = t.Result;
        if (r.MessageType == WebSocketMessageType.Close) throw new Exception("O Chrome fechou a ligacao");
        ms.Write(buf, 0, r.Count);
      } while (!r.EndOfMessage);
      string s = Encoding.UTF8.GetString(ms.ToArray());
      if (s.StartsWith(prefixo)) return s;
    }
  }
  public void Dispose() { try { ws.Abort(); ws.Dispose(); } catch { } }
}
'@
# leitor de PDF / Illustrator (.ai): tira as imagens incorporadas. Se nao compilar, o resto do programa continua.
$script:TemPdf = $false
try {
  Add-Type -AssemblyName PresentationCore, WindowsBase, System.Xaml -ErrorAction SilentlyContinue
  $refPdf = @('System.Drawing') + @([AppDomain]::CurrentDomain.GetAssemblies() | Where-Object { $_.GetName().Name -in @('PresentationCore', 'WindowsBase', 'System.Xaml') } | ForEach-Object { $_.Location })
  Add-Type -ReferencedAssemblies $refPdf -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
#if !MONO
using System.Windows.Media;
using System.Windows.Media.Imaging;
#endif

// Tira as imagens de um PDF ou de um .ai do Illustrator (parte compativel com PDF)
// e grava-as como bitmap_NN_LxA.png (32 bits, com transparencia quando ha SMask).
public static class PdfImg {
  public class PRef { public int N; public PRef(int n) { N = n; } }
  public class PName { public string V; public PName(string v) { V = v; } public override string ToString() { return V; } }

  // ---- estado para correr em segundo plano
  public static volatile bool Pronto = true;
  public static string Erro = "";
  public static int Total = 0, Cmyk = 0, Ignoradas = 0;
  public static void Iniciar(string pdf, string dir) {
    Pronto = false; Erro = ""; Total = 0; Cmyk = 0; Ignoradas = 0;
    var t = new Thread(delegate () {
      try { Total = Extrair(pdf, dir); } catch (Exception ex) { Erro = ex.Message; } finally { Pronto = true; }
    }, 64 * 1024 * 1024);
    t.IsBackground = true; t.SetApartmentState(ApartmentState.STA); t.Start();
  }

  static byte[] B;
  static Dictionary<int, long> Offs;
  static Dictionary<int, object> ObjCache;
  static Dictionary<int, byte[]> Packed;   // objetos dentro de /ObjStm (texto)

  public static int Extrair(string pdf, string dir) {
    B = File.ReadAllBytes(pdf);
    Directory.CreateDirectory(dir);
    Offs = new Dictionary<int, long>(); ObjCache = new Dictionary<int, object>(); Packed = new Dictionary<int, byte[]>();
    string s = Encoding.GetEncoding(28591).GetString(B);
    if (s.IndexOf("%PDF", 0, Math.Min(s.Length, 4096), StringComparison.Ordinal) < 0 && s.IndexOf(" obj", StringComparison.Ordinal) < 0)
      throw new Exception("SEMPDF");
    foreach (Match m in Regex.Matches(s, @"(?<![0-9])(\d{1,8})\s+(\d{1,5})\s+obj\b")) {
      int n = int.Parse(m.Groups[1].Value); Offs[n] = m.Index;   // a ultima ocorrencia ganha (atualizacoes incrementais)
    }
    if (Regex.IsMatch(s, @"/Encrypt\s+\d+\s+\d+\s+R") || s.Contains("/Encrypt<<") || s.Contains("/Encrypt <<")) throw new Exception("PROTEGIDO");
    s = null;
    // objetos comprimidos em /ObjStm
    foreach (var kv in new List<KeyValuePair<int, long>>(Offs)) {
      try {
        long p; var d = LerCab(kv.Value, out p) as Dictionary<string, object>;
        if (d == null || NomeDe(d, "Type") != "ObjStm") continue;
        byte[] dados = Descodificar(d, LerStream(d, p));
        if (dados == null) continue;
        int n = (int)Num(Res(Get(d, "N"))), first = (int)Num(Res(Get(d, "First")));
        long q = 0; var nums = new List<int>(); var ofs = new List<int>();
        for (int i = 0; i < n; i++) { nums.Add((int)Num(Parse(dados, ref q))); ofs.Add((int)Num(Parse(dados, ref q))); }
        for (int i = 0; i < n; i++) {
          int a = first + ofs[i], b = (i + 1 < n) ? first + ofs[i + 1] : dados.Length;
          if (a < 0 || b > dados.Length || b <= a) continue;
          var x = new byte[b - a]; Buffer.BlockCopy(dados, a, x, 0, b - a);
          if (!Offs.ContainsKey(nums[i]) && !Packed.ContainsKey(nums[i])) Packed[nums[i]] = x;
        }
      } catch { }
    }
    // imagens: tudo o que e /Subtype /Image; as SMask de outras imagens nao contam como imagens
    var imgs = new List<KeyValuePair<int, Dictionary<string, object>>>(); var mascaras = new HashSet<int>();
    var chaves = new List<int>(Offs.Keys); chaves.Sort();
    foreach (int n in chaves) {
      try {
        long p; var d = LerCab(Offs[n], out p) as Dictionary<string, object>;
        if (d == null || NomeDe(d, "Subtype") != "Image") continue;
        var sm = Get(d, "SMask") as PRef; if (sm != null) mascaras.Add(sm.N);
        var mk = Get(d, "Mask") as PRef; if (mk != null) mascaras.Add(mk.N);
        imgs.Add(new KeyValuePair<int, Dictionary<string, object>>(n, d));
      } catch { }
    }
    int k = 0;
    foreach (var im in imgs) {
      if (mascaras.Contains(im.Key)) continue;
      var d = im.Value;
      object imk = Res(Get(d, "ImageMask")); if (imk is bool && (bool)imk) continue;
      try {
        Bitmap bmp = Imagem(im.Key);
        if (bmp == null) { Ignoradas++; continue; }
        using (bmp) {
          k++;
          bmp.Save(Path.Combine(dir, string.Format("bitmap_{0:00}_{1}x{2}.png", k, bmp.Width, bmp.Height)), ImageFormat.Png);
        }
      } catch { Ignoradas++; }
    }
    B = null; ObjCache = null; Packed = null; Offs = null; GC.Collect();
    return k;
  }

  // ------------------------------------------------------------- imagem -> Bitmap
  static Bitmap Imagem(int num) {
    long p; var d = (Dictionary<string, object>)LerCab(Offs[num], out p);
    int w = (int)Num(Res(Get(d, "Width"))), h = (int)Num(Res(Get(d, "Height")));
    if (w <= 0 || h <= 0 || (long)w * h > 400L * 1000 * 1000) return null;
    byte[] raw = LerStream(d, p);
    var filtros = Filtros(d);
    string ultimo = filtros.Count > 0 ? filtros[filtros.Count - 1] : "";
    object cs = Res(Get(d, "ColorSpace"));
    double[] dec = NumArr(Res(Get(d, "Decode")));
    byte[] argb;   // BGRA
    if (ultimo == "DCTDecode" || ultimo == "DCT") {
      byte[] jpg = Descodificar(d, raw, true);
      argb = Jpeg(jpg, w, h, cs, dec);
    } else if (ultimo == "JPXDecode" || ultimo == "CCITTFaxDecode" || ultimo == "JBIG2Decode") {
      return null;
    } else {
      byte[] dados = Descodificar(d, raw);
      if (dados == null) return null;
      int bpc = (int)Num(Res(Get(d, "BitsPerComponent")), 8);
      argb = Pixeis(dados, w, h, bpc, cs, dec);
    }
    if (argb == null) return null;
    // transparencia (SMask)
    var sm = Get(d, "SMask") as PRef;
    if (sm != null) { try { Alfa(argb, w, h, sm.N); } catch { } }
    var bmp = new Bitmap(w, h, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
    var bd = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.WriteOnly, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
    for (int y = 0; y < h; y++) Marshal.Copy(argb, y * w * 4, new IntPtr(bd.Scan0.ToInt64() + (long)y * bd.Stride), w * 4);
    bmp.UnlockBits(bd);
    return bmp;
  }

  static void Alfa(byte[] argb, int w, int h, int num) {
    long p; var d = (Dictionary<string, object>)LerCab(Offs[num], out p);
    int mw = (int)Num(Res(Get(d, "Width"))), mh = (int)Num(Res(Get(d, "Height")));
    var filtros = Filtros(d); string ultimo = filtros.Count > 0 ? filtros[filtros.Count - 1] : "";
    byte[] g;
    if (ultimo == "DCTDecode") g = Jpeg(Descodificar(d, LerStream(d, p), true), mw, mh, new PName("DeviceGray"), null);
    else g = Pixeis(Descodificar(d, LerStream(d, p)), mw, mh, (int)Num(Res(Get(d, "BitsPerComponent")), 8), new PName("DeviceGray"), NumArr(Res(Get(d, "Decode"))));
    if (g == null) return;
    for (int y = 0; y < h; y++) {
      int sy = (int)((long)y * mh / h);
      for (int x = 0; x < w; x++) {
        int sx = (int)((long)x * mw / w);
        argb[(y * w + x) * 4 + 3] = g[(sy * mw + sx) * 4];   // cinzento -> alfa
      }
    }
  }

  // espaco de cor -> (tipo, componentes)
  class Cor { public string T = "RGB"; public int N = 3; public byte[] Lut; public int Hival; public Cor Base; }
  static Cor EspacoCor(object cs) {
    cs = Res(cs); var c = new Cor();
    if (cs is PName) {
      string v = ((PName)cs).V;
      if (v == "DeviceGray" || v == "CalGray" || v == "G") { c.T = "G"; c.N = 1; }
      else if (v == "DeviceCMYK" || v == "CMYK") { c.T = "CMYK"; c.N = 4; }
      else { c.T = "RGB"; c.N = 3; }
      return c;
    }
    var a = cs as List<object>;
    if (a == null || a.Count == 0) { c.T = "RGB"; c.N = 3; return c; }
    string t = Convert.ToString(Res(a[0]));
    if (t == "ICCBased") {
      long p; var sd = LerCab(Offs[((PRef)a[1]).N], out p) as Dictionary<string, object>;
      int n = (int)Num(Res(Get(sd, "N")), 3);
      object alt = Get(sd, "Alternate");
      if (alt != null) { var ca = EspacoCor(alt); if (ca.N == n) return ca; }
      c.N = n; c.T = n == 1 ? "G" : (n == 4 ? "CMYK" : "RGB"); return c;
    }
    if (t == "CalRGB" || t == "Lab") { c.T = "RGB"; c.N = 3; return c; }
    if (t == "CalGray") { c.T = "G"; c.N = 1; return c; }
    if (t == "Indexed" || t == "I") {
      c.T = "I"; c.N = 1; c.Base = EspacoCor(a[1]); c.Hival = (int)Num(Res(a[2]));
      object lk = a[3];
      if (lk is PRef) {
        object o = Res(lk);
        if (o is byte[]) c.Lut = (byte[])o;
        else { long p; var ld = LerCab(Offs[((PRef)lk).N], out p) as Dictionary<string, object>; c.Lut = Descodificar(ld, LerStream(ld, p)); }
      } else c.Lut = lk as byte[];
      return c;
    }
    if (t == "Separation") { c.T = "SEP"; c.N = 1; return c; }
    if (t == "DeviceN") { var nomes = Res(a[1]) as List<object>; c.T = "DEVN"; c.N = nomes != null ? nomes.Count : 1; return c; }
    if (t == "Pattern") { c.T = "RGB"; c.N = 3; return c; }
    return c;
  }

  static byte[] Pixeis(byte[] dados, int w, int h, int bpc, object csObj, double[] dec) {
    if (dados == null) return null;
    var cs = EspacoCor(csObj);
    int n = cs.N;
    int linha = (w * n * bpc + 7) / 8;
    var o = new byte[w * h * 4];
    int max = (1 << Math.Min(bpc, 16)) - 1;
    var v = new int[Math.Max(n, 1)];
    for (int y = 0; y < h; y++) {
      long lb = (long)y * linha;
      if (lb >= dados.Length) break;
      for (int x = 0; x < w; x++) {
        for (int c = 0; c < n; c++) {
          int idx = x * n + c; int val;
          if (bpc == 8) { long q = lb + idx; val = q < dados.Length ? dados[q] : 0; }
          else if (bpc == 16) { long q = lb + idx * 2; val = q < dados.Length ? dados[q] : 0; }
          else {
            long bit = (long)idx * bpc; long q = lb + (bit >> 3);
            int b = q < dados.Length ? dados[q] : 0; int sh = 8 - (int)(bit & 7) - bpc;
            int raw = (b >> sh) & max;
            val = cs.T == "I" ? raw : raw * 255 / max;
          }
          if (dec != null && dec.Length >= 2 * (c + 1) && cs.T != "I") {
            double d0 = dec[2 * c], d1 = dec[2 * c + 1];
            val = (int)Math.Round(255 * (d0 + (d1 - d0) * val / 255.0)); if (val < 0) val = 0; if (val > 255) val = 255;
          }
          v[c] = val;
        }
        Escrever(o, (y * w + x) * 4, cs, v);
      }
    }
    if (cs.T == "CMYK" || (cs.T == "I" && cs.Base != null && cs.Base.T == "CMYK")) Cmyk++;
    return o;
  }

  static void Escrever(byte[] o, int i, Cor cs, int[] v) {
    int r = 0, g = 0, b = 0;
    switch (cs.T) {
      case "G": r = g = b = v[0]; break;
      case "SEP": r = g = b = 255 - v[0]; break;
      case "CMYK": CmykRgb(v[0], v[1], v[2], v[3], out r, out g, out b); break;
      case "DEVN": { int s = 0; for (int c = 0; c < cs.N; c++) s += v[c]; int t = Math.Min(255, s); r = g = b = 255 - t; break; }
      case "I": {
        int ix = Math.Min(Math.Max(v[0], 0), cs.Hival); var bs = cs.Base ?? new Cor(); int bn = bs.N; int q = ix * bn;
        if (cs.Lut == null || q + bn > cs.Lut.Length) break;
        if (bs.T == "G") r = g = b = cs.Lut[q];
        else if (bs.T == "CMYK") CmykRgb(cs.Lut[q], cs.Lut[q + 1], cs.Lut[q + 2], cs.Lut[q + 3], out r, out g, out b);
        else { r = cs.Lut[q]; g = cs.Lut[q + 1]; b = cs.Lut[q + 2]; }
        break;
      }
      default: r = v[0]; g = cs.N > 1 ? v[1] : v[0]; b = cs.N > 2 ? v[2] : v[0]; break;
    }
    o[i] = (byte)b; o[i + 1] = (byte)g; o[i + 2] = (byte)r; o[i + 3] = 255;
  }

  static void CmykRgb(int c, int m, int y, int k, out int r, out int g, out int b) {
    r = (255 - c) * (255 - k) / 255; g = (255 - m) * (255 - k) / 255; b = (255 - y) * (255 - k) / 255;
  }

  // JPEG -> BGRA (RGB, cinzento ou CMYK)
  static byte[] Jpeg(byte[] jpg, int w, int h, object csObj, double[] dec) {
    if (jpg == null) return null;
    var cs = EspacoCor(csObj);
#if !MONO
    try {
      var dc = BitmapDecoder.Create(new MemoryStream(jpg), BitmapCreateOptions.PreservePixelFormat, BitmapCacheOption.OnLoad);
      BitmapSource src = dc.Frames[0];
      int sw = src.PixelWidth, shh = src.PixelHeight;
      if (src.Format == PixelFormats.Cmyk32) {
        var px = new byte[sw * shh * 4]; src.CopyPixels(px, sw * 4, 0);
        bool inv = dec != null && dec.Length >= 2 && dec[0] > dec[1];
        long soma = 0;
        for (int i = 0; i < px.Length; i += 4) soma += px[i] + px[i + 1] + px[i + 2] + px[i + 3];
        double media = soma / (double)px.Length; if (inv) media = 255 - media;
        if (media > 190) inv = !inv;   // JPEG CMYK da Adobe vem invertido: um fundo branco aparece como tinta cheia
        var o = new byte[sw * shh * 4];
        for (int i = 0; i < px.Length; i += 4) {
          int c = px[i], m = px[i + 1], y = px[i + 2], k = px[i + 3];
          if (inv) { c = 255 - c; m = 255 - m; y = 255 - y; k = 255 - k; }
          int r, g, b; CmykRgb(c, m, y, k, out r, out g, out b);
          o[i] = (byte)b; o[i + 1] = (byte)g; o[i + 2] = (byte)r; o[i + 3] = 255;
        }
        Cmyk++;
        return Ajustar(o, sw, shh, w, h);
      } else {
        var cv = new FormatConvertedBitmap(src, PixelFormats.Bgra32, null, 0);
        var o = new byte[sw * shh * 4]; cv.CopyPixels(o, sw * 4, 0);
        if (dec != null && dec.Length >= 2 && dec[0] > dec[1]) for (int i = 0; i < o.Length; i += 4) { o[i] = (byte)(255 - o[i]); o[i + 1] = (byte)(255 - o[i + 1]); o[i + 2] = (byte)(255 - o[i + 2]); }
        return Ajustar(o, sw, shh, w, h);
      }
    } catch { }
#endif
    using (var ms = new MemoryStream(jpg))
    using (var im = Image.FromStream(ms))
    using (var bm = new Bitmap(im.Width, im.Height, System.Drawing.Imaging.PixelFormat.Format32bppArgb)) {
      using (var gr = Graphics.FromImage(bm)) gr.DrawImage(im, 0, 0, im.Width, im.Height);
      var bd = bm.LockBits(new Rectangle(0, 0, bm.Width, bm.Height), ImageLockMode.ReadOnly, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
      var o = new byte[bm.Width * bm.Height * 4];
      for (int y = 0; y < bm.Height; y++) Marshal.Copy(new IntPtr(bd.Scan0.ToInt64() + (long)y * bd.Stride), o, y * bm.Width * 4, bm.Width * 4);
      bm.UnlockBits(bd);
      return Ajustar(o, bm.Width, bm.Height, w, h);
    }
  }

  static byte[] Ajustar(byte[] o, int sw, int sh, int w, int h) {
    if (sw == w && sh == h) return o;
    var r = new byte[w * h * 4];
    for (int y = 0; y < h; y++) for (int x = 0; x < w; x++) {
      int sy = (int)((long)y * sh / h), sx = (int)((long)x * sw / w);
      Buffer.BlockCopy(o, (sy * sw + sx) * 4, r, (y * w + x) * 4, 4);
    }
    return r;
  }

  // ------------------------------------------------------------- filtros
  static List<string> Filtros(Dictionary<string, object> d) {
    var l = new List<string>(); object f = Res(Get(d, "Filter"));
    if (f is PName) l.Add(((PName)f).V);
    else if (f is List<object>) foreach (var x in (List<object>)f) l.Add(Convert.ToString(Res(x)));
    return l;
  }
  static Dictionary<string, object> Parms(Dictionary<string, object> d, int i) {
    object p = Res(Get(d, "DecodeParms")); if (p == null) p = Res(Get(d, "DP"));
    if (p is List<object>) { var l = (List<object>)p; p = i < l.Count ? Res(l[i]) : null; }
    return p as Dictionary<string, object>;
  }

  static byte[] Descodificar(Dictionary<string, object> d, byte[] dados) { return Descodificar(d, dados, false); }
  static byte[] Descodificar(Dictionary<string, object> d, byte[] dados, bool pararNoDct) {
    var fs = Filtros(d);
    for (int i = 0; i < fs.Count && dados != null; i++) {
      string f = fs[i];
      if (f == "FlateDecode" || f == "Fl") { dados = Inflar(dados); dados = Preditor(dados, Parms(d, i)); }
      else if (f == "ASCIIHexDecode" || f == "AHx") dados = Hex(dados);
      else if (f == "ASCII85Decode" || f == "A85") dados = A85(dados);
      else if (f == "LZWDecode" || f == "LZW") { dados = Lzw(dados, Parms(d, i)); dados = Preditor(dados, Parms(d, i)); }
      else if (f == "RunLengthDecode" || f == "RL") dados = RunLen(dados);
      else if (f == "DCTDecode" || f == "DCT") { if (pararNoDct) return dados; return null; }
      else return null;
    }
    return dados;
  }

  static byte[] Inflar(byte[] z) {
    int ini = 0;
    if (z.Length > 2 && (z[0] & 0x0F) == 8 && ((z[0] << 8) | z[1]) % 31 == 0) ini = 2;
    var o = new MemoryStream();
    try {
      using (var ds = new DeflateStream(new MemoryStream(z, ini, z.Length - ini), CompressionMode.Decompress)) {
        var buf = new byte[65536]; int n;
        while ((n = ds.Read(buf, 0, buf.Length)) > 0) o.Write(buf, 0, n);
      }
    } catch { }   // stream truncado: fica o que deu
    return o.ToArray();
  }

  static byte[] Preditor(byte[] d, Dictionary<string, object> p) {
    if (p == null || d == null) return d;
    int pred = (int)Num(Res(Get(p, "Predictor")), 1); if (pred < 2) return d;
    int cols = (int)Num(Res(Get(p, "Columns")), 1), cores = (int)Num(Res(Get(p, "Colors")), 1), bpc = (int)Num(Res(Get(p, "BitsPerComponent")), 8);
    int bpp = Math.Max(1, (cores * bpc + 7) / 8), linha = (cols * cores * bpc + 7) / 8;
    if (pred == 2) {
      if (bpc != 8) return d;
      for (int r = 0; r * linha < d.Length; r++) for (int i = bpp; i < linha && r * linha + i < d.Length; i++) d[r * linha + i] = (byte)(d[r * linha + i] + d[r * linha + i - bpp]);
      return d;
    }
    var o = new MemoryStream(); var ant = new byte[linha]; var cur = new byte[linha];
    int pos = 0;
    while (pos < d.Length) {
      int t = d[pos++]; int n = Math.Min(linha, d.Length - pos);
      Array.Clear(cur, 0, linha); Buffer.BlockCopy(d, pos, cur, 0, n); pos += linha;
      for (int i = 0; i < linha; i++) {
        int a = i >= bpp ? cur[i - bpp] : 0, b = ant[i], c = i >= bpp ? ant[i - bpp] : 0, x = cur[i];
        switch (t) {
          case 1: x += a; break;
          case 2: x += b; break;
          case 3: x += (a + b) / 2; break;
          case 4: { int pp = a + b - c, pa = Math.Abs(pp - a), pb = Math.Abs(pp - b), pc = Math.Abs(pp - c); x += (pa <= pb && pa <= pc) ? a : (pb <= pc ? b : c); break; }
        }
        cur[i] = (byte)x;
      }
      o.Write(cur, 0, linha); var tmp = ant; ant = cur; cur = tmp;
    }
    return o.ToArray();
  }

  static byte[] Hex(byte[] d) {
    var o = new MemoryStream(); int hi = -1;
    foreach (byte c in d) {
      if (c == '>') break;
      int v = c >= '0' && c <= '9' ? c - '0' : (c >= 'a' && c <= 'f' ? c - 'a' + 10 : (c >= 'A' && c <= 'F' ? c - 'A' + 10 : -1));
      if (v < 0) continue;
      if (hi < 0) hi = v; else { o.WriteByte((byte)(hi * 16 + v)); hi = -1; }
    }
    if (hi >= 0) o.WriteByte((byte)(hi * 16));
    return o.ToArray();
  }

  static byte[] A85(byte[] d) {
    var o = new MemoryStream(); var g = new int[5]; int n = 0;
    for (int i = 0; i < d.Length; i++) {
      byte c = d[i];
      if (c == '~') break;
      if (c == 'z' && n == 0) { o.Write(new byte[4], 0, 4); continue; }
      if (c < '!' || c > 'u') continue;
      g[n++] = c - '!';
      if (n == 5) { long v = 0; for (int j = 0; j < 5; j++) v = v * 85 + g[j]; for (int j = 3; j >= 0; j--) o.WriteByte((byte)(v >> (8 * j))); n = 0; }
    }
    if (n > 1) { for (int j = n; j < 5; j++) g[j] = 84; long v = 0; for (int j = 0; j < 5; j++) v = v * 85 + g[j]; for (int j = 0; j < n - 1; j++) o.WriteByte((byte)(v >> (8 * (3 - j)))); }
    return o.ToArray();
  }

  static byte[] RunLen(byte[] d) {
    var o = new MemoryStream(); int i = 0;
    while (i < d.Length) {
      int l = d[i++]; if (l == 128) break;
      if (l < 128) { int n = Math.Min(l + 1, d.Length - i); o.Write(d, i, n); i += n; }
      else if (i < d.Length) { byte b = d[i++]; for (int k = 0; k < 257 - l; k++) o.WriteByte(b); }
    }
    return o.ToArray();
  }

  static byte[] Lzw(byte[] d, Dictionary<string, object> p) {
    int early = (int)Num(Res(Get(p, "EarlyChange")), 1);
    var o = new MemoryStream(); var tab = new List<byte[]>();
    Action reset = delegate () { tab.Clear(); for (int i = 0; i < 256; i++) tab.Add(new byte[] { (byte)i }); tab.Add(null); tab.Add(null); };
    reset();
    int bits = 9; long acc = 0; int nacc = 0; byte[] prev = null;
    foreach (byte b in d) {
      acc = (acc << 8) | b; nacc += 8;
      while (nacc >= bits) {
        int code = (int)((acc >> (nacc - bits)) & ((1 << bits) - 1)); nacc -= bits;
        if (code == 256) { reset(); bits = 9; prev = null; continue; }
        if (code == 257) return o.ToArray();
        byte[] e;
        if (code < tab.Count && tab[code] != null) e = tab[code];
        else if (prev != null) { e = new byte[prev.Length + 1]; Buffer.BlockCopy(prev, 0, e, 0, prev.Length); e[prev.Length] = prev[0]; }
        else return o.ToArray();
        o.Write(e, 0, e.Length);
        if (prev != null) { var ne = new byte[prev.Length + 1]; Buffer.BlockCopy(prev, 0, ne, 0, prev.Length); ne[prev.Length] = e[0]; tab.Add(ne); }
        prev = e;
        int lim = tab.Count + early;
        if (lim >= 4096) bits = 12; else if (lim >= 2048) bits = 12; else if (lim >= 1024) bits = 11; else if (lim >= 512) bits = 10; else bits = 9;
      }
    }
    return o.ToArray();
  }

  // ------------------------------------------------------------- leitura de objetos
  static object LerCab(long off, out long depois) {
    long p = off;
    Parse(B, ref p); Parse(B, ref p);   // numero e geracao
    Ws(B, ref p);
    if (Chave(B, p, "obj")) p += 3;
    object o = Parse(B, ref p);
    depois = p;
    return o;
  }

  static byte[] LerStream(Dictionary<string, object> d, long p) {
    Ws(B, ref p);
    if (!Chave(B, p, "stream")) return null;
    p += 6;
    if (p < B.Length && B[p] == '\r') p++;
    if (p < B.Length && B[p] == '\n') p++;
    long len = -1;
    try { object l = Res(Get(d, "Length")); if (l is double) len = (long)(double)l; } catch { }
    bool ok = len >= 0 && p + len <= B.Length;
    if (ok) {   // confirma que o 'endstream' vem a seguir
      long q = p + len; int lim = 0;
      while (q < B.Length && lim < 4 && (B[q] == '\r' || B[q] == '\n' || B[q] == ' ')) { q++; lim++; }
      ok = Chave(B, q, "endstream");
    }
    if (!ok) {
      long e = Procurar(B, "endstream", p); if (e < 0) e = B.Length;
      long f = e; if (f > p && B[f - 1] == '\n') f--; if (f > p && B[f - 1] == '\r') f--;
      len = f - p;
    }
    var r = new byte[len]; Buffer.BlockCopy(B, (int)p, r, 0, (int)len);
    return r;
  }

  static long Procurar(byte[] b, string k, long de) {
    for (long i = de; i <= b.Length - k.Length; i++) {
      if (b[i] != k[0]) continue;
      if (Chave(b, i, k)) return i;
    }
    return -1;
  }
  static bool Chave(byte[] b, long p, string k) {
    if (p + k.Length > b.Length) return false;
    for (int i = 0; i < k.Length; i++) if (b[p + i] != k[i]) return false;
    return true;
  }

  static object Res(object o) {
    int guarda = 0;
    while (o is PRef && guarda++ < 20) {
      int n = ((PRef)o).N; object v;
      if (ObjCache.TryGetValue(n, out v)) { o = v; continue; }
      if (Offs.ContainsKey(n)) { long p; v = LerCab(Offs[n], out p); }
      else if (Packed.ContainsKey(n)) { long q = 0; v = Parse(Packed[n], ref q); }
      else v = null;
      ObjCache[n] = v; o = v;
    }
    return o;
  }

  static object Get(Dictionary<string, object> d, string k) { object v; if (d != null && d.TryGetValue(k, out v)) return v; return null; }
  static string NomeDe(Dictionary<string, object> d, string k) { var v = Res(Get(d, k)) as PName; return v == null ? null : v.V; }
  static double Num(object o) { return Num(o, 0); }
  static double Num(object o, double def) { if (o is double) return (double)o; return def; }
  static double[] NumArr(object o) {
    var l = o as List<object>; if (l == null) return null;
    var r = new double[l.Count]; for (int i = 0; i < l.Count; i++) r[i] = Num(Res(l[i])); return r;
  }

  static bool EWs(byte c) { return c == 0 || c == 9 || c == 10 || c == 12 || c == 13 || c == 32; }
  static bool EDelim(byte c) { return c == '(' || c == ')' || c == '<' || c == '>' || c == '[' || c == ']' || c == '{' || c == '}' || c == '/' || c == '%'; }
  static void Ws(byte[] b, ref long p) {
    while (p < b.Length) {
      if (EWs(b[p])) { p++; continue; }
      if (b[p] == '%') { while (p < b.Length && b[p] != '\n' && b[p] != '\r') p++; continue; }
      break;
    }
  }

  static object Parse(byte[] b, ref long p) {
    Ws(b, ref p);
    if (p >= b.Length) return null;
    byte c = b[p];
    if (c == '<' && p + 1 < b.Length && b[p + 1] == '<') {
      p += 2; var d = new Dictionary<string, object>();
      while (true) {
        Ws(b, ref p);
        if (p >= b.Length) break;
        if (b[p] == '>' && p + 1 < b.Length && b[p + 1] == '>') { p += 2; break; }
        object k = Parse(b, ref p);
        if (!(k is PName)) { if (k == null) break; continue; }
        object v = Parse(b, ref p);
        d[((PName)k).V] = v;
      }
      return d;
    }
    if (c == '[') {
      p++; var l = new List<object>();
      while (true) {
        Ws(b, ref p);
        if (p >= b.Length) break;
        if (b[p] == ']') { p++; break; }
        long antes = p; object v = Parse(b, ref p);
        if (p == antes) { p++; continue; }
        l.Add(v);
      }
      return l;
    }
    if (c == '/') {
      p++; var sb = new StringBuilder();
      while (p < b.Length && !EWs(b[p]) && !EDelim(b[p])) {
        if (b[p] == '#' && p + 2 < b.Length) { try { sb.Append((char)Convert.ToInt32(Encoding.ASCII.GetString(b, (int)p + 1, 2), 16)); p += 3; continue; } catch { } }
        sb.Append((char)b[p]); p++;
      }
      return new PName(sb.ToString());
    }
    if (c == '(') {
      p++; int nivel = 1; var o = new MemoryStream();
      while (p < b.Length && nivel > 0) {
        byte x = b[p++];
        if (x == '\\' && p < b.Length) {
          byte y = b[p++];
          if (y == 'n') o.WriteByte(10); else if (y == 'r') o.WriteByte(13); else if (y == 't') o.WriteByte(9);
          else if (y == 'b') o.WriteByte(8); else if (y == 'f') o.WriteByte(12);
          else if (y >= '0' && y <= '7') {
            int v = y - '0'; for (int k = 0; k < 2 && p < b.Length && b[p] >= '0' && b[p] <= '7'; k++) v = v * 8 + (b[p++] - '0');
            o.WriteByte((byte)v);
          } else if (y == '\r') { if (p < b.Length && b[p] == '\n') p++; }
          else if (y == '\n') { }
          else o.WriteByte(y);
          continue;
        }
        if (x == '(') nivel++;
        else if (x == ')') { nivel--; if (nivel == 0) break; }
        o.WriteByte(x);
      }
      return o.ToArray();
    }
    if (c == '<') {
      p++; long ini = p; while (p < b.Length && b[p] != '>') p++;
      var hx = new byte[p - ini]; Buffer.BlockCopy(b, (int)ini, hx, 0, hx.Length); p++;
      return Hex(hx);
    }
    if ((c >= '0' && c <= '9') || c == '-' || c == '+' || c == '.') {
      long ini = p; p++;
      while (p < b.Length && ((b[p] >= '0' && b[p] <= '9') || b[p] == '.')) p++;
      string t = Encoding.ASCII.GetString(b, (int)ini, (int)(p - ini));
      double v; if (!double.TryParse(t, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out v)) v = 0;
      // 'n g R' -> referencia
      if (t.IndexOf('.') < 0 && c != '-' && c != '+') {
        long q = p; Ws(b, ref q); long q0 = q;
        while (q < b.Length && b[q] >= '0' && b[q] <= '9') q++;
        if (q > q0) {
          long q2 = q; Ws(b, ref q2);
          if (q2 < b.Length && b[q2] == 'R' && (q2 + 1 >= b.Length || EWs(b[q2 + 1]) || EDelim(b[q2 + 1]))) { p = q2 + 1; return new PRef((int)v); }
        }
      }
      return v;
    }
    // palavra-chave
    {
      long ini = p;
      while (p < b.Length && !EWs(b[p]) && !EDelim(b[p])) p++;
      if (p == ini) { p++; return null; }
      string t = Encoding.ASCII.GetString(b, (int)ini, (int)(p - ini));
      if (t == "true") return true; if (t == "false") return false; if (t == "null") return null;
      return new PName("@" + t);
    }
  }
}
'@
  $script:TemPdf = $true
} catch { }
$JSX_AI = @'
(function () {
  var P = __CFG__;
  var antes = app.userInteractionLevel;
  app.userInteractionLevel = UserInteractionLevel.DONTDISPLAYALERTS;
  try {
    var f = new File(P.ai), doc = null, i;
    for (i = 0; i < app.documents.length; i++) {
      try { if (app.documents[i].fullName.fsName.toLowerCase() == f.fsName.toLowerCase()) { doc = app.documents[i]; break; } } catch (e) { }
    }
    if (!doc) doc = app.open(f);
    app.activeDocument = doc;
    var ab = doc.artboards[0].artboardRect;   // [esq, topo, dir, baixo]
    var w = ab[2] - ab[0], h = ab[1] - ab[3];
    var maxR = -1e9, minB = 1e9;
    for (i = 0; i < doc.artboards.length; i++) { var r = doc.artboards[i].artboardRect; if (r[2] > maxR) maxR = r[2]; if (r[3] < minB) minB = r[3]; }
    var dx = maxR + 72 - ab[0], dy = 0;
    if (ab[2] + dx > 7900) { dx = 0; dy = (minB - 72) - ab[1]; }   // nao cabe a direita: vai para baixo
    var nova = doc.artboards.add([ab[0] + dx, ab[1] + dy, ab[2] + dx, ab[3] + dy]);
    try { nova.name = 'EasyScan'; } catch (e) { }

    function cruza(it) {
      var b; try { b = it.visibleBounds; } catch (e) { return false; }
      return b[0] < ab[2] && b[2] > ab[0] && b[1] > ab[3] && b[3] < ab[1];
    }
    var copias = [];
    function copiarCamada(lay) {
      var tranc = lay.locked, vis = lay.visible;
      try { lay.locked = false; lay.visible = true; } catch (e) { }
      var orig = [], k;
      for (k = 0; k < lay.pageItems.length; k++) orig.push(lay.pageItems[k]);
      for (k = 0; k < orig.length; k++) {
        var it = orig[k];
        if (!cruza(it)) continue;
        var tr = false; try { tr = it.locked; it.locked = false; } catch (e) { }
        try { var d = it.duplicate(); d.translate(dx, dy); copias.push(d); } catch (e) { }
        try { it.locked = tr; } catch (e) { }
      }
      for (k = 0; k < lay.layers.length; k++) copiarCamada(lay.layers[k]);
      try { lay.visible = vis; lay.locked = tranc; } catch (e) { }
    }
    var camadas = [];
    for (i = 0; i < doc.layers.length; i++) camadas.push(doc.layers[i]);
    for (i = 0; i < camadas.length; i++) copiarCamada(camadas[i]);

    var rasters = [];
    function juntar(it) {
      if (it.typename == 'RasterItem') rasters.push(it);
      else if (it.typename == 'GroupItem') { for (var k = 0; k < it.pageItems.length; k++) juntar(it.pageItems[k]); }
    }
    for (i = 0; i < copias.length; i++) juntar(copias[i]);

    var usados = {}, feitos = 0;
    for (i = 0; i < rasters.length; i++) {
      var r = rasters[i], rw = r.width, rh = r.height;
      if (!(rw > 0 && rh > 0)) continue;
      var lr = Math.log(rw / rh), melhor = -1, dif = 1e9;
      for (var t = 0; t < P.tifs.length; t++) {
        if (usados[t]) continue;
        var lt = Math.log(P.tifs[t].w / P.tifs[t].h);
        var dd = Math.min(Math.abs(lr - lt), Math.abs(lr + lt));
        if (dd < dif) { dif = dd; melhor = t; }
      }
      if (melhor < 0 || dif > 0.06) continue;
      usados[melhor] = true;
      try {
        var pl = r.parent.placedItems.add();
        pl.file = new File(P.tifs[melhor].f);
        pl.width = rw; pl.height = rh; pl.position = r.position;
        pl.move(r, ElementPlacement.PLACEBEFORE);
        r.remove();
        feitos++;
      } catch (e) { }
    }
    return 'OK ' + feitos + ' de ' + rasters.length;
  } catch (e) {
    return 'ERRO ' + e;
  } finally {
    app.userInteractionLevel = antes;
  }
})();
'@

# ------------------------------------------------------------------ configuracao (fica neste PC, nao na pasta partilhada)
function Ler-Config {
  $c = [ordered]@{ destino = ''; motor = 'auto'; formato = 'tif'; preview = 'True'; youcamCmp = 'False'; anthropicKey = ''; modelo = 'claude-haiku-5-5'; chrome = ''; tgToken = ''; tgChat = ''; tgAviso = 'False'; tgGate = 'False'; tgMensagem = 'Autoriza abrir o EasyScan?'; tgNome = ''; updateUrl = ''; tgPendente = ''; tgPendTxt = ''; iaTeste = ''; avisoDados = '' }
  # le o config da pasta primeiro (traz a chave e o updateUrl) e depois o de AppData por cima;
  # so sobrepoe valores preenchidos, por isso um AppData antigo com campos vazios nao apaga a chave boa
  foreach ($src in @((Join-Path $Aqui 'config.json'), $CfgFile)) {
    if ($src -and (Test-Path -LiteralPath $src)) {
      try { $j = Get-Content -Raw -LiteralPath $src -Encoding UTF8 | ConvertFrom-Json
            foreach ($k in @($c.Keys)) { if ($null -ne $j.$k -and "$($j.$k)" -ne '') { $c[$k] = "$($j.$k)" } } } catch { }
    }
  }
  return $c
}
function Gravar-Config { $script:Cfg | ConvertTo-Json | Set-Content -LiteralPath $CfgFile -Encoding UTF8 }
if (-not (Test-Path -LiteralPath $CfgFile)) {
  $bundled = Join-Path $Aqui 'config.json'
  if (Test-Path -LiteralPath $bundled) { try { New-Item -ItemType Directory -Force $CfgDir | Out-Null; Copy-Item -LiteralPath $bundled -Destination $CfgFile -Force } catch { } }
}
$script:Cfg = Ler-Config

# ---- atualizacao automatica (opcional): descarrega o EasyScan.ps1 novo de um link teu ----
function Versao-Maior([string]$a, [string]$b) {
  # devolve $true se a > b, parte a parte (assim 1.10 > 1.9, ao contrario de comparar como numero)
  $pa = @(($a -replace '[^0-9.]', '') -split '\.'); $pb = @(($b -replace '[^0-9.]', '') -split '\.')
  for ($i = 0; $i -lt [Math]::Max($pa.Count, $pb.Count); $i++) {
    $xa = 0; $xb = 0
    if ($i -lt $pa.Count) { [void][int]::TryParse($pa[$i], [ref]$xa) }
    if ($i -lt $pb.Count) { [void][int]::TryParse($pb[$i], [ref]$xb) }
    if ($xa -gt $xb) { return $true }; if ($xa -lt $xb) { return $false }
  }
  return $false
}
function Log-Update([string]$t) { try { New-Item -ItemType Directory -Force $CfgDir | Out-Null; [IO.File]::AppendAllText((Join-Path $CfgDir 'update.log'), ((Get-Date).ToString('yyyy-MM-dd HH:mm:ss') + '  ' + $t + [Environment]::NewLine)) } catch { } }
function Verificar-Atualizacao {
  $base = $script:Cfg.updateUrl
  # desde a 5.9 as atualizacoes vem do site da Graphic Producer (o endereco antigo do GitHub deixa de ser usado)
  if (-not $base -or $base -match 'raw\.githubusercontent\.com') { $base = 'https://www.graphicproducerprinter.pt/easyscan-atualizacoes' }
  $base = $base.TrimEnd('/')
  try {
    $wc = New-Object Net.WebClient; $wc.Encoding = [Text.Encoding]::UTF8
    $remota = ($wc.DownloadString($base + '/version.txt')).Trim()
    if (-not $remota) { return }
    # compara como numero (1.3 > 1.2); se nao der, compara texto
    $nova = $false
    $rn = 0.0; $ln = 0.0
    $nova = (Versao-Maior $remota $EsVersao)
    if (-not $nova) { Log-Update "ok - ja esta na versao $EsVersao (remota $remota)"; return }
    $novoPs = $wc.DownloadString($base + '/EasyScan.ps1')
    if ($novoPs.Length -lt 2000 -or $novoPs -notmatch 'EasyScan') { return }   # seguranca: tem de parecer o programa
    # seguranca: so aceita a versao nova se o PowerShell a conseguir ler sem erros (senao fica com a atual)
    $tkU = $null; $erU = $null
    try { [void][System.Management.Automation.Language.Parser]::ParseInput($novoPs.TrimStart([char]0xFEFF), [ref]$tkU, [ref]$erU) } catch { }
    if ($erU -and @($erU).Count -gt 0) { Log-Update "recusada a versao $remota (tem erros: $(@($erU)[0].Message))"; return }
    $tmpPs = (Join-Path $Aqui 'EasyScan.ps1') + '.new'
    [IO.File]::WriteAllText($tmpPs, $novoPs, (New-Object Text.UTF8Encoding $true))
    # tenta tambem o script do Corel (opcional)
    try { $vbs = $wc.DownloadString($base + '/corel_pagina2_tiff.vbs'); if ($vbs.Length -gt 200) { [IO.File]::WriteAllText((Join-Path $Aqui 'corel_pagina2_tiff.vbs'), $vbs) } } catch { }
    Copy-Item -LiteralPath $tmpPs -Destination (Join-Path $Aqui 'EasyScan.ps1') -Force
    Remove-Item -LiteralPath $tmpPs -Force -ErrorAction SilentlyContinue
    Log-Update "atualizado de $EsVersao para $remota"
    try { [IO.File]::WriteAllText((Join-Path $CfgDir 'atualizado.flag'), $remota) } catch { }
    # sem caixa do Windows: a versao nova mostra o aviso 'Atualizado' com o design EasyScan ao abrir
    $wsc = Join-Path $env:WINDIR 'System32\wscript.exe'
    Start-Process -FilePath $wsc -ArgumentList ('"' + (Join-Path $Aqui 'EasyScan.vbs') + '"')
    [Environment]::Exit(0)
  } catch { Log-Update "falha: $($_.Exception.Message)" }   # sem internet ou link errado: nao bloqueia, segue normal
}
try { Verificar-Atualizacao } catch { }
# aviso 'Atualizado' (design EasyScan) na primeira vez que esta versao abre depois de uma atualizacao
try {
  $marcaVer = Join-Path $CfgDir 'versao.txt'
  $vAnt = ''; if (Test-Path -LiteralPath $marcaVer) { $vAnt = ([IO.File]::ReadAllText($marcaVer)).Trim() }
  $flag = Join-Path $CfgDir 'atualizado.flag'
  if (Test-Path -LiteralPath $flag) { Remove-Item -LiteralPath $flag -Force -ErrorAction SilentlyContinue; $vAnt = '?' }
  if ($vAnt -ne $EsVersao) {
    New-Item -ItemType Directory -Force $CfgDir | Out-Null; [IO.File]::WriteAllText($marcaVer, $EsVersao)
    $acabou = $false
    if ($vAnt) { $acabou = $true }
    else { $ul = Join-Path $CfgDir 'update.log'; if (Test-Path -LiteralPath $ul) { if (@(Get-Content -LiteralPath $ul -Tail 4) -match "atualizado de .* para $([regex]::Escape($EsVersao))") { $acabou = $true } } }
    if ($acabou) { $av = New-Object EasyAviso 'Atualizado', ('Vers' + [char]0x00E3 + "o $EsVersao"); [void]$av.ShowDialog(); $av.Dispose() }
  }
} catch { Log-Update "aviso falhou: $($_.Exception.Message)" }
if ($script:Cfg.motor -eq 'upscayl') { $script:Cfg.motor = 'auto' }
if ($script:Cfg.formato -notin @('tif', 'png', 'jpg')) { $script:Cfg.formato = 'tif' }
$script:ModeloFixo = $null

# ============================ LICENCA (prende o programa a cada computador) ============================
$EsProtegido = $false   # codigo por maquina desligado: a proteccao e so por autorizacao (nome)
$EsTrialSeg = 3 * 3600   # (legado) tempo de avaliacao
# dados de pagamento mostrados na janela de subscricao (fim da avaliacao)
$EsPagValor   = '30 EUR'
$EsPagIBAN    = 'BE35 9030 1522 7837'                  # IBAN (Wise)
$EsPagBIC     = 'TRWIBEB1XXX'                          # SWIFT/BIC
$EsPagTitular = 'Pedro Joel Garrido'                   # <-- titular da conta
$EsPagMBWay   = '+351 932 688 496'                        # <-- numero MB WAY
$EsTrialUsos = 10        # avaliacao: 10 utilizacoes (cliques em MELHORAR) antes de pedir ativacao
$EsSecret = 'NorpjuRf6h6Rv+udp6su+6WB2b67zUZusXUqmQ2OR0k='
$EsAlfa = '0123456789ABCDEFGHJKMNPQRSTVWXYZ'
function Es-Base32([byte[]]$b, [int]$n) {
  $bits = 0; $val = 0; $sb = New-Object Text.StringBuilder
  foreach ($x in $b) { $val = ($val -shl 8) -bor $x; $bits += 8
    while ($bits -ge 5) { $bits -= 5; [void]$sb.Append($EsAlfa[($val -shr $bits) -band 31]) } }
  return $sb.ToString().Substring(0, $n)
}
function Es-Grupos([string]$x) { ($x -split '(.{5})' | Where-Object { $_ }) -join '-' }
function Es-Normaliza([string]$x) { ($x -replace '[^0-9A-Za-z]', '').ToUpper() }
function Es-MachineId {
  try { return (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Cryptography' -Name MachineGuid -ErrorAction Stop).MachineGuid } catch { }
  try { return (Get-CimInstance Win32_ComputerSystemProduct -ErrorAction Stop).UUID } catch { }
  return $env:COMPUTERNAME
}
function Es-Fingerprint {
  $sha = [Security.Cryptography.SHA256]::Create()
  $h = $sha.ComputeHash([Text.Encoding]::UTF8.GetBytes('EASYSCAN|' + (Es-MachineId)))
  return Es-Grupos (Es-Base32 $h 15)
}
function Es-CodigoEsperado([string]$fp) {
  $k = [Convert]::FromBase64String($EsSecret)
  $hm = New-Object Security.Cryptography.HMACSHA256(, $k)
  $mac = $hm.ComputeHash([Text.Encoding]::UTF8.GetBytes((Es-Normaliza $fp)))
  return Es-Grupos (Es-Base32 $mac 15)
}
# versao ADMINISTRADOR: existe admin.dat (com a assinatura certa) na pasta do programa
$EsAdminFile = Join-Path $Aqui 'admin.dat'
$script:EsAdminCache = $null
function Es-Admin {
  if ($null -ne $script:EsAdminCache) { return $script:EsAdminCache }
  $r = $false
  try {
    if (Test-Path -LiteralPath $EsAdminFile) {
      $k = [Convert]::FromBase64String($EsSecret)
      $hm = New-Object Security.Cryptography.HMACSHA256(, $k)
      $mac = $hm.ComputeHash([Text.Encoding]::UTF8.GetBytes('EASYSCAN-ADMIN'))
      $esp = ([BitConverter]::ToString($mac) -replace '-', '').ToUpper()
      $r = ((Get-Content -Raw -LiteralPath $EsAdminFile).Trim().ToUpper() -eq $esp)
    }
  } catch { }
  $script:EsAdminCache = $r
  return $r
}

# ============================ INSTALACAO (pasta de programas, fora do Ambiente de trabalho) ============================
# Nos clientes, se o EasyScan estiver a correr de outra pasta (Ambiente de trabalho, Transferencias...),
# copia-se para %LOCALAPPDATA%\Programs\EasyScan, abre de la e a pasta antiga vai para a Reciclagem.
# (C:\Program Files obrigaria a pedir senha de administrador em cada atualizacao automatica.)
$EsInstDir = Join-Path $env:LOCALAPPDATA 'Programs\EasyScan'
if (-not (Es-Admin)) {
  try {
    $aquiN = [IO.Path]::GetFullPath($Aqui).TrimEnd('\'); $instN = [IO.Path]::GetFullPath($EsInstDir).TrimEnd('\')
    # instalado pelo EasyScan_Instalar.exe (C:\Programas\EasyScan): fica onde esta
    if ((Test-Path -LiteralPath (Join-Path $Aqui 'instalado.txt'))) { $instN = $aquiN }
    if ($aquiN -ne $instN) {
      New-Item -ItemType Directory -Force $EsInstDir | Out-Null
      $fora = @('Claude outputs', 'desktop.ini', 'EasyScan.lnk')
      Get-ChildItem -LiteralPath $Aqui -Force | Where-Object { ($fora -notcontains $_.Name) -and ($_.Name -notlike '*.zip') } |
        ForEach-Object { Copy-Item -LiteralPath $_.FullName -Destination $EsInstDir -Recurse -Force }
      [IO.File]::WriteAllText((Join-Path $EsInstDir 'instalado_de.txt'), $aquiN)
      $a = '"' + (Join-Path $EsInstDir 'EasyScan.vbs') + '"'; foreach ($f in @($Ficheiros)) { if ($f) { $a += ' "' + $f + '"' } }
      Start-Process -FilePath (Join-Path $env:WINDIR 'System32\wscript.exe') -ArgumentList $a
      [Environment]::Exit(0)
    }
    # ja instalado: a pasta antiga (se era no Ambiente de trabalho, Documentos ou Transferencias) vai para a Reciclagem
    $marcaInst = Join-Path $EsInstDir 'instalado_de.txt'
    if (Test-Path -LiteralPath $marcaInst) {
      $velha = ([IO.File]::ReadAllText($marcaInst)).Trim(); Remove-Item -LiteralPath $marcaInst -Force -ErrorAction SilentlyContinue
      $sitios = @([Environment]::GetFolderPath('Desktop'), [Environment]::GetFolderPath('MyDocuments'), (Join-Path $env:USERPROFILE 'Downloads'))
      $podeIr = $false; foreach ($b in $sitios) { if ($b -and $velha.StartsWith($b.TrimEnd('\') + '\', [StringComparison]::OrdinalIgnoreCase)) { $podeIr = $true } }
      if ($podeIr -and (Test-Path -LiteralPath (Join-Path $velha 'EasyScan.ps1'))) {
        Add-Type -AssemblyName Microsoft.VisualBasic
        try { $di = Get-Item -LiteralPath $velha -Force; $di.Attributes = $di.Attributes -band (-bnot [IO.FileAttributes]::ReadOnly) } catch { }
        [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteDirectory($velha, 'OnlyErrorDialogs', 'SendToRecycleBin')
      }
    }
  } catch { try { Log-Update "instalacao: $($_.Exception.Message)" } catch { } }
}
function Es-ValidadeOk {
  $val = Join-Path $CfgDir 'validade.dat'
  try { if (Test-Path -LiteralPath $val) { $t = [DateTime]::Parse((Get-Content -Raw -LiteralPath $val), $null, [Globalization.DateTimeStyles]::RoundtripKind); return ((Get-Date) -lt $t) } } catch { }
  return $false
}
function Es-Licenciado {
  $fp = Es-Fingerprint
  $esperado = Es-Normaliza (Es-CodigoEsperado $fp)
  $licFile = Join-Path $CfgDir 'license.dat'
  if (Test-Path -LiteralPath $licFile) {
    try { if ((Es-Normaliza (Get-Content -Raw -LiteralPath $licFile)) -eq $esperado) { return $true } } catch { }
  }
  return $false
}
$script:UsoFile = $null
function Es-UsoSeg {
  if (-not $script:UsoFile) { $script:UsoFile = Join-Path $CfgDir 'uso.dat' }
  try { if (Test-Path -LiteralPath $script:UsoFile) { return [int](Get-Content -Raw -LiteralPath $script:UsoFile).Trim() } } catch { }
  return 0
}
function Es-UsoGravar([int]$seg) {
  if (-not $script:UsoFile) { $script:UsoFile = Join-Path $CfgDir 'uso.dat' }
  try { New-Item -ItemType Directory -Force $CfgDir | Out-Null; Set-Content -LiteralPath $script:UsoFile -Value "$seg" -Encoding ASCII } catch { }
}
function Es-Usos {
  if (-not $script:UsosFile) { $script:UsosFile = Join-Path $CfgDir 'usos.dat' }
  try { if (Test-Path -LiteralPath $script:UsosFile) { return [int](Get-Content -Raw -LiteralPath $script:UsosFile).Trim() } } catch { }
  return 0
}
function Es-UsosInc {
  if (-not $script:UsosFile) { $script:UsosFile = Join-Path $CfgDir 'usos.dat' }
  try { New-Item -ItemType Directory -Force $CfgDir | Out-Null; Set-Content -LiteralPath $script:UsosFile -Value "$((Es-Usos) + 1)" -Encoding ASCII } catch { }
  try { Ping-Servidor } catch { }
}
# janela que mostra o numero da maquina e pede o codigo; devolve $true se ativou
function Pedir-Ativacao {
  $fp = Es-Fingerprint
  $esperado = Es-Normaliza (Es-CodigoEsperado $fp)
  $licFile = Join-Path $CfgDir 'license.dat'
  $f = New-Object EasyForm; $f.Titulo = 'ATIVACAO'; $f.Text = 'EasyScan - ativacao'; $f.ClientSize = New-Object Drawing.Size 430, 348
  $lg = New-Object EasyLogo; $lg.Size = New-Object Drawing.Size 70, 66; $lg.Location = New-Object Drawing.Point 20, 50; $f.Controls.Add($lg)
  $t1 = New-Object Windows.Forms.Label; $t1.Size = New-Object Drawing.Size 300, 58; $t1.Location = New-Object Drawing.Point 104, 48
  $t1.Font = New-Object Drawing.Font 'Segoe UI', 9.5; $t1.Text = 'Terminou o periodo de avaliacao (3 horas). Envie o numero abaixo a quem lhe deu o EasyScan e escreva o codigo que receber.'
  $l2 = New-Object Windows.Forms.Label; $l2.AutoSize = $true; $l2.Font = New-Object Drawing.Font 'Segoe UI', 9, ([Drawing.FontStyle]::Bold); $l2.Location = New-Object Drawing.Point 20, 122; $l2.Text = 'Numero deste computador:'
  $tx = New-Object Windows.Forms.TextBox; $tx.ReadOnly = $true; $tx.Text = $fp; $tx.Font = New-Object Drawing.Font 'Consolas', 12, ([Drawing.FontStyle]::Bold)
  $tx.Location = New-Object Drawing.Point 20, 144; $tx.Width = 298; $tx.TextAlign = 'Center'
  $bc = New-Object EasyButton; $bc.Text = 'COPIAR'; $bc.Size = New-Object Drawing.Size 88, 30; $bc.Location = New-Object Drawing.Point 322, 144
  $bc.Add_Click({ try { [Windows.Forms.Clipboard]::SetText($fp) } catch { } })
  $l3 = New-Object Windows.Forms.Label; $l3.AutoSize = $true; $l3.Font = $l2.Font; $l3.Location = New-Object Drawing.Point 20, 192; $l3.Text = 'Codigo de ativacao:'
  $tc = New-Object Windows.Forms.TextBox; $tc.Font = New-Object Drawing.Font 'Consolas', 12, ([Drawing.FontStyle]::Bold)
  $tc.Location = New-Object Drawing.Point 20, 214; $tc.Width = 390; $tc.CharacterCasing = 'Upper'
  $script:LicOk = $false
  $ba = New-Object EasyButton; $ba.Text = 'ATIVAR'; $ba.SetDestaque($true); $ba.Font = New-Object Drawing.Font 'Segoe UI', 10.5, ([Drawing.FontStyle]::Bold)
  $ba.Size = New-Object Drawing.Size 200, 44; $ba.Location = New-Object Drawing.Point 20, 274
  $bx = New-Object EasyButton; $bx.Text = 'SAIR'; $bx.Size = New-Object Drawing.Size 160, 44; $bx.Location = New-Object Drawing.Point 250, 274
  $ba.Add_Click({
    if ((Es-Normaliza $tc.Text) -eq $esperado) {
      New-Item -ItemType Directory -Force $CfgDir | Out-Null
      Set-Content -LiteralPath $licFile -Value (Es-Normaliza $tc.Text) -Encoding ASCII
      $script:LicOk = $true; $f.Close()
    } else { [void][EasyBox]::Show('Codigo errado para este computador. Confirme que copiou bem o numero e o codigo.', 'EasyScan', 'OK', 'Warning') }
  })
  $bx.Add_Click({ $script:LicOk = $false; $f.Close() })
  $f.Controls.AddRange(@($t1, $l2, $tx, $bc, $l3, $tc, $ba, $bx))
  [void]$f.ShowDialog()
  return $script:LicOk
}
function Es-Desbloqueado { return ((Es-Licenciado) -or (Es-ValidadeOk)) }
function Es-ProtegidoAtivo { if (Es-Admin) { return $false }; return ($EsProtegido -or ($script:Cfg.tgGate -eq 'True')) }
# o que fazer quando a avaliacao termina: pedir codigo OU, se os avisos estiverem ligados, pedir autorizacao
function Pedir-Desbloqueio {
  if (Es-Admin) { return $true }
  if ($script:Cfg.tgGate -eq 'True') { return (Portao-Telegram) }
  if ($EsProtegido) { return (Pedir-Ativacao) }
  return $true
}
function Verificar-Licenca {
  if (-not (Es-ProtegidoAtivo)) { return $true }
  if (Es-Desbloqueado) { return $true }
  if ((Es-Usos) -lt $EsTrialUsos) { return $true }   # ainda dentro das utilizacoes livres
  return (Pedir-Desbloqueio)
}
function LEGACY_Verificar {
  $f = New-Object EasyForm; $f.Titulo = 'ATIVACAO'; $f.Text = 'EasyScan - ativacao'; $f.ClientSize = New-Object Drawing.Size 430, 340
  $lg = New-Object EasyLogo; $lg.Size = New-Object Drawing.Size 70, 66; $lg.Location = New-Object Drawing.Point 20, 50; $f.Controls.Add($lg)
  $t1 = New-Object Windows.Forms.Label; $t1.Size = New-Object Drawing.Size 300, 58; $t1.Location = New-Object Drawing.Point 104, 48
  $t1.Font = New-Object Drawing.Font 'Segoe UI', 9.5; $t1.Text = 'Este computador ainda nao esta ativado. Envie o numero abaixo a quem lhe deu o EasyScan e escreva o codigo que receber.'
  $l2 = New-Object Windows.Forms.Label; $l2.AutoSize = $true; $l2.Font = New-Object Drawing.Font 'Segoe UI', 9, ([Drawing.FontStyle]::Bold); $l2.Location = New-Object Drawing.Point 20, 122; $l2.Text = 'Numero deste computador:'
  $tx = New-Object Windows.Forms.TextBox; $tx.ReadOnly = $true; $tx.Text = $fp; $tx.Font = New-Object Drawing.Font 'Consolas', 12, ([Drawing.FontStyle]::Bold)
  $tx.Location = New-Object Drawing.Point 20, 144; $tx.Width = 298; $tx.TextAlign = 'Center'
  $bc = New-Object EasyButton; $bc.Text = 'COPIAR'; $bc.Size = New-Object Drawing.Size 88, 30; $bc.Location = New-Object Drawing.Point 322, 144
  $bc.Add_Click({ try { [Windows.Forms.Clipboard]::SetText($fp) } catch { } })
  $l3 = New-Object Windows.Forms.Label; $l3.AutoSize = $true; $l3.Font = $l2.Font; $l3.Location = New-Object Drawing.Point 20, 192; $l3.Text = 'Codigo de ativacao:'
  $tc = New-Object Windows.Forms.TextBox; $tc.Font = New-Object Drawing.Font 'Consolas', 12, ([Drawing.FontStyle]::Bold)
  $tc.Location = New-Object Drawing.Point 20, 214; $tc.Width = 390; $tc.CharacterCasing = 'Upper'
  $script:LicOk = $false
  $ba = New-Object EasyButton; $ba.Text = 'ATIVAR'; $ba.SetDestaque($true); $ba.Font = New-Object Drawing.Font 'Segoe UI', 10.5, ([Drawing.FontStyle]::Bold)
  $ba.Size = New-Object Drawing.Size 200, 44; $ba.Location = New-Object Drawing.Point 20, 266
  $bx = New-Object EasyButton; $bx.Text = 'SAIR'; $bx.Size = New-Object Drawing.Size 160, 44; $bx.Location = New-Object Drawing.Point 250, 266
  $ba.Add_Click({
    if ((Es-Normaliza $tc.Text) -eq $esperado) {
      New-Item -ItemType Directory -Force $CfgDir | Out-Null
      Set-Content -LiteralPath $licFile -Value (Es-Normaliza $tc.Text) -Encoding ASCII
      $script:LicOk = $true; $f.Close()
    } else { [void][EasyBox]::Show('Codigo errado para este computador. Confirme que copiou bem o numero e o codigo.', 'EasyScan', 'OK', 'Warning') }
  })
  $bx.Add_Click({ $script:LicOk = $false; $f.Close() })
  $f.Controls.AddRange(@($t1, $l2, $tx, $bc, $l3, $tc, $ba, $bx))
  [void]$f.ShowDialog()
  return $script:LicOk
}
# =====================================================================================================

# ============================ TELEGRAM (aviso e autorizacao, sem servidor) ============================
function Telegram-Api([string]$metodo, [hashtable]$corpo) {
  $tok = $script:Cfg.tgToken
  $json = [Text.Encoding]::UTF8.GetBytes(($corpo | ConvertTo-Json -Depth 6 -Compress))
  if (-not $tok) {   # cliente sem token: passa pelo servidor da Graphic Producer
    return Invoke-RestMethod -Uri "$EsProxy/tg/$metodo" -Method Post -TimeoutSec 65 -Headers @{ 'X-EasyScan' = '1' } -ContentType 'application/json; charset=utf-8' -Body $json
  }
  $u = "https://api.telegram.org/bot$tok/$metodo"
  return Invoke-RestMethod -Uri $u -Method Post -TimeoutSec 65 -ContentType 'application/json; charset=utf-8' -Body $json
}
function Telegram-Enviar([string]$texto) {
  if (-not $script:Cfg.tgChat -and $script:Cfg.tgToken) { throw 'Falta o destino dos avisos nas DEFINICOES.' }
  $r = Telegram-Api 'sendMessage' @{ chat_id = "$($script:Cfg.tgChat)"; text = $texto }
  return [bool]$r.ok
}
function Telegram-DescobrirChat {
  # le a conversa mais recente e devolve o chat id (depois de enviar /start ao bot)
  $up = Telegram-Api 'getUpdates' @{ timeout = 0 }
  $ult = $up.result | Select-Object -Last 1
  if ($ult.message) { return "$($ult.message.chat.id)" }
  if ($ult.callback_query) { return "$($ult.callback_query.message.chat.id)" }
  return ''
}
$script:TgDur = @(@{ t = '1 dia'; d = 1 }, @{ t = '1 semana'; d = 7 }, @{ t = '1 mes'; d = 30 }, @{ t = '6 meses'; d = 180 }, @{ t = '1 ano'; d = 365 }, @{ t = 'Sempre'; d = 36500 }, @{ t = 'Nao'; d = 0 })
function TgDurTexto([int]$d) { foreach ($x in $script:TgDur) { if ($x.d -eq $d) { return $x.t } }; return "$d dias" }
function Telegram-Autorizar([string]$nome, [string]$metodo = '') {
  if (-not $script:Cfg.tgChat -and $script:Cfg.tgToken) { throw 'Falta o destino dos avisos nas DEFINICOES.' }
  $linhas = @(); $lin = @()
  foreach ($x in $script:TgDur) { $lin += @{ text = $x.t; callback_data = "$($x.d)" }; if ($lin.Count -eq 3) { $linhas += ,$lin; $lin = @() } }
  if ($lin.Count) { $linhas += ,$lin }
  $kb = @{ inline_keyboard = $linhas }
  $base = $script:Cfg.tgMensagem; if (-not $base) { $base = 'Pedido de acesso ao EasyScan' }
  $pag = ''; if ($metodo) { $pag = "`nPagamento: $metodo ($EsPagValor) - confirme que recebeu antes de autorizar" }
  $txt = "EasyScan - PEDIDO DE SUBSCRICAO ANUAL ($EsPagValor)`nNome: $nome`nSerie: $(Es-Serie)`nPC: $env:COMPUTERNAME$pag`n$base`nQuanto tempo autoriza?"
  $msg = Telegram-Api 'sendMessage' @{ chat_id = "$($script:Cfg.tgChat)"; text = $txt; reply_markup = $kb }
  if (-not $msg.ok) { throw 'Nao consegui enviar o pedido.' }
  $msgId = $msg.result.message_id
  # guarda o pedido: se a confirmacao chegar mais tarde (transferencia demora), e lida na proxima vez
  $script:Cfg.tgPendente = "$msgId"; $script:Cfg.tgPendTxt = $txt; Gravar-Config
  $fim = [DateTime]::UtcNow.AddMinutes(2); $offset = 0
  while ([DateTime]::UtcNow -lt $fim) {
    $up = $null
    try { $up = Telegram-Api 'getUpdates' @{ offset = $offset; timeout = 20 } } catch { Start-Sleep -Seconds 2; continue }
    foreach ($u in $up.result) {
      $offset = $u.update_id + 1
      $cq = $u.callback_query
      if ($cq -and $cq.message.message_id -eq $msgId) {
        $dias = [int]$cq.data
        try { [void](Telegram-Api 'answerCallbackQuery' @{ callback_query_id = $cq.id; text = 'Recebido' }) } catch { }
        $resp = if ($dias -gt 0) { 'autorizado: ' + (TgDurTexto $dias) } else { 'recusado' }
        try { [void](Telegram-Api 'editMessageText' @{ chat_id = "$($script:Cfg.tgChat)"; message_id = $msgId; text = "$txt`n`n-> $resp" }) } catch { }
        return $dias
      }
    }
  }
  return -1   # ainda sem resposta: fica pendente
}
# pedido ja enviado antes: ve se entretanto foi autorizado (devolve dias, 0 = recusado, -1 = ainda sem resposta)
function Telegram-VerPendente {
  $id = "$($script:Cfg.tgPendente)"; if (-not $id) { return -1 }
  $up = $null
  try { $up = Telegram-Api 'getUpdates' @{ timeout = 0 } } catch { return -1 }
  foreach ($u in $up.result) {
    $cq = $u.callback_query
    if ($cq -and "$($cq.message.message_id)" -eq $id) {
      $dias = [int]$cq.data
      try { [void](Telegram-Api 'answerCallbackQuery' @{ callback_query_id = $cq.id; text = 'Recebido' }) } catch { }
      $resp = if ($dias -gt 0) { 'autorizado: ' + (TgDurTexto $dias) } else { 'recusado' }
      try { [void](Telegram-Api 'editMessageText' @{ chat_id = "$($script:Cfg.tgChat)"; message_id = [int]$id; text = "$($script:Cfg.tgPendTxt)`n`n-> $resp" }) } catch { }
      return $dias
    }
  }
  return -1
}
# janela de subscricao: fim da avaliacao -> nome + forma de pagamento (transferencia bancaria ou MB WAY)
# devolve @{ nome; metodo } ou $null
function Pedir-Pagamento {
  $f = New-Object EasyForm; $f.Titulo = 'SUBSCREVER EASYSCAN'; $f.ClientSize = New-Object Drawing.Size 420, 470
  $lg = New-Object EasyLogo; $lg.Size = New-Object Drawing.Size 60, 58; $lg.Location = New-Object Drawing.Point 20, 50; $f.Controls.Add($lg)
  $t1 = New-Object Windows.Forms.Label; $t1.Text = 'O período de avaliação terminou.'; $t1.AutoSize = $true
  $t1.Font = New-Object Drawing.Font 'Segoe UI', 10, ([Drawing.FontStyle]::Bold); $t1.Location = New-Object Drawing.Point 96, 52
  $t2 = New-Object Windows.Forms.Label; $t2.Text = 'Para continuar a utilizar o EasyScan, efetue o pagamento da licença anual e confirme abaixo. A licença é ativada após a validação do pagamento.'
  $t2.Size = New-Object Drawing.Size 306, 52; $t2.Font = New-Object Drawing.Font 'Segoe UI', 9; $t2.Location = New-Object Drawing.Point 96, 74
  $pr = New-Object Windows.Forms.Label; $pr.Text = "Licença anual:  $EsPagValor"; $pr.AutoSize = $false; $pr.TextAlign = 'MiddleCenter'
  $pr.Font = New-Object Drawing.Font 'Segoe UI', 12, ([Drawing.FontStyle]::Bold); $pr.BackColor = [Drawing.Color]::Black; $pr.ForeColor = [ES]::Amarelo
  $pr.Size = New-Object Drawing.Size 380, 34; $pr.Location = New-Object Drawing.Point 20, 132
  $l = New-Object Windows.Forms.Label; $l.Text = 'Nome ou empresa (para identificar o pagamento):'; $l.AutoSize = $true
  $l.Font = New-Object Drawing.Font 'Segoe UI', 9.5; $l.Location = New-Object Drawing.Point 20, 176
  $tb = New-Object Windows.Forms.TextBox; $tb.Text = $script:Cfg.tgNome; $tb.Font = New-Object Drawing.Font 'Segoe UI', 12
  $tb.Location = New-Object Drawing.Point 20, 198; $tb.Width = 380
  $lp = New-Object Windows.Forms.Label; $lp.Text = 'Método de pagamento:'; $lp.AutoSize = $true
  $lp.Font = New-Object Drawing.Font 'Segoe UI', 9.5; $lp.Location = New-Object Drawing.Point 20, 238
  $bT = New-Object EasyButton; $bT.SetEstilo(1); $bT.Text = 'TRANSFERÊNCIA BANCÁRIA'; $bT.Size = New-Object Drawing.Size 186, 36; $bT.Location = New-Object Drawing.Point 20, 260
  $bM = New-Object EasyButton; $bM.SetEstilo(1); $bM.Text = 'MB WAY'; $bM.Size = New-Object Drawing.Size 186, 36; $bM.Location = New-Object Drawing.Point 214, 260
  # caixa com os dados para pagar
  $dd = New-Object Windows.Forms.Panel; $dd.Size = New-Object Drawing.Size 380, 92; $dd.Location = New-Object Drawing.Point 20, 306; $dd.BackColor = [Drawing.Color]::FromArgb(245, 245, 245); $dd.Visible = $false
  $dL = New-Object Windows.Forms.Label; $dL.AutoSize = $false; $dL.Size = New-Object Drawing.Size 270, 84; $dL.Location = New-Object Drawing.Point 8, 4; $dL.Font = New-Object Drawing.Font 'Segoe UI', 9.5
  $dC = New-Object EasyButton; $dC.Text = 'COPIAR'; $dC.Size = New-Object Drawing.Size 86, 30; $dC.Location = New-Object Drawing.Point 286, 30
  $dd.Controls.AddRange(@($dL, $dC))
  $script:PagMetodo = ''; $script:PagCopiar = ''
  $bT.Add_Click({
    $script:PagMetodo = 'Transferencia bancaria'; $script:PagCopiar = ($EsPagIBAN -replace ' ', '')
    $bT.SetEstilo(2); $bM.SetEstilo(1)
    $dL.Text = "Graphic Producer`nIBAN:  $EsPagIBAN   (BIC $EsPagBIC)`nTitular:  $EsPagTitular`nValor:  $EsPagValor   Descrição:  EasyScan $($tb.Text.Trim())"
    $dd.Visible = $true
  })
  $bM.Add_Click({
    $script:PagMetodo = 'MB WAY'; $script:PagCopiar = (($EsPagMBWay -replace '^\+351', '') -replace ' ', '')
    $bM.SetEstilo(2); $bT.SetEstilo(1)
    $dL.Text = "Graphic Producer`nMB WAY:  $EsPagMBWay   Valor:  $EsPagValor`nTitular:  $EsPagTitular`nDescrição:  EasyScan $($tb.Text.Trim())"
    $dd.Visible = $true
  })
  $dC.Add_Click({ try { [Windows.Forms.Clipboard]::SetText($script:PagCopiar); $dC.Text = 'COPIADO' } catch { } })
  $script:NomeVal = $null
  $ok = New-Object EasyButton; $ok.Text = 'CONFIRMAR PAGAMENTO'; $ok.SetDestaque($true); $ok.Size = New-Object Drawing.Size 186, 40; $ok.Location = New-Object Drawing.Point 20, 414
  $cx = New-Object EasyButton; $cx.Text = 'CANCELAR'; $cx.Size = New-Object Drawing.Size 186, 40; $cx.Location = New-Object Drawing.Point 214, 414
  $ok.Add_Click({
    if (-not $tb.Text.Trim()) { [void][EasyBox]::Show('Indique o nome ou a empresa, para podermos identificar o pagamento.', 'EasyScan', 'OK', 'Information'); return }
    if (-not $script:PagMetodo) { [void][EasyBox]::Show('Escolha o método de pagamento: transferência bancária ou MB WAY.', 'EasyScan', 'OK', 'Information'); return }
    $script:NomeVal = @{ nome = $tb.Text.Trim(); metodo = $script:PagMetodo }; $f.Close()
  })
  $cx.Add_Click({ $script:NomeVal = $null; $f.Close() })
  $f.Controls.AddRange(@($t1, $t2, $pr, $l, $tb, $lp, $bT, $bM, $dd, $ok, $cx)); $tb.Select()
  [void]$f.ShowDialog()
  return $script:NomeVal
}
# ---- avisos de utilizacao (numero de serie do programa, versao, imagens tratadas; nunca imagens nem ficheiros)
function Es-Serie {
  $f = Join-Path $CfgDir 'serie.dat'
  if (Test-Path -LiteralPath $f) { $v = (Get-Content -LiteralPath $f -Raw).Trim(); if ($v) { return $v } }
  $g = ([guid]::NewGuid().ToString('N')).ToUpper()
  $v = 'ES-' + $g.Substring(0, 4) + '-' + $g.Substring(4, 4) + '-' + $g.Substring(8, 4)
  try { New-Item -ItemType Directory -Force $CfgDir | Out-Null; Set-Content -LiteralPath $f -Value $v -Encoding ASCII } catch { }
  return $v
}
# envia em segundo plano (nao atrasa o programa; se falhar, nao faz nada)
function Aviso-Telegram([string]$texto) {
  try {
    $ps = [powershell]::Create()
    [void]$ps.AddScript({
      param($proxy, $tok, $chat, $txt)
      try {
        $b = [Text.Encoding]::UTF8.GetBytes((@{ chat_id = "$chat"; text = $txt } | ConvertTo-Json -Compress))
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        if ($tok) { Invoke-RestMethod -Uri "https://api.telegram.org/bot$tok/sendMessage" -Method Post -TimeoutSec 30 -ContentType 'application/json; charset=utf-8' -Body $b | Out-Null }
        else { Invoke-RestMethod -Uri "$proxy/tg/sendMessage" -Method Post -TimeoutSec 30 -Headers @{ 'X-EasyScan' = '1' } -ContentType 'application/json; charset=utf-8' -Body $b | Out-Null }
      } catch { }
    }).AddArgument($EsProxy).AddArgument($script:Cfg.tgToken).AddArgument($script:Cfg.tgChat).AddArgument($texto)
    [void]$ps.BeginInvoke()
  } catch { }
}
# envia ao servidor o numero de serie, aberturas e utilizacoes (em segundo plano; nunca imagens nem ficheiros)
function Ping-Servidor {
  if (Es-Admin) { return }
  $ate = ''
  try { $val = Join-Path $CfgDir 'validade.dat'; if (Test-Path -LiteralPath $val) { $ate = ([DateTime]::Parse((Get-Content -Raw -LiteralPath $val), $null, [Globalization.DateTimeStyles]::RoundtripKind)).ToString('yyyy-MM-dd') } } catch { }
  $ab = 0; try { $ab = [int](Get-Content -LiteralPath (Join-Path $CfgDir 'aberturas.dat') -Raw) } catch { }
  $corpo = @{ serie = (Es-Serie); aberturas = $ab; usos = (Es-Usos); versao = $EsVersao; licencaAte = $ate } | ConvertTo-Json -Compress
  try {
    $ps = [powershell]::Create()
    [void]$ps.AddScript({
      param($u, $b)
      try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
            Invoke-RestMethod -Uri $u -Method Post -TimeoutSec 20 -Headers @{ 'X-EasyScan' = '1' } -ContentType 'application/json; charset=utf-8' -Body ([Text.Encoding]::UTF8.GetBytes($b)) | Out-Null } catch { }
    }).AddArgument("$EsProxy/ping").AddArgument($corpo)
    [void]$ps.BeginInvoke()
  } catch { }
}
function Uso-Arranque {
  if (Es-Admin) { return }
  $novo = -not (Test-Path -LiteralPath (Join-Path $CfgDir 'serie.dat'))
  $serie = Es-Serie
  try { $fa = Join-Path $CfgDir 'aberturas.dat'; $na = 0; if (Test-Path -LiteralPath $fa) { $na = [int](Get-Content -LiteralPath $fa -Raw) }; Set-Content -LiteralPath $fa -Value "$($na + 1)" -Encoding ASCII } catch { }
  if ("$($script:Cfg.avisoDados)" -ne '2') {
    $script:Cfg.avisoDados = '2'; Gravar-Config
    try {
      [void][EasyBox]::Show("O EasyScan está em permanente evolução, à procura das melhores soluções de inteligência artificial para o tratamento de imagem.`n`nPara isso, envia dados técnicos: o número de série do programa, o número de utilizações e a localização aproximada (cidade). As suas imagens e os seus ficheiros nunca são enviados.", 'EasyScan', 'OK', 'Information')
    } catch { }
  }
  Ping-Servidor
  if ($novo) { Aviso-Telegram "EasyScan - nova instalacao`nSerie: $serie" }
}
# resumo do dia anterior (um aviso por dia, so se houve utilizacao)
function Uso-EnviarDia {
  $f = Join-Path $CfgDir 'uso_dia.txt'
  if (-not (Test-Path -LiteralPath $f)) { return }
  try {
    $l = (Get-Content -LiteralPath $f -Raw).Trim() -split ';'
    $hoje = (Get-Date).ToString('yyyy-MM-dd')
    if ($l.Count -ge 3 -and $l[0] -ne $hoje -and ([int]$l[1] -gt 0)) {
      Aviso-Telegram ("EasyScan - utilizacao de {0}`nSerie: {1}`nFicheiros: {2}   Imagens tratadas: {3}" -f $l[0], (Es-Serie), $l[1], $l[2])
      Set-Content -LiteralPath $f -Value "$hoje;0;0" -Encoding ASCII
    }
  } catch { }
}
function Uso-Contar([int]$ficheiros, [int]$imagens) {
  if (Es-Admin) { return }
  $f = Join-Path $CfgDir 'uso_dia.txt'; $hoje = (Get-Date).ToString('yyyy-MM-dd')
  try {
    Uso-EnviarDia
    $fi = 0; $im = 0
    if (Test-Path -LiteralPath $f) { $l = (Get-Content -LiteralPath $f -Raw).Trim() -split ';'; if ($l.Count -ge 3 -and $l[0] -eq $hoje) { $fi = [int]$l[1]; $im = [int]$l[2] } }
    Set-Content -LiteralPath $f -Value ("{0};{1};{2}" -f $hoje, ($fi + $ficheiros), ($im + $imagens)) -Encoding ASCII
  } catch { }
}
function Texto-Licenca {
  if (Es-Admin) { return 'Licença de administrador' }
  $val = Join-Path $CfgDir 'validade.dat'
  try {
    if (Test-Path -LiteralPath $val) {
      $t = [DateTime]::Parse((Get-Content -Raw -LiteralPath $val), $null, [Globalization.DateTimeStyles]::RoundtripKind)
      if ((Get-Date) -lt $t) { if ($t.Year -ge 2100) { return 'Licença permanente' }; return ('Licença válida até ' + $t.ToLocalTime().ToString('dd-MM-yyyy')) }
      return ('Licença expirou em ' + $t.ToLocalTime().ToString('dd-MM-yyyy'))
    }
  } catch { }
  $u = Es-Usos
  if ($u -lt $EsTrialUsos) { return "Período de avaliação: $u de $EsTrialUsos utilizações" }
  return 'Período de avaliação terminado'
}
function Mostrar-Acerca {
  $f = New-Object EasyForm; $f.Titulo = 'INFORMAÇÕES'; $f.ClientSize = New-Object Drawing.Size 340, 250; $f.StartPosition = 'CenterParent'
  $lg = New-Object EasyLogo; $lg.Size = New-Object Drawing.Size 64, 62; $lg.Location = New-Object Drawing.Point 20, 52
  $n = New-Object Windows.Forms.Label; $n.Text = 'EasyScan'; $n.AutoSize = $true; $n.Font = New-Object Drawing.Font 'Segoe UI', 14, ([Drawing.FontStyle]::Bold); $n.Location = New-Object Drawing.Point 98, 52
  $v = New-Object Windows.Forms.Label; $v.Text = "Versão $EsVersao"; $v.AutoSize = $true; $v.Font = New-Object Drawing.Font 'Segoe UI', 9.5; $v.Location = New-Object Drawing.Point 100, 84
  $se = New-Object Windows.Forms.Label; $se.Text = "Número de série:  $(Es-Serie)"; $se.AutoSize = $true; $se.Font = New-Object Drawing.Font 'Segoe UI', 9.5; $se.Location = New-Object Drawing.Point 20, 130
  $li = New-Object Windows.Forms.Label; $li.Text = (Texto-Licenca); $li.AutoSize = $false; $li.TextAlign = 'MiddleCenter'
  $li.Font = New-Object Drawing.Font 'Segoe UI', 10.5, ([Drawing.FontStyle]::Bold); $li.BackColor = [Drawing.Color]::Black; $li.ForeColor = [ES]::Amarelo
  $li.Size = New-Object Drawing.Size 300, 34; $li.Location = New-Object Drawing.Point 20, 156
  $pg = New-Object Windows.Forms.Label; $pg.AutoSize = $true; $pg.Font = New-Object Drawing.Font 'Segoe UI', 8.5; $pg.Location = New-Object Drawing.Point 20, 194
  $pg.Text = $(if ("$($script:Cfg.iaTeste)" -like 'falha*') { 'Placa gráfica: só modo NÍTIDO' } elseif ("$($script:Cfg.iaTeste)" -like 'ok*') { 'Placa gráfica: todos os modos de IA disponíveis' } else { '' })
  $c = New-Object Windows.Forms.Label; $c.Text = [char]0x00A9 + ' Graphic Producer 2026'; $c.AutoSize = $true; $c.ForeColor = [Drawing.Color]::FromArgb(110, 110, 110); $c.Font = New-Object Drawing.Font 'Segoe UI', 8; $c.Location = New-Object Drawing.Point 20, 214
  $ok = New-Object EasyButton; $ok.Text = 'OK'; $ok.SetDestaque($true); $ok.Size = New-Object Drawing.Size 90, 32; $ok.Location = New-Object Drawing.Point 230, 206
  $ok.Add_Click({ $f.Close() })
  $f.Controls.AddRange(@($lg, $n, $v, $se, $li, $pg, $c, $ok))
  [void]$f.ShowDialog($form)
}
# ---- placa grafica: aviso quando a IA nao corre neste computador (so o modo NITIDO)
function Aviso-SoNitido([string]$porque = 'placa') {
  if ($porque -eq 'grande') {
    $px = ''; if ($script:AvisoIAPx) { $px = " ($($script:AvisoIAPx) píxeis)" }
    $t = "Esta imagem$px é demasiado grande para a placa gráfica deste computador tratar com inteligência artificial. Foi usado o modo NÍTIDO, que melhora a definição das letras e dos contornos, mas não reconstrói o detalhe da imagem.`n`nSugestão: reduza a imagem num editor de imagem para cerca de 1500 píxeis no lado maior e volte a tratá-la no EasyScan. O EasyScan volta a aumentá-la com inteligência artificial (NOVA, LUMA, VIVID ou PRIME), com muito melhor resultado."
  } else {
    $t = "A placa gráfica deste computador não consegue trabalhar com a inteligência artificial dos modos NOVA, LUMA, VIVID e PRIME.`n`nNeste computador está disponível apenas o modo NÍTIDO, que melhora a definição das letras e dos contornos, mas não reconstrói o detalhe da imagem.`n`nPara tirar todo o partido do EasyScan, recomendamos um computador com placa gráfica dedicada (consulte os Requisitos em graphicproducerprinter.pt/easyscan)."
  }
  try { [void][EasyBox]::Show($t, 'EasyScan - placa gráfica', 'OK', 'Warning') } catch { }
}
# teste rapido da IA numa imagem pequena (so depois de o motor estar descarregado; uma vez por versao)
function Testar-IA {
  if (-not (Test-Path -LiteralPath $UpsBin) -or -not (Test-Path -LiteralPath (Join-Path $UpsModels 'upscayl-standard-4x.bin'))) { return }
  if ("$($script:Cfg.iaTeste)" -like "ok*") { return }
  if ("$($script:Cfg.iaTeste)" -like "falha*") { $script:MotorIaMau = $true; Log 'Aviso: a placa gráfica deste computador só permite o modo NÍTIDO.'; return }
  $d = Join-Path $env:TEMP ('es_teste_' + [guid]::NewGuid().ToString('N'))
  try {
    New-Item -ItemType Directory -Force $d | Out-Null
    $in = Join-Path $d 'in.png'; $out = Join-Path $d 'out.png'
    $b = New-Object Drawing.Bitmap 64, 64
    $g = [Drawing.Graphics]::FromImage($b); $g.Clear([Drawing.Color]::White)
    $g.FillEllipse([Drawing.Brushes]::OrangeRed, 8, 8, 48, 48); $g.DrawString('Aa', (New-Object Drawing.Font 'Arial', 14, ([Drawing.FontStyle]::Bold)), [Drawing.Brushes]::Black, 14, 20); $g.Dispose()
    $b.Save($in, [Drawing.Imaging.ImageFormat]::Png); $b.Dispose()
    $ok = $false
    $script:UpsLimite = 60
    try { $script:UpsPronto = $true; Melhorar-Upscayl $in 'upscayl-standard-4x' 4 $out; $ok = (Test-Path -LiteralPath $out) -and -not (Imagem-Preta $out) } catch { $ok = $false }
    $script:UpsLimite = $null
    if ($ok) { $script:Cfg.iaTeste = 'ok ' + $EsVersao; Gravar-Config }
    else {
      $script:Cfg.iaTeste = 'falha ' + $EsVersao; Gravar-Config; $script:MotorIaMau = $true
      Log 'Aviso: a placa gráfica deste computador só permite o modo NÍTIDO.'
      Aviso-SoNitido 'placa'
    }
  } catch { } finally { Remove-Item -LiteralPath $d -Recurse -Force -ErrorAction SilentlyContinue }
}
function Portao-Telegram {
  if (Es-Admin) { return $true }
  if ($script:Cfg.tgGate -ne 'True') { return $true }
  $val = Join-Path $CfgDir 'validade.dat'
  if (Es-ValidadeOk) { return $true }
  if ((Es-Usos) -lt $EsTrialUsos) { return $true }   # ainda na avaliacao: nao pede o nome
  # pedido ja feito antes (ex.: transferencia ainda a caminho): ver se ja foi confirmado
  if ($script:Cfg.tgPendente) {
    $dias = Telegram-VerPendente
    if ($dias -gt 0) {
      (Get-Date).AddDays($dias).ToString('o') | Set-Content -LiteralPath $val -Encoding ASCII
      $script:Cfg.tgPendente = ''; $script:Cfg.tgPendTxt = ''; Gravar-Config
      $av = New-Object EasyAviso 'Autorizado', ''; [void]$av.ShowDialog(); $av.Dispose(); return $true
    }
    if ($dias -eq 0) { $script:Cfg.tgPendente = ''; $script:Cfg.tgPendTxt = ''; Gravar-Config }
    else {
      $r = [EasyBox]::Show('O seu pagamento encontra-se em validação. A licença será ativada assim que o pagamento for confirmado.' + "`n`nPretende consultar novamente os dados de pagamento?", 'EasyScan', 'YesNo', 'Information')
      if ("$r" -ne 'Yes') { return $false }
    }
  }
  $pg = Pedir-Pagamento
  if (-not $pg) { return $false }
  $nome = $pg.nome
  try {
    $script:Cfg.tgNome = $nome; Gravar-Config
    $dias = Telegram-Autorizar $nome $pg.metodo
    if ($dias -gt 0) {
      (Get-Date).AddDays($dias).ToString('o') | Set-Content -LiteralPath $val -Encoding ASCII
      $script:Cfg.tgPendente = ''; $script:Cfg.tgPendTxt = ''; Gravar-Config
      $av = New-Object EasyAviso 'Autorizado', ''; [void]$av.ShowDialog(); $av.Dispose(); return $true
    }
    if ($dias -eq 0) { $script:Cfg.tgPendente = ''; Gravar-Config }
    [void][EasyBox]::Show('Obrigado. O seu pedido de ativação foi registado. A licença será ativada assim que o pagamento for validado; nessa altura, basta carregar novamente em MELHORAR.', 'EasyScan', 'OK', 'Information'); return $false
  } catch {
    [void][EasyBox]::Show("Nao foi possivel pedir autorizacao:`n$($_.Exception.Message)", 'EasyScan', 'OK', 'Warning'); return $false
  }
}
# =====================================================================================================

# ------------------------------------------------------------------ utilitarios
$script:Ocupado = $false; $script:Parar = $false; $script:Fila = New-Object System.Collections.ArrayList
$script:MotorIaMau = $false   # fica $true quando a placa grafica nao aguenta a IA (passa a usar NITIDO direto)

function Log([string]$t) {
  $linha = (Get-Date -Format 'HH:mm:ss') + '  ' + $t
  try { Add-Content -LiteralPath $LogFile -Value $linha -Encoding UTF8 } catch { }
  if ($script:txtLog) { $script:txtLog.AppendText($linha + [Environment]::NewLine); $script:txtLog.ScrollToCaret() }
  [System.Windows.Forms.Application]::DoEvents()
}
function Esperar([int]$ms) {
  $fim = [DateTime]::UtcNow.AddMilliseconds($ms)
  do { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 40 } while ([DateTime]::UtcNow -lt $fim)
  if ($script:Parar) { throw 'Parado pelo utilizador.' }
}
function Progresso([int]$p) { if ($script:barra) { $script:barra.Value = $p }; [System.Windows.Forms.Application]::DoEvents() }

function Limpar-Nome([string]$n) {
  if (-not $n) { return '' }
  $d = $n.Normalize([Text.NormalizationForm]::FormD)
  $sb = New-Object Text.StringBuilder
  foreach ($ch in $d.ToCharArray()) { if ([Globalization.CharUnicodeInfo]::GetUnicodeCategory($ch) -ne 'NonSpacingMark') { [void]$sb.Append($ch) } }
  $s = ($sb.ToString().ToLower() -replace '[^a-z0-9]+', '_').Trim('_')
  if ($s.Length -gt 40) { $s = $s.Substring(0, 40).Trim('_') }
  return $s
}
function Caminho-Livre([string]$dir, [string]$nome, [string]$ext) {
  $p = Join-Path $dir ($nome + $ext); $i = 2
  while (Test-Path -LiteralPath $p) { $p = Join-Path $dir ('{0}_{1}{2}' -f $nome, $i, $ext); $i++ }
  return $p
}
# Escala para chegar aos 4K (4096 px no lado maior) sempre que possivel: 2x, 3x ou 4x
function Escala([int]$lado, [bool]$youcam) {
  if ($youcam) { if ($lado * 2 -ge $Max4K) { return 2 } else { return 4 } }
  $s = [Math]::Ceiling($Max4K / [double]$lado)
  return [int][Math]::Max(2, [Math]::Min(4, $s))
}
function Tamanho-Png([string]$pt) { $i = [Drawing.Image]::FromFile($pt); try { return @([int]$i.Width, [int]$i.Height) } finally { $i.Dispose() } }
function Redim-Png([string]$src, [string]$dst, [int]$long) {
  try { Redim-Png1 $src $dst $long }
  catch {
    [GC]::Collect(); [GC]::WaitForPendingFinalizers(); Start-Sleep -Milliseconds 400
    if (Test-Path -LiteralPath $dst) { Remove-Item -LiteralPath $dst -Force -ErrorAction SilentlyContinue }
    Redim-Png1 $src $dst $long
  }
}
function Redim-Png1([string]$src, [string]$dst, [int]$long) {
  $img = [Drawing.Image]::FromFile($src)
  try {
    $fac = [double]$long / [Math]::Max($img.Width, $img.Height)
    $w = [int][Math]::Max(1, [Math]::Round($img.Width * $fac)); $h = [int][Math]::Max(1, [Math]::Round($img.Height * $fac))
    $b = New-Object Drawing.Bitmap $w, $h, ([Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [Drawing.Graphics]::FromImage($b)
    $g.CompositingMode = [Drawing.Drawing2D.CompositingMode]::SourceCopy
    $g.InterpolationMode = [Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $g.PixelOffsetMode = [Drawing.Drawing2D.PixelOffsetMode]::HighQuality
    $g.DrawImage($img, 0, 0, $w, $h); $g.Dispose()
    $b.Save($dst, [Drawing.Imaging.ImageFormat]::Png); $b.Dispose()
  } finally { $img.Dispose() }
}

# ------------------------------------------------------------------ Claude: nome da imagem e se tem texto
function Imagem-Base64([string]$png) {
  $img = [Drawing.Image]::FromFile($png)
  try {
    $f = [Math]::Min(1.0, 1024.0 / [Math]::Max($img.Width, $img.Height))
    $w = [int][Math]::Max(1, $img.Width * $f); $h = [int][Math]::Max(1, $img.Height * $f)
    $bmp = New-Object Drawing.Bitmap $w, $h
    $g = [Drawing.Graphics]::FromImage($bmp)
    $g.Clear([Drawing.Color]::FromArgb(128, 128, 128))   # cinzento: ve-se texto branco e preto
    $g.InterpolationMode = [Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $g.DrawImage($img, 0, 0, $w, $h); $g.Dispose()
    $ms = New-Object IO.MemoryStream
    $enc = [Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' }
    $ep = New-Object Drawing.Imaging.EncoderParameters 1
    $ep.Param[0] = New-Object Drawing.Imaging.EncoderParameter([Drawing.Imaging.Encoder]::Quality, [long]85)
    $bmp.Save($ms, $enc, $ep); $bmp.Dispose()
    return [Convert]::ToBase64String($ms.ToArray())
  } finally { $img.Dispose() }
}
function Analisar-Imagem([string]$png) {
  $key = $script:Cfg.anthropicKey; if (-not $key) { $key = $env:ANTHROPIC_API_KEY }
  $pedido = 'Esta imagem foi extraida de um ficheiro de design grafico (CorelDRAW, Illustrator ou PDF). Responde APENAS com JSON, sem mais nada: ' +
            '{"nome": "nome curto do que a imagem mostra, 2 a 4 palavras em portugues, minusculas, sem acentos, separadas por _", ' +
            '"tipo": "foto" ou "grafico" ou "texto"}. Usa "texto" quando o importante da imagem e texto legivel ' +
            '(letras, palavras, numeros, logotipos com palavras); "grafico" para ilustracoes, icones e desenhos; "foto" para fotografias.'
  $corpo = @{
    model = $script:Cfg.modelo; max_tokens = 200
    messages = @(@{ role = 'user'; content = @(
      @{ type = 'image'; source = @{ type = 'base64'; media_type = 'image/jpeg'; data = (Imagem-Base64 $png) } },
      @{ type = 'text'; text = $pedido }) })
  } | ConvertTo-Json -Depth 10 -Compress
  if ($key) {
    $r = Invoke-RestMethod -Uri 'https://api.anthropic.com/v1/messages' -Method Post -TimeoutSec 90 `
          -Headers @{ 'x-api-key' = $key; 'anthropic-version' = '2023-06-01' } `
          -ContentType 'application/json; charset=utf-8' -Body ([Text.Encoding]::UTF8.GetBytes($corpo))
  } else {   # cliente sem chave: o servidor da Graphic Producer faz o pedido
    $r = Invoke-RestMethod -Uri "$EsProxy/claude" -Method Post -TimeoutSec 90 -Headers @{ 'X-EasyScan' = '1' } `
          -ContentType 'application/json; charset=utf-8' -Body ([Text.Encoding]::UTF8.GetBytes($corpo))
  }
  $txt = ($r.content | Where-Object { $_.type -eq 'text' } | Select-Object -First 1).text
  if ($txt -notmatch '\{[\s\S]*\}') { return $null }
  $j = $Matches[0] | ConvertFrom-Json
  $tipo = "$($j.tipo)".ToLower(); if ($tipo -notin @('foto', 'grafico', 'texto')) { $tipo = 'foto' }
  return @{ nome = (Limpar-Nome "$($j.nome)"); tipo = $tipo }
}

# ------------------------------------------------------------------ motor 1: Upscayl (gratuito, sem conta, no proprio PC)
# Usa a pasta upscayl\ ao lado do programa; o que faltar vai buscar ao Upscayl instalado ou ao GitHub (so na 1a vez)
$UpsGit = 'https://raw.githubusercontent.com/upscayl/upscayl/a00d55fee90e0f9435d5eaa86e76700df8199af8/resources/'
function Preparar-Upscayl {
  $precisa = @('win/bin/upscayl-bin.exe', 'win/bin/vcomp140.dll',
               'models/upscayl-standard-4x.param', 'models/upscayl-standard-4x.bin',
               'models/ultrasharp-4x.param', 'models/ultrasharp-4x.bin',
               'models/digital-art-4x.param', 'models/digital-art-4x.bin',
               'models/high-fidelity-4x.param', 'models/high-fidelity-4x.bin')
  $instalado = @((Join-Path $env:LOCALAPPDATA 'Programs\Upscayl\resources'), (Join-Path $env:ProgramFiles 'Upscayl\resources'))
  foreach ($r in $precisa) {
    $nome = Split-Path $r -Leaf
    $dest = if ($r -like 'models/*') { Join-Path $UpsModels $nome } else { Join-Path (Split-Path $UpsBin) $nome }
    if ((Test-Path -LiteralPath $dest) -and (Get-Item -LiteralPath $dest).Length -gt 0) { continue }
    New-Item -ItemType Directory -Force (Split-Path $dest) | Out-Null
    $copiado = $false
    foreach ($base in $instalado) {
      $src = Join-Path $base ($r -replace '/', '\')
      if (Test-Path -LiteralPath $src) { Copy-Item -LiteralPath $src -Destination $dest -Force; $copiado = $true; break }
    }
    if (-not $copiado) {
      Log "  A preparar o motor (so na primeira vez)..."
      $tmpf = $dest + '.part'
      $wc = New-Object Net.WebClient
      $t = $wc.DownloadFileTaskAsync($UpsGit + $r, $tmpf)
      while (-not $t.IsCompleted) { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 100 }
      if ($t.IsFaulted) { Remove-Item $tmpf -ErrorAction SilentlyContinue; throw "Nao consegui descarregar $nome : $($t.Exception.InnerException.Message)" }
      Move-Item -LiteralPath $tmpf -Destination $dest -Force
    }
  }
}

function Modelo-Auto([string]$tipo) { switch ($tipo) { 'texto' { 'nitido' } 'grafico' { 'digital-art-4x' } default { 'upscayl-standard-4x' } } }
function Rotulo([string]$k) {
  switch ($k) { 'auto' { 'AUTO' } 'upscayl-standard-4x' { 'NOVA' } 'ultrasharp-4x' { 'LUMA' }
                'digital-art-4x' { 'VIVID' } 'high-fidelity-4x' { 'PRIME' } 'nitido' { 'NITIDO' } 'youcam' { 'ZENIT' } default { $k } }
}
function Melhorar-Upscayl([string]$png, [string]$modelo, [int]$escala, [string]$saida) {
  if (-not $script:UpsPronto) { Preparar-Upscayl; $script:UpsPronto = $true }
  $err = $saida + '.err.txt'
  $a = @('-i', "`"$png`"", '-o', "`"$saida`"", '-z', '4', '-s', "$escala", '-t', '128', '-m', "`"$UpsModels`"", '-n', $modelo, '-f', 'png')
  $p = Start-Process -FilePath $UpsBin -ArgumentList $a -WorkingDirectory (Split-Path $UpsBin) -WindowStyle Hidden -PassThru -RedirectStandardError $err
  $iniUps = [DateTime]::UtcNow
  while (-not $p.HasExited) {
    try { Esperar 250 } catch { try { $p.Kill() } catch { }; throw }
    # progresso real: o upscayl escreve "NN.NN%" no stderr
    if ($script:ProgCb) {
      try {
        $fs = [IO.File]::Open($err, 'Open', 'Read', 'ReadWrite'); $sr = New-Object IO.StreamReader($fs); $txt = $sr.ReadToEnd(); $sr.Close()
        $mm = [regex]::Matches($txt, '(\d+(?:[.,]\d+)?)%'); if ($mm.Count -gt 0) { & $script:ProgCb ([int][double]($mm[$mm.Count - 1].Groups[1].Value -replace ',', '.')) }
      } catch { }
    }
    $lim = 90; if ($script:UpsLimite) { $lim = $script:UpsLimite }
    if (([DateTime]::UtcNow - $iniUps).TotalSeconds -gt $lim) { try { $p.Kill() } catch { }; throw 'Este modo esta a demorar demasiado neste PC.' }
  }
  if (-not (Test-Path -LiteralPath $saida) -or (Get-Item -LiteralPath $saida).Length -eq 0) {
    $m = ''; if (Test-Path $err) { $m = (Get-Content -LiteralPath $err -Raw) -replace '\s+', ' ' }
    if ($m -match 'vulkan|gpu') { $m = 'placa grafica sem suporte Vulkan - use o modo ZENIT neste PC. ' + $m }
    throw "Upscayl falhou: $m"
  }
}

# ------------------------------------------------------------------ motor 2: YouCam no Chrome (perfil proprio do EasyScan)
$script:Page = $null; $script:Browser = $null; $script:DlDir = $null

function Procurar-Chrome {
  $l = @($script:Cfg.chrome,
         (Join-Path $env:ProgramFiles 'Google\Chrome\Application\chrome.exe'),
         (Join-Path ${env:ProgramFiles(x86)} 'Google\Chrome\Application\chrome.exe'),
         (Join-Path $env:LOCALAPPDATA 'Google\Chrome\Application\chrome.exe'))
  foreach ($c in $l) { if ($c -and (Test-Path -LiteralPath $c)) { return $c } }
  try { $r = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe' -ErrorAction Stop).'(default)'; if ($r -and (Test-Path $r)) { return $r } } catch { }
  throw 'Nao encontrei o Google Chrome. Indique o caminho do chrome.exe nas DEFINICOES.'
}
function JsonGet([string]$url) { return Invoke-RestMethod -Uri $url -TimeoutSec 3 }
function Ev([string]$js, [int]$t = 30) {
  $p = @{ expression = $js; returnByValue = $true; awaitPromise = $true } | ConvertTo-Json -Compress
  $r = $script:Page.Call('Runtime.evaluate', $p, $t) | ConvertFrom-Json
  if ($r.error) { throw "Chrome: $($r.error.message)" }
  if ($r.result.exceptionDetails) { throw "Pagina: $($r.result.exceptionDetails.exception.description)" }
  return $r.result.result.value
}
function Esperar-Js([string]$js, [int]$seg, [string]$oque) {
  $fim = [DateTime]::UtcNow.AddSeconds($seg)
  while ([DateTime]::UtcNow -lt $fim) {
    $v = $null; try { $v = Ev $js 15 } catch { }
    if ($v -and "$v" -ne 'False') { return $v }
    Esperar 700
  }
  throw "O modo ZENIT demorou demasiado ($oque)."
}

function Abrir-Chrome([string]$dlDir) {
  $ver = $null; try { $ver = JsonGet "http://127.0.0.1:$CdpPort/json/version" } catch { }
  if (-not $ver) {
    $chrome = Procurar-Chrome
    $perfil = Join-Path $env:LOCALAPPDATA 'EasyScan\ChromeYouCam'
    New-Item -ItemType Directory -Force $perfil | Out-Null
    $a = @("--remote-debugging-port=$CdpPort", '--remote-allow-origins=*', "--user-data-dir=`"$perfil`"",
           '--no-first-run', '--no-default-browser-check', '--window-size=1280,900', 'about:blank')
    Start-Process -FilePath $chrome -ArgumentList $a | Out-Null
    for ($i = 0; $i -lt 60 -and -not $ver; $i++) { Esperar 500; try { $ver = JsonGet "http://127.0.0.1:$CdpPort/json/version" } catch { } }
    if (-not $ver) { throw 'O Chrome nao arrancou com o controlo remoto ligado.' }
  }
  $script:Browser = New-Object Cdp; $script:Browser.Connect($ver.webSocketDebuggerUrl)
  [void]$script:Browser.Call('Browser.setDownloadBehavior', (@{ behavior = 'allow'; downloadPath = $dlDir; eventsEnabled = $false } | ConvertTo-Json -Compress), 15)
  $tab = Invoke-RestMethod -Method Put -Uri "http://127.0.0.1:$CdpPort/json/new?about:blank" -TimeoutSec 5
  $script:Page = New-Object Cdp; $script:Page.Connect($tab.webSocketDebuggerUrl)
  $script:TabId = $tab.id; $script:DlDir = $dlDir
  [void]$script:Page.Call('Page.enable', '{}', 10)
}
function Fechar-Chrome {
  try { if ($script:Browser) { [void]$script:Browser.Call('Browser.close', '{}', 5) } } catch { }
  foreach ($c in @($script:Page, $script:Browser)) { if ($c) { $c.Dispose() } }
  $script:Page = $null; $script:Browser = $null
}
function Abrir-YouCam {
  [void]$script:Page.Call('Page.navigate', (@{ url = $YceUrl } | ConvertTo-Json -Compress), 30)
  Esperar 1500
  [void](Esperar-Js "document.readyState==='complete' && !!document.getElementById('interaction-tool-bar-main-file-input')" 60 'abrir a pagina')
}
function Garantir-Login {
  $js = "[...document.querySelectorAll('button')].some(b=>b.textContent.trim()==='Sair')"
  for ($i = 0; $i -lt 3; $i++) {
    if (Ev $js) { return }
    [void][EasyBox]::Show(
      "Na janela que abriu, inicie sessao com a conta da empresa (so e preciso fazer isto uma vez neste PC)." + [Environment]::NewLine + "Depois carregue em OK.",
      'EasyScan', 'OK', 'Information')
    Abrir-YouCam
  }
  throw 'Sem sessao iniciada no modo ZENIT.'
}

$JS_MODO = @'
(async()=>{const want='@MODO@';const sleep=ms=>new Promise(r=>setTimeout(r,ms));
 const st=document.querySelector('[class*=DropdownButton_stackedText]'); if(!st) return 'sem_lista';
 const cur=()=>{const l=[...st.querySelectorAll('*')].filter(e=>e.children.length==0);return (l.length?l[0]:st).textContent.trim();};
 if(cur()===want) return 'ok';
 st.click(); await sleep(600);
 const it=[...document.querySelectorAll('[class*=DropdownItem] *')].find(e=>e.children.length==0&&e.textContent.trim()===want);
 if(!it) return 'sem_opcao'; it.click(); await sleep(700);
 return cur()===want?'ok':'nao_mudou';})()
'@
$JS_ESCALA = @'
(()=>{const b=[...document.querySelectorAll('button[class*=option-chips_option]')].find(x=>x.textContent.trim()==='@ESC@x');
 if(!b) return 'sem_botao'; if(b.disabled) return 'desativado'; if(!/selected/.test(b.className)) b.click(); return 'ok';})()
'@
$JS_APRIMORAR = @'
(()=>{const b=[...document.querySelectorAll('*')].filter(e=>e.children.length==0&&e.textContent.trim()==='Aprimorar').map(e=>e.closest('button')).find(x=>x&&!x.disabled);
 if(!b) return 'sem_botao'; b.click(); return 'ok';})()
'@
$JS_FEITO = @'
(()=>{if([...document.querySelectorAll('*')].some(e=>e.children.length==0&&e.textContent.trim()==='Aprimorado')) return 'ok';
 const t=[...document.querySelectorAll('[role=alert],[class*=toast],[class*=Toast],[class*=error]')].map(e=>e.textContent.trim()).filter(x=>x).join(' ');
 return t&&/erro|falh|tente|error|cr[ée]dito/i.test(t)?'erro: '+t.slice(0,150):'';})()
'@
$JS_BAIXAR = @'
(async()=>{const sleep=ms=>new Promise(r=>setTimeout(r,ms));
 const top=document.querySelector('button[class*=color-button_download]'); if(!top) return 'sem_baixar';
 top.click(); let inp=null; for(let i=0;i<40&&!inp;i++){await sleep(250);inp=document.querySelector('input[class*=filename_input]');}
 if(!inp) return 'sem_janela';
 Object.getOwnPropertyDescriptor(HTMLInputElement.prototype,'value').set.call(inp,'@NOME@');
 inp.dispatchEvent(new Event('input',{bubbles:true})); inp.dispatchEvent(new Event('change',{bubbles:true}));
 const fmt=[...document.querySelectorAll('[class*=format-selector_format]')].find(e=>e.textContent.trim()==='PNG'); if(!fmt) return 'sem_png';
 fmt.click(); await sleep(300);
 const q=[...document.querySelectorAll('[class*=quality-picker_quality]')].find(e=>e.textContent.trim()==='Alta'); if(q){q.click(); await sleep(200);}
 const go=document.querySelector('button[class*=download-modal_button]'); if(!go) return 'sem_botao';
 go.click(); return 'ok';})()
'@

function Melhorar-YouCam([string]$png, [string]$tipo, [int]$escala, [string]$etiqueta) {
  $modo = 'Foto'; if ($tipo -eq 'texto') { $modo = 'Texto' }
  Abrir-YouCam
  # enviar a imagem para o campo de ficheiro da pagina
  $doc = $script:Page.Call('DOM.getDocument', '{"depth":0}', 15) | ConvertFrom-Json
  $q = $script:Page.Call('DOM.querySelector', (@{ nodeId = $doc.result.root.nodeId; selector = '#interaction-tool-bar-main-file-input' } | ConvertTo-Json -Compress), 15) | ConvertFrom-Json
  if (-not $q.result.nodeId) { throw 'Nao encontrei o botao de envio do modo ZENIT.' }
  [void]$script:Page.Call('DOM.setFileInputFiles', (@{ files = @($png); nodeId = $q.result.nodeId } | ConvertTo-Json -Compress), 30)
  [void](Esperar-Js "!!document.querySelector('button[class*=option-chips_option]')" 90 'carregar a imagem')
  Esperar 500
  $r = Ev ($JS_MODO -replace '@MODO@', $modo); if ($r -ne 'ok') { throw "Nao consegui escolher o modo $modo ($r)." }
  $r = Ev ($JS_ESCALA -replace '@ESC@', $escala)
  if ($r -eq 'desativado' -and $escala -eq 4) { $escala = 2; $r = Ev ($JS_ESCALA -replace '@ESC@', 2) }
  if ($r -ne 'ok') { throw "Nao consegui escolher ${escala}x ($r)." }
  $r = Ev $JS_APRIMORAR; if ($r -ne 'ok') { throw "Nao consegui carregar em Aprimorar ($r)." }
  $fim = [DateTime]::UtcNow.AddSeconds(300)
  while ($true) {
    Esperar 1500
    $v = ''; try { $v = Ev $JS_FEITO 15 } catch { }
    if ($v -eq 'ok') { break }
    if ($v -like 'erro*') { throw "ZENIT: $v" }
    if ([DateTime]::UtcNow -gt $fim) { throw 'O modo ZENIT demorou mais de 5 minutos a melhorar.' }
  }
  Get-ChildItem -LiteralPath $script:DlDir -Filter "$etiqueta*" -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue
  $r = Ev ($JS_BAIXAR -replace '@NOME@', $etiqueta); if ($r -ne 'ok') { throw "Nao consegui descarregar ($r)." }
  $fim = [DateTime]::UtcNow.AddSeconds(180)
  while ([DateTime]::UtcNow -lt $fim) {
    Esperar 700
    $f = Get-ChildItem -LiteralPath $script:DlDir -Filter "$etiqueta*" -ErrorAction SilentlyContinue |
         Where-Object { $_.Extension -notin @('.crdownload', '.tmp') -and $_.Length -gt 0 } | Select-Object -First 1
    if ($f) { Esperar 500; return @{ ficheiro = $f.FullName; modo = "$modo ${escala}x" } }
  }
  throw 'O ficheiro do modo ZENIT nao chegou a ser descarregado.'
}

# ------------------------------------------------------------------ correr um motor (Upscayl ou YouCam)
function Preparar-YouCam([string]$tmp) {
  $dl = Join-Path $tmp 'youcam'; New-Item -ItemType Directory -Force $dl | Out-Null
  if (-not $script:Page) { Abrir-Chrome $dl; Abrir-YouCam; Garantir-Login }
  elseif ($script:DlDir -ne $dl) {
    $script:DlDir = $dl
    [void]$script:Browser.Call('Browser.setDownloadBehavior', (@{ behavior = 'allow'; downloadPath = $dl; eventsEnabled = $false } | ConvertTo-Json -Compress), 15)
  }
}
function Imagem-Preta([string]$png) {
  # deteta imagem praticamente toda a preto (sinal de placa grafica sem suporte para o modo IA)
  try {
    $img = [Drawing.Bitmap]::FromFile($png)
    try {
      $w = $img.Width; $h = $img.Height; $op = 0; $pretos = 0
      $sx = [Math]::Max(1, [int]($w / 64)); $sy = [Math]::Max(1, [int]($h / 64))
      for ($y = 0; $y -lt $h; $y += $sy) { for ($x = 0; $x -lt $w; $x += $sx) {
        $c = $img.GetPixel($x, $y); if ($c.A -gt 10) { $op++; if (($c.R + $c.G + $c.B) -lt 24) { $pretos++ } } } }
      if ($op -lt 10) { return $false }
      return (($pretos / [double]$op) -ge 0.95)
    } finally { $img.Dispose() }
  } catch { return $false }
}
function Correr-Motor([string]$k, [string]$png, [string]$tipo, [int]$w, [int]$h, [string]$tmp, [string]$nn) {
  $lado = [Math]::Max($w, $h)
  # imagem pequena: aumentar ate ~4K; imagem ja grande: so dar um toque, manter o tamanho
  $finalLong = if ($lado -lt $Max4K) { [int][Math]::Min($Max4K, $lado * 4) } else { $lado }
  if ($k -eq 'youcam') {
    if ($lado -gt $Max4K) { throw "O modo ZENIT nao aceita imagens com mais de 4096 px (esta tem $lado px). Use outro modo." }
    Preparar-YouCam $tmp
    $r = @(Melhorar-YouCam $png $tipo (Escala $lado $true) ("yce_bitmap_$nn"))[-1]
    $out = $r.ficheiro; $como = "MODO 5 $($r.modo)"
  } elseif ($k -eq 'nitido') {
    # modo sem IA: so aumenta e mantem as letras nitidas (nao usa a placa grafica)
    $out = Join-Path $tmp ('r_{0}_nitido.png' -f $nn)
    Redim-Png $png $out $finalLong
    $como = 'NITIDO'
  } elseif ($script:MotorIaMau -and -not $script:ForcarIA) {
    # ja se viu nesta sessao que a placa nao aguenta a IA: vai direto ao NITIDO, sem esperar
    $out = Join-Path $tmp ('r_{0}_nitido.png' -f $nn); Redim-Png $png $out $finalLong; $como = 'NITIDO'
  } else {
    $src = $png; $srcLado = $lado
    if ($lado -gt $Max4K) { $src = Join-Path $tmp ('in_{0}.png' -f $nn); Redim-Png $png $src $Max4K; $srcLado = $Max4K }
    $esc = [int][Math]::Max(2, [Math]::Min(4, [Math]::Ceiling($finalLong / [double]$srcLado)))
    $out = Join-Path $tmp ('r_{0}_{1}.png' -f $nn, $k)
    $como = "$(Rotulo $k) ${esc}x"
    try {
      Melhorar-Upscayl $src $k $esc $out
      if (Imagem-Preta $out) { throw 'A placa grafica devolveu a imagem a preto.' }
    } catch {
      if ($script:Parar) { throw }   # foi o utilizador a parar: nao continua
      $script:MotorIaMau = $true   # esta placa nao aguenta a IA: as proximas vao direto ao NITIDO
      if ("$($_.Exception.Message)" -match 'demorar') { if (-not $script:AvisoIA) { $script:AvisoIA = 'grande'; $script:AvisoIAPx = "${w} x ${h}" } } else { $script:AvisoIA = 'placa' }
      # placa grafica nao aguenta o modo IA, saiu a preto ou demorou demais: usar NITIDO, sem IA
      Remove-Item -LiteralPath $out -Force -ErrorAction SilentlyContinue
      $out = Join-Path $tmp ('r_{0}_nitido_auto.png' -f $nn)
      Redim-Png $png $out $finalLong
      $como = 'NITIDO (auto)'
    }
  }
  # ajustar ao tamanho final (reduz o 2x/4x que passou do alvo, ou repoe o tamanho original nas grandes)
  $dim = Tamanho-Png $out
  if ([Math]::Max($dim[0], $dim[1]) -ne $finalLong) {
    $fin = Join-Path $tmp ('f_{0}_{1}.png' -f $nn, $k); Redim-Png $out $fin $finalLong
    Remove-Item -LiteralPath $out -Force -ErrorAction SilentlyContinue; $out = $fin
  }
  # a IA de algumas placas graficas perde a transparencia (fundo sai preto): repor o canal alfa da original
  if ($k -ne 'nitido' -and $k -ne 'youcam') {
    try { $ra = [EsAlpha]::Repor($png, $out); if ($ra -gt 0) { Log "    (fundo transparente reposto)" } } catch { }
  }
  return @{ ficheiro = $out; como = $como }
}
function Escolher-Pre([string]$motor, [string]$tipo, $resultados) {
  $k = $motor; if ($k -eq 'auto') { $k = Modelo-Auto $tipo }
  if ($resultados.Contains($k)) { return $k }
  $a = Modelo-Auto $tipo; if ($resultados.Contains($a)) { return $a }
  return @($resultados.Keys)[0]
}

# ------------------------------------------------------------------ janela de comparacao ANTES / DEPOIS
function Cmp-Gerar([string]$k) {
  $C = $script:Cmp
  if ($C.imgs.ContainsKey($k)) { return $true }
  $C.info.Text = "A gerar $(Rotulo $k)...  aguarde - podes carregar em PARAR"
  $C.bar.Value = 0; $C.bar.Iniciar(); $C.bar.Refresh()
  # o utilizador escolheu este modo: tenta mesmo a IA (ate 60 min; o PARAR cancela) e mostra o progresso real na barra
  $script:ForcarIA = $true; $script:UpsLimite = 3600
  $script:ProgCb = { param($v) if ($v -gt 0) { $script:Cmp.bar.Value = [Math]::Max(1, [Math]::Min(99, $v)) } }
  $C.form.Refresh(); [Windows.Forms.Application]::DoEvents()
  foreach ($bb in $C.btns.Values) { $bb.Enabled = $false }
  $C.gerando = $true
  try {
    $r = @(Correr-Motor $k $C.png $C.tipo $C.w $C.h $C.tmp $C.nn)[-1]
    [void]$C.gerados.Add($r.ficheiro); $C.res[$k] = $r
    if ($k -ne 'nitido' -and $k -ne 'youcam' -and $r.como -like 'NITIDO*') { $C.info.Text = "$(Rotulo $k) nao conseguiu correr neste PC (placa grafica) - a imagem mostrada e NITIDO." }
    $img = [ES]::Load($r.ficheiro); $C.imgs[$k] = $img
    if ($img.Width * $img.Height -gt $C.fw * $C.fh) { $C.fw = $img.Width; $C.fh = $img.Height; $C.ba.SetFrame($img.Width, $img.Height) }
    return $true
  } catch {
    if ($script:Parar) { return $false }
    $C.info.Text = "$(Rotulo $k) nao deu: $($_.Exception.Message)"; return $false
  } finally {
    $C.gerando = $false; $script:ForcarIA = $false; $script:UpsLimite = $null; $script:ProgCb = $null
    $C.bar.Parar(); $C.bar.Value = 0
    foreach ($bb in $C.btns.Values) { $bb.Enabled = $true }
    if ($script:Parar) { try { $C.form.Close() } catch { } }
  }
}
function Cmp-Direita([string]$k) {
  $C = $script:Cmp
  if (-not (Cmp-Gerar $k)) { return }
  $C.modelo = $k
  $C.ba.SetRight($C.imgs[$k], 'DEPOIS - ' + (Rotulo $k))
  foreach ($kk in @($C.btns.Keys)) { $C.btns[$kk].SetDestaque($kk -eq $k) }
  $b = $C.imgs[$k]; $o = $C.imgs['original']
  $C.info.Text = ("{0}  ->  {1}x{2} px  a 300 DPI`n(original {3}x{4})" -f $C.res[$k].como, $b.Width, $b.Height, $o.Width, $o.Height)
}
function Cmp-Esquerda([int]$i) {
  $C = $script:Cmp; $k = $C.esq[$i]
  if ($k -eq 'original') { $C.ba.SetLeft($C.imgs['original'], 'ANTES') }
  else { if (Cmp-Gerar $k) { $C.ba.SetLeft($C.imgs[$k], (Rotulo $k)) } }
}
function Cmp-Fechar([string]$acao) {
  $script:Cmp.acao = $acao; $script:Cmp.viaBotao = $true
  if ($acao -eq 'parar' -and $script:Cmp.gerando) { $script:Parar = $true; return }   # aborta a geracao em curso
  $script:Cmp.form.Close()
}

function Mostrar-Comparacao([string]$orig, $resultados, [string]$pre, [string]$nome, [string]$tag, [string]$tipo, $lista, [int]$w, [int]$h, [string]$tmp, [string]$nn, $gerados) {
  $script:Cmp = @{ acao = 'saltar'; modelo = $pre; nome = $nome; todas = $false; imgs = @{}; btns = [ordered]@{}; res = $resultados; png = $orig; tipo = $tipo; w = $w; h = $h; tmp = $tmp; nn = $nn; gerados = $gerados; fw = 1; fh = 1; gerando = $false }
  $C = $script:Cmp
  $frm = New-Object EasyForm; $C.form = $frm; $frm.PodeMin = $true; $frm.BackColor = [Drawing.Color]::FromArgb(204, 204, 204)
  $frm.Titulo = "COMPARAR   -   $nome   (${w}x${h})"; $frm.Text = 'EasyScan - comparar'
  $wa = [Windows.Forms.Screen]::FromPoint([Windows.Forms.Cursor]::Position).WorkingArea
  $W = [Math]::Max(900, [Math]::Min(1500, $wa.Width - 60)); $H = [Math]::Max(640, [Math]::Min(980, $wa.Height - 60))
  $frm.ClientSize = New-Object Drawing.Size $W, $H; $frm.KeyPreview = $true

  $ba = New-Object BeforeAfter; $C.ba = $ba
  $ba.Location = New-Object Drawing.Point 14, 46; $ba.Size = New-Object Drawing.Size ($W - 28), ($H - 46 - 182 - 28)
  $C.imgs['original'] = [ES]::Load($orig)
  $fw = 1; $fh = 1
  foreach ($k in @($resultados.Keys)) {
    $b = [ES]::Load($resultados[$k].ficheiro); $C.imgs[$k] = $b
    if ($b.Width * $b.Height -gt $fw * $fh) { $fw = $b.Width; $fh = $b.Height }
  }
  $C.fw = $fw; $C.fh = $fh
  $ba.SetFrame($fw, $fh)
  $ba.SetLeft($C.imgs['original'], 'ANTES')

  $y0 = $H - 172
  $lE = New-Object Windows.Forms.Label; $lE.Text = 'Esquerda:'; $lE.AutoSize = $true; $lE.Font = New-Object Drawing.Font 'Segoe UI', 9, ([Drawing.FontStyle]::Bold)
  $xr = [int](($W - (160 + 16 + 360)) / 2)
  $lE.Location = New-Object Drawing.Point $xr, ($y0 + 58)
  $cb = New-Object Windows.Forms.ComboBox; $cb.DropDownStyle = 'DropDownList'; $cb.Font = New-Object Drawing.Font 'Segoe UI', 9.5
  $cb.Location = New-Object Drawing.Point $xr, ($y0 + 78); $cb.Width = 160
  $C.esq = @('original') + @($lista)
  [void]$cb.Items.Add('Original (antes)'); foreach ($k in @($lista)) { [void]$cb.Items.Add((Rotulo $k)) }
  $cb.SelectedIndex = 0
  $cb.Add_SelectedIndexChanged({ param($s, $e) Cmp-Esquerda $s.SelectedIndex })

  # tudo centrado: modos (cinzento claro, pequenos), Esquerda + nome do TIFF, botoes amarelos
  $ti = (Get-Culture).TextInfo
  $lD = New-Object Windows.Forms.Label; $lD.Text = 'Direita (depois)  -  clique para gerar/ver cada modo:'; $lD.AutoSize = $true; $lD.Font = $lE.Font
  $lD.Location = New-Object Drawing.Point ([int](($W - [Windows.Forms.TextRenderer]::MeasureText($lD.Text, $lD.Font).Width) / 2)), ($y0 - 4)
  $nb = @($lista).Count; $bw = 110; $bgap = 16
  $x = [int](($W - ($nb * $bw + ($nb - 1) * $bgap)) / 2); $i = 1
  foreach ($k in @($lista)) {
    $bt = New-Object EasyButton; $bt.SetEstilo(1); $bt.Text = "$i  " + $ti.ToTitleCase((Rotulo $k).ToLower()); $bt.Tag = $k
    $bt.Font = New-Object Drawing.Font 'Segoe UI', 9
    $bt.Size = New-Object Drawing.Size $bw, 36; $bt.Location = New-Object Drawing.Point $x, ($y0 + 16)
    $bt.Add_Click({ param($s, $e) Cmp-Direita ([string]$s.Tag) })
    $C.btns[$k] = $bt; $frm.Controls.Add($bt); $x += $bw + $bgap; $i++
  }

  $lN = New-Object Windows.Forms.Label; $lN.Text = 'Nome do TIFF:'; $lN.AutoSize = $true; $lN.Font = $lE.Font
  $lN.Location = New-Object Drawing.Point ($xr + 176), ($y0 + 58)
  $tN = New-Object Windows.Forms.TextBox; $tN.Text = $nome; $tN.Font = New-Object Drawing.Font 'Segoe UI', 11, ([Drawing.FontStyle]::Bold)
  $tN.TextAlign = 'Center'; $tN.Location = New-Object Drawing.Point ($xr + 176), ($y0 + 76); $tN.Width = 360; $C.tNome = $tN
  # a caixa 'aplicar a todas' saiu do ecra (o botao 'Este em todas' faz o mesmo); fica so como valor interno
  $chk = New-Object Windows.Forms.CheckBox; $chk.Visible = $false; $C.chk = $chk

  $fB = New-Object Drawing.Font 'Segoe UI', 10, ([Drawing.FontStyle]::Bold)
  $xb = [int](($W - (4 * 80 + 3 * 16)) / 2); $yb = $y0 + 128; $fB = New-Object Drawing.Font 'Segoe UI', 9, ([Drawing.FontStyle]::Bold)
  $bP = New-Object EasyButton; $bP.SetEstilo(2); $bP.Text = 'Parar'; $bP.Font = $fB; $bP.Size = New-Object Drawing.Size 80, 30; $bP.Location = New-Object Drawing.Point $xb, $yb
  $bS = New-Object EasyButton; $bS.SetEstilo(2); $bS.Text = 'Saltar'; $bS.Font = $fB; $bS.Size = New-Object Drawing.Size 80, 30; $bS.Location = New-Object Drawing.Point ($xb + 96), $yb
  $bT = New-Object EasyButton; $bT.SetEstilo(2); $bT.Text = 'Todas'; $bT.Font = $fB; $bT.Size = New-Object Drawing.Size 80, 30; $bT.Location = New-Object Drawing.Point ($xb + 192), $yb
  $bG = New-Object EasyButton; $bG.SetEstilo(2); $bG.Text = 'Save'; $bG.Font = $fB; $bG.Size = New-Object Drawing.Size 80, 30; $bG.Location = New-Object Drawing.Point ($xb + 288), $yb
  $bG.Add_Click({ Cmp-Fechar 'gravar' }); $bS.Add_Click({ Cmp-Fechar 'saltar' }); $bP.Add_Click({ Cmp-Fechar 'parar' })
  $bT.Add_Click({ $script:Cmp.chk.Checked = $true; Cmp-Fechar 'gravar' })

  # caixa 'Qualidade de saida' (direita) e atalhos (esquerda)
  # cartao branco com sombra: encostado a direita, centrado na vertical da faixa de baixo
  $qb = New-Object EasyCartao; $sm = $qb.Sombra
  $qb.Size = New-Object Drawing.Size (250 + 2 * $sm), (92 + 2 * $sm); $qb.Location = New-Object Drawing.Point ($W - 16 - 250 - $sm), ($y0 + 79 - 46 - $sm)
  $qt = New-Object Windows.Forms.Label; $qt.Text = 'Qualidade de saida'; $qt.AutoSize = $false; $qt.TextAlign = 'MiddleCenter'
  $qt.Font = New-Object Drawing.Font 'Segoe UI', 9, ([Drawing.FontStyle]::Bold); $qt.BackColor = [Drawing.Color]::White
  $qt.Size = New-Object Drawing.Size 246, 20; $qt.Location = New-Object Drawing.Point (2 + $sm), (8 + $sm)
  $info = New-Object Windows.Forms.Label; $info.AutoSize = $false; $info.TextAlign = 'MiddleCenter'; $info.Font = New-Object Drawing.Font 'Segoe UI', 9, ([Drawing.FontStyle]::Bold)
  $info.BackColor = [Drawing.Color]::White; $info.Size = New-Object Drawing.Size 244, 58; $info.Location = New-Object Drawing.Point (3 + $sm), (30 + $sm); $C.info = $info
  $qb.Controls.AddRange(@($qt, $info))
  $dica = New-Object Windows.Forms.Label; $dica.AutoSize = $true; $dica.ForeColor = [Drawing.Color]::FromArgb(90, 90, 90)
  $dica.Text = "Roda = zoom`nArrastar = mover`nDuplo clique = 100%`n1-7 = modo`nEnter = gravar"
  $dica.Font = New-Object Drawing.Font 'Segoe UI', 8
  $dica.Location = New-Object Drawing.Point 16, ($y0 + 79 - [int]([Windows.Forms.TextRenderer]::MeasureText($dica.Text, $dica.Font).Height / 2))

  # barra 'a gerar': todo o comprimento, por baixo da imagem e por cima dos modos (enche enquanto gera)
  $cbar = New-Object EasyProgress; $cbar.Height = 16; $cbar.Width = $W - 28
  $cbar.Location = New-Object Drawing.Point 14, ($H - 182 - 20); $cbar.Visible = $true; $C.bar = $cbar

  $frm.Controls.AddRange(@($ba, $lE, $cb, $lN, $tN, $bG, $bS, $bP, $bT, $qb, $dica, $cbar))
  $frm.Add_KeyDown({ param($s, $e)
    if ($script:Cmp.tNome.Focused) { if ($e.KeyCode -eq 'Return') { Cmp-Fechar 'gravar' }; return }
    $n = [int]$e.KeyCode - [int][Windows.Forms.Keys]::D1
    if ($n -lt 0 -or $n -gt 8) { $n = [int]$e.KeyCode - [int][Windows.Forms.Keys]::NumPad1 }
    $ks = @($script:Cmp.btns.Keys)
    if ($n -ge 0 -and $n -lt $ks.Count) { Cmp-Direita $ks[$n]; $e.Handled = $true }
    elseif ($e.KeyCode -eq 'Return') { Cmp-Fechar 'gravar' } })
  $frm.Add_FormClosing({ param($s, $e)
    if (-not $script:Cmp) { return }
    if ($script:Cmp.viaBotao) { return }                               # fechado por um botao: segue normal
    if ($script:Cmp.gerando) { $script:Parar = $true; $e.Cancel = $true; return }   # a gerar: aborta e fecha a seguir
    $r = [EasyBox]::Show('Quer cancelar e parar o tratamento das imagens?', 'EasyScan', 'YesNo', 'Question')
    if ($r -eq 'Yes') { $script:Cmp.acao = 'parar'; $script:Parar = $true } else { $e.Cancel = $true } })
  Cmp-Direita $pre
  $frm.StartPosition = 'Manual'; $frm.Location = New-Object Drawing.Point ($wa.X + [int](($wa.Width - $W) / 2)), ($wa.Y + [int](($wa.Height - $H) / 2))
  [void]$frm.ShowDialog($form)

  $out = @{ acao = $C.acao; modelo = $C.modelo; nome = (Limpar-Nome $C.tNome.Text); todas = $C.chk.Checked }
  $ba.Clear(); foreach ($im in $C.imgs.Values) { $im.Dispose() }; $frm.Dispose(); $script:Cmp = $null
  [GC]::Collect()
  return $out
}

# ------------------------------------------------------------------ trabalho principal
$ExtImagem = @('.jpg', '.jpeg', '.png', '.tif', '.tiff', '.bmp')
function E-Imagem([string]$f) { return $ExtImagem -contains [IO.Path]::GetExtension($f).ToLower() }
function E-Pdf([string]$f) { return @('.ai', '.pdf') -contains [IO.Path]::GetExtension($f).ToLower() }
function Tem-Corel { try { return ($null -ne [Type]::GetTypeFromProgID('CorelDRAW.Application')) } catch { return $false } }
function Tem-Illustrator { try { return ($null -ne [Type]::GetTypeFromProgID('Illustrator.Application')) } catch { return $false } }
# coloca os TIFF numa prancheta nova do .ai (o Illustrator abre sozinho; a prancheta original fica igual)
function Colocar-Illustrator([string]$ai, [string]$pasta, $pares, [string]$tmp) {
  if (-not (Tem-Illustrator)) { Log '  (Colocar no Illustrator: o Illustrator nao esta instalado neste computador.)'; return }
  $lst = @(foreach ($pp in $pares) { $a = ([string]$pp) -split ';'; $wh = $a[0] -split 'x'; @{ w = [int]$wh[0]; h = [int]$wh[1]; f = (Join-Path $pasta $a[2]) } })
  $cfg = @{ ai = $ai; tifs = $lst } | ConvertTo-Json -Depth 4 -Compress
  $fj = Join-Path $tmp 'ai.jsx'; [IO.File]::WriteAllText($fj, $JSX_AI.Replace('__CFG__', $cfg), (New-Object Text.UTF8Encoding $true))
  $fo = Join-Path $tmp 'ai.txt'; $fp = Join-Path $tmp 'ai.ps1'
  $hp = 'param($j, $o)' + "`r`n" + 'try { $app = New-Object -ComObject Illustrator.Application; try { $r = $app.DoJavaScriptFile($j) } catch { $r = $app.DoJavaScript([IO.File]::ReadAllText($j)) }; [IO.File]::WriteAllText($o, [string]$r) } catch { [IO.File]::WriteAllText($o, (''ERRO '' + $_.Exception.Message)) }'
  [IO.File]::WriteAllText($fp, $hp)
  Log '  A colocar as imagens numa prancheta nova do Illustrator (pode demorar a abrir)...'
  $pa = Start-Process -FilePath 'powershell.exe' -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$fp`"", "`"$fj`"", "`"$fo`"") -WindowStyle Hidden -PassThru
  $fim = [DateTime]::UtcNow.AddMinutes(6)
  while (-not $pa.HasExited -and [DateTime]::UtcNow -lt $fim) { Esperar 300 }
  $r = ''; if (Test-Path -LiteralPath $fo) { $r = [IO.File]::ReadAllText($fo).Trim() }
  if ($r -match '^OK (\d+) de (\d+)') { Log ("  Prancheta 'EasyScan' criada com {0} de {1} imagens trocadas. Veja no Illustrator e guarde (Ctrl+S) se estiver bem." -f $Matches[1], $Matches[2]) }
  elseif ($r) { Log "  (Colocar no Illustrator falhou: $r)" } else { Log '  (Colocar no Illustrator: o Illustrator nao respondeu.)' }
}
# JPEG/PNG/TIFF solto -> PNG temporario com o mesmo nome que o extrator do Corel usa (bitmap_01_LxA.png)
function Imagem-Para-Png([string]$src, [string]$dir) {
  New-Item -ItemType Directory -Force $dir | Out-Null
  $bytes = [IO.File]::ReadAllBytes($src)
  $ms = New-Object IO.MemoryStream(, $bytes)
  $img = [Drawing.Image]::FromStream($ms)
  try {
    # rodar conforme a orientacao EXIF (fotos de telemovel)
    if ($img.PropertyIdList -contains 0x0112) {
      $o = [BitConverter]::ToUInt16($img.GetPropertyItem(0x0112).Value, 0)
      $rf = switch ($o) { 2 { 'RotateNoneFlipX' } 3 { 'Rotate180FlipNone' } 4 { 'Rotate180FlipX' } 5 { 'Rotate90FlipX' } 6 { 'Rotate90FlipNone' } 7 { 'Rotate270FlipX' } 8 { 'Rotate270FlipNone' } default { $null } }
      if ($rf) { $img.RotateFlip([Drawing.RotateFlipType]$rf) }
    }
    $bmp = New-Object Drawing.Bitmap $img.Width, $img.Height, ([Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [Drawing.Graphics]::FromImage($bmp); $g.DrawImage($img, 0, 0, $img.Width, $img.Height); $g.Dispose()
    $out = Join-Path $dir ('bitmap_01_{0}x{1}.png' -f $bmp.Width, $bmp.Height)
    $bmp.Save($out, [Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
    return $out
  } finally { $img.Dispose(); $ms.Dispose() }
}

function Tratar-Cdr([string]$cdr, [string]$destino, [string]$motor, [bool]$forcarTexto, [bool]$preview, [bool]$incluirYce, [bool]$colocarCorel) {
  $nomeCdr = [IO.Path]::GetFileName($cdr)
  $tmp = Join-Path $env:TEMP ('EasyScan_' + [guid]::NewGuid().ToString('N').Substring(0, 8))
  New-Item -ItemType Directory -Force $tmp | Out-Null
  $res = @{ ok = 0; mantidos = 0; erros = 0; pasta = '' }
  $pares = New-Object System.Collections.ArrayList   # (px -> ficheiro TIFF) para o CorelDRAW
  # pasta de saida: uma pasta com o nome do ficheiro do Corel; imagens soltas vao todas para "Imagens EasyScan <data>"
  if (E-Imagem $cdr) { $sub = 'Imagens EasyScan ' + (Get-Date -Format 'dd-MM-yyyy') }
  else { $sub = [IO.Path]::GetFileNameWithoutExtension($cdr) }
  $sub = ($sub -replace '[\\/:*?"<>|]', '_').Trim().TrimEnd('.'); if (-not $sub) { $sub = 'EasyScan' }
  $pasta = Join-Path $destino $sub
  $ext0 = [IO.Path]::GetExtension($cdr).ToLower()
  # .cdr / .ai: as imagens melhoradas vao sempre para a pagina 2 do proprio ficheiro (abre o programa se for preciso), sem pasta
  if ($script:ModoCorel -or ($ext0 -eq '.cdr' -and (Tem-Corel)) -or ($ext0 -eq '.ai' -and (Tem-Illustrator))) { $semPastaDoc = $true } else { $semPastaDoc = $false }
  if ($semPastaDoc -and ($ext0 -eq '.cdr' -or $ext0 -eq '.ai')) {
    $pasta = Join-Path $env:LOCALAPPDATA ('EasyScan\Corel\' + $sub + '_' + (Get-Date -Format 'yyyyMMdd_HHmmss'))
    $res.semPasta = $true; $colocarCorel = $true
  }
  # dentro do CorelDRAW (colocar na pagina 2): os TIFF ficam dentro do .cdr, nao e preciso pasta no Ambiente de Trabalho
  $soCorel = $colocarCorel -and ([IO.Path]::GetExtension($cdr).ToLower() -eq '.cdr') -and ($script:Formato -eq 'tif' -or $res.semPasta) -and (Test-Path -LiteralPath $CorelVbs)
  $pastaFinal = Join-Path $destino $sub
  if ($res.semPasta) { $pastaFinal = $pasta }   # aberto pelo botao do Corel: nunca cria pasta no Ambiente de Trabalho
  if ($soCorel) { $pasta = Join-Path $tmp 'tiff' }
  $feitoC = $false
  try {
    Log "--- $nomeCdr"
    $bmpDir = Join-Path $tmp 'bitmaps'; $nomeBase = ''; $ePdf = $false
    if (E-Imagem $cdr) {
      # imagem solta (JPEG, PNG...): um so bitmap, nome por defeito = nome do ficheiro
      [void](Imagem-Para-Png $cdr $bmpDir)
      $nomeBase = Limpar-Nome ([IO.Path]::GetFileNameWithoutExtension($cdr)); if (-not $nomeBase) { $nomeBase = 'imagem' }
    } elseif (E-Pdf $cdr) {
      # PDF ou Illustrator (.ai compativel com PDF): tira as imagens incorporadas
      if (-not $script:TemPdf) { throw 'Este computador nao conseguiu preparar a leitura de PDF / Illustrator.' }
      $ePdf = $true
      [PdfImg]::Iniciar($cdr, $bmpDir)
      while (-not [PdfImg]::Pronto) { Esperar 200 }
      $er = [PdfImg]::Erro
      if ($er -eq 'SEMPDF') { throw 'Este .ai foi gravado sem a opcao "Criar ficheiro compativel com PDF". Abra-o no Illustrator e grave de novo com essa opcao ligada.' }
      if ($er -eq 'PROTEGIDO') { throw 'Este PDF esta protegido com senha.' }
      if ($er) { throw "Nao consegui ler o ficheiro: $er" }
      $extra = @(); if ([PdfImg]::Cmyk) { $extra += "$([PdfImg]::Cmyk) em CMYK, passadas a RGB" }; if ([PdfImg]::Ignoradas) { $extra += "$([PdfImg]::Ignoradas) num formato que nao consigo ler" }
      Log ("Encontrei {0} imagens" -f [PdfImg]::Total + $(if ($extra.Count) { ' (' + ($extra -join ', ') + ')' } else { '' }))
      if ([PdfImg]::Total -eq 0) { Log 'Este ficheiro nao tem imagens para melhorar.'; return $res }
    } else {
    $copia = Join-Path $tmp 'copia.zip'
    Copy-Item -LiteralPath $cdr -Destination $copia
    $dat = Join-Path $tmp 'Bitmaps.dat'
    $z = $null
    try { $z = [IO.Compression.ZipFile]::OpenRead($copia) } catch { throw 'Este .cdr nao esta no formato recente (ZIP). Abra-o no CorelDRAW e grave de novo.' }
    try {
      $en = $z.Entries | Where-Object { $_.FullName -ieq 'content/data/Bitmaps.dat' } | Select-Object -First 1
      if (-not $en) { $en = $z.Entries | Where-Object { $_.Name -ieq 'Bitmaps.dat' } | Select-Object -First 1 }
      if (-not $en) { Log 'Este ficheiro nao tem bitmaps.'; return $res }
      [IO.Compression.ZipFileExtensions]::ExtractToFile($en, $dat, $true)
    } finally { $z.Dispose() }

    $out = Join-Path $tmp 'extrair.txt'
    $a = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$Extrator`"", "`"$dat`"", "`"$bmpDir`"", '-flip')
    $p = Start-Process -FilePath 'powershell.exe' -ArgumentList $a -WindowStyle Hidden -PassThru -RedirectStandardOutput $out
    while (-not $p.HasExited) { Esperar 200 }
    }
    $pngs = @(Get-ChildItem -LiteralPath $bmpDir -Filter 'bitmap_*.png' -ErrorAction SilentlyContinue | Sort-Object Name)
    $cmyk = @(Get-ChildItem -LiteralPath $bmpDir -Filter 'bitmap_*_CMYK.tif' -ErrorAction SilentlyContinue)
    if (-not $nomeBase -and -not $ePdf) { Log ("Encontrei {0} bitmaps RGB" -f $pngs.Count + $(if ($cmyk.Count) { " e $($cmyk.Count) CMYK (ficam como estao no Corel)" } else { '' })) }
    $res.mantidos += $cmyk.Count

    $i = 0
    foreach ($f in $pngs) {
      $i++; Progresso ([int](100 * ($i - 1) / [Math]::Max(1, $pngs.Count)))
      if ($f.Name -notmatch '^bitmap_(\d+)_(\d+)x(\d+)\.png$') { continue }
      $nn = $Matches[1]; $w = [int]$Matches[2]; $h = [int]$Matches[3]; $lado = [Math]::Max($w, $h)
      $tag = "bitmap $nn (${w}x${h})"
      if ($nomeBase) { $tag = "$nomeCdr (${w}x${h})" }
      if ($lado -lt 32) { Log "$tag e demasiado pequeno - ignorado."; $res.mantidos++; continue }
      try {
        $info = $null
        try { $info = Analisar-Imagem $f.FullName } catch { Log "  (Claude nao respondeu: $($_.Exception.Message))" }
        $nome = "imagem_$nn"; if ($nomeBase) { $nome = $nomeBase + '_melhorada' }; $tipo = 'foto'
        if ($info) { if ($info.nome) { $nome = $info.nome }; $tipo = $info.tipo }
        if ($forcarTexto) { $tipo = 'texto' }
        $gerados = New-Object System.Collections.ArrayList
        try {
          if ($preview -and -not $script:ModeloFixo) {
            $lista = @('nitido', 'upscayl-standard-4x', 'ultrasharp-4x', 'digital-art-4x', 'high-fidelity-4x')
            if (($incluirYce -or $motor -eq 'youcam') -and $script:MostrarZenit) { $lista += 'youcam' }
            # gerar so a 1a (a recomendada); as outras geram-se so quando o utilizador carrega no botao
            $pre = $motor; if ($pre -eq 'auto' -or $pre -notin $lista) { $pre = Modelo-Auto $tipo }
            if ($pre -notin $lista) { $pre = $lista[0] }
            Log "$tag -> '$nome' ($tipo), a gerar $(Rotulo $pre) para comparar..."
            $resultados = [ordered]@{}
            foreach ($cand in (@($pre) + $lista)) {
              if ($resultados.Contains($cand)) { continue }
              try { $r = @(Correr-Motor $cand $f.FullName $tipo $w $h $tmp $nn)[-1]; $resultados[$cand] = $r; [void]$gerados.Add($r.ficheiro); break }
              catch { if ($script:Parar) { throw }; Log "  $(Rotulo $cand) nao deu: $($_.Exception.Message)" }
            }
            if ($resultados.Count -eq 0) { throw 'Nenhum modo conseguiu melhorar esta imagem.' }
            $pre = @($resultados.Keys)[0]
            $sel = Mostrar-Comparacao $f.FullName $resultados $pre $nome $tag $tipo $lista $w $h $tmp $nn $gerados
            if ($sel.acao -eq 'parar') { $script:Parar = $true; throw 'Parado pelo utilizador.' }
            if ($sel.acao -ne 'gravar') { Log '  saltada (fica a original no ficheiro).'; $res.mantidos++; continue }
            if ($sel.nome) { $nome = $sel.nome }
            if ($sel.todas) { $script:ModeloFixo = $sel.modelo; Log "  a partir daqui usa sempre $(Rotulo $sel.modelo)." }
            $escolhido = $resultados[$sel.modelo]
          } else {
            $k = $motor; if ($script:ModeloFixo) { $k = $script:ModeloFixo }
            if ($k -eq 'auto') { $k = Modelo-Auto $tipo }
            Log "$tag -> '$nome' ($tipo), $(Rotulo $k)..."
            $escolhido = @(Correr-Motor $k $f.FullName $tipo $w $h $tmp $nn)[-1]; [void]$gerados.Add($escolhido.ficheiro)
          }
          if (-not (Test-Path -LiteralPath $pasta)) { New-Item -ItemType Directory -Force $pasta | Out-Null; if (-not $res.semPasta -and -not $soCorel) { Log "  pasta: $pasta" } }
          $res.pasta = $pasta
          $fmt = $script:Formato; if ($fmt -notin @('tif', 'png', 'jpg') -or $res.semPasta) { $fmt = 'tif' }
          $tif = Caminho-Livre $pasta $nome ('.' + $fmt)
          $tam = [YcTiff]::Go($escolhido.ficheiro, $f.FullName, $tif, $fmt)
          [void]$pares.Add("${w}x${h};*;" + [IO.Path]::GetFileName($tif))
          Log ("  OK  {0}  ({1}, {2})" -f [IO.Path]::GetFileName($tif), $tam, $escolhido.como)
          $res.ok++
        } finally {
          foreach ($gf in $gerados) { Remove-Item -LiteralPath $gf -Force -ErrorAction SilentlyContinue }
        }
      } catch {
        if ($script:Parar) { throw }
        Log "  ERRO em $tag : $($_.Exception.Message)"; $res.erros++
      }
    }
    Progresso 100
    # colocar os TIFF numa pagina 2 do CorelDRAW (como o plugin antigo)
    if ($colocarCorel -and $pares.Count -gt 0 -and [IO.Path]::GetExtension($cdr).ToLower() -eq '.ai') {
      try { Colocar-Illustrator $cdr $res.pasta $pares $tmp } catch { if ($script:Parar) { throw }; Log "  (Colocar no Illustrator falhou: $($_.Exception.Message))" }
    }
    elseif ($colocarCorel -and -not $nomeBase -and -not $ePdf -and $pares.Count -gt 0) {
      if ($script:Formato -ne 'tif' -and -not $res.semPasta) {
        Log '  (Colocar no Corel: so funciona com TIFF - ignorado.)'
      } elseif (-not (Test-Path -LiteralPath $CorelVbs)) {
        Log '  (Colocar no Corel: falta o corel_pagina2_tiff.vbs.)'
      } else {
        try {
          $mapa = Join-Path $res.pasta 'mapa.txt'
          [IO.File]::WriteAllText($mapa, ($pares -join [Environment]::NewLine), [Text.Encoding]::Default)   # sem BOM: o VBScript le em ANSI
          Log '  A colocar as imagens na pagina 2 do CorelDRAW (abre o CorelDRAW se estiver fechado)...'
          $saidaC = Join-Path $tmp 'corel.txt'
          $pc = Start-Process -FilePath 'cscript.exe' -ArgumentList @('//nologo', "`"$CorelVbs`"", "`"$cdr`"", "`"$($res.pasta)`"", "`"$mapa`"") -WindowStyle Hidden -PassThru -RedirectStandardOutput $saidaC
          while (-not $pc.HasExited) { Esperar 300 }
          $okC = $false
          if (Test-Path $saidaC) { foreach ($ln in (Get-Content -LiteralPath $saidaC)) { if ($ln.Trim()) { Log "    $ln" }; if ($ln -match 'Trocados:\s*([1-9]\d*)') { $okC = $true } } }
          if ($okC) { Log '  Pagina 2 criada. Veja no CorelDRAW e guarde (Ctrl+S) se estiver bem.' }
          else { Log '  (O CorelDRAW nao trocou as imagens.)' }
        } catch { $okC = $false; Log "  (Colocar no Corel falhou: $($_.Exception.Message))" }
        if ($soCorel -and $okC) { $feitoC = $true; $res.pasta = '' }   # os TIFF ja estao dentro do .cdr: a pasta temporaria e apagada no fim
      }
    }
    return $res
  } finally {
    # TIFF que nao chegaram a entrar no CorelDRAW (erro ou PARAR): vao para a pasta normal, para nao se perderem
    if ($soCorel -and -not $feitoC -and (Test-Path -LiteralPath $pasta)) {
      try {
        $tfs = @(Get-ChildItem -LiteralPath $pasta -Filter '*.tif')
        if ($tfs.Count) { New-Item -ItemType Directory -Force $pastaFinal | Out-Null; $tfs | Copy-Item -Destination $pastaFinal -Force; $res.pasta = $pastaFinal; Log "  Os TIFF ficaram em: $pastaFinal" }
      } catch { }
    }
    Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue   # apaga PNG e ficheiros temporarios
  }
}

function Iniciar {
  if ($script:Ocupado) { return }
  if ($script:Fila.Count -eq 0) { [void][EasyBox]::Show('Arraste primeiro um ficheiro (CorelDRAW, Illustrator, PDF ou imagem) para a janela.', 'EasyScan'); return }
  $destino = $txtDestino.Text.Trim().Trim('"')
  # so .cdr / .ai: vai tudo para dentro do ficheiro, nao e preciso pasta
  $soDocs = (@($script:Fila | Where-Object { $e = ([string]$_).ToLower(); -not (($e.EndsWith('.cdr') -and (Tem-Corel)) -or ($e.EndsWith('.ai') -and (Tem-Illustrator))) }).Count -eq 0)
  if ($soDocs -and (-not $destino -or -not (Test-Path -LiteralPath $destino))) { $destino = [Environment]::GetFolderPath('Desktop') }
  if (-not $destino) { [void][EasyBox]::Show('Escreva a pasta onde gravar os TIFF.', 'EasyScan'); $txtDestino.Focus(); return }
  try { New-Item -ItemType Directory -Force $destino | Out-Null } catch { [void][EasyBox]::Show("Nao consigo criar a pasta:`n$destino", 'EasyScan'); return }
  if ((Es-ProtegidoAtivo) -and -not (Es-Desbloqueado)) {
    if ((Es-Usos) -ge $EsTrialUsos) {
      if (-not (Pedir-Desbloqueio)) { Log 'Avaliacao terminada (10 utilizacoes). Acesso nao autorizado.'; return }
    } else { Es-UsosInc }   # conta esta utilizacao
  }
  $script:Cfg.destino = $destino; $script:Cfg.motor = $script:Motor; $script:Cfg.formato = $script:Formato
  $script:Cfg.preview = [string]$chkPreview.Checked; $script:Cfg.youcamCmp = [string]$chkYce.Checked; Gravar-Config
  $script:Ocupado = $true; $script:Parar = $false; $script:ModeloFixo = $null
  if ($script:Cfg.tgAviso -eq 'True' -and $script:Cfg.tgToken) {
    try { [void](Telegram-Enviar ("EasyScan em uso`nPC: $env:COMPUTERNAME`nFicheiros: $($script:Fila.Count)`n$(Get-Date -Format 'dd-MM-yyyy HH:mm')")) } catch { Log "  (aviso nao enviado)" }
  }
  $btnIniciar.Text = 'PARAR'; $drop.Enabled = $false; Bloquear-Opcoes $true; $script:barra.Iniciar()
  $tot = @{ ok = 0; mantidos = 0; erros = 0 }; $pastas = New-Object System.Collections.ArrayList
  try {
    foreach ($cdr in @($script:Fila)) {
      $r = @(Tratar-Cdr $cdr $destino $script:Motor $chkTexto.Checked $chkPreview.Checked $chkYce.Checked $chkCorel.Checked)[-1]
      foreach ($k in @('ok', 'mantidos', 'erros')) { $tot[$k] += $r[$k] }
      if ($r.pasta -and -not $r.semPasta -and -not $pastas.Contains($r.pasta)) { [void]$pastas.Add($r.pasta) }
    }
    Log ("CONCLUIDO: {0} TIFF gravados, {1} mantidos, {2} com erro." -f $tot.ok, $tot.mantidos, $tot.erros)
    if ($script:AvisoIA -and -not $script:AvisoIAMostrado) { $script:AvisoIAMostrado = $true; Aviso-SoNitido $script:AvisoIA }
    foreach ($pa in $pastas) { Start-Process explorer.exe "`"$pa`"" }
    $script:Fila.Clear(); $drop.Textos('Arrasta para aqui CorelDRAW, Illustrator, PDF ou imagens', '(.cdr  .ai  .pdf  .jpg  .png  .tif)  ou clica para escolher')
  } catch {
    Log "PARADO: $($_.Exception.Message)"
  } finally {
    Fechar-Chrome
    $script:Ocupado = $false; $script:Parar = $false; $script:ModeloFixo = $null
    $script:barra.Parar(); $script:barra.Value = 0
    $btnIniciar.Text = 'MELHORAR'; $drop.Enabled = $true; Bloquear-Opcoes $false
  }
}

# 'Colocar os TIFF no CorelDRAW' so faz sentido (e so fica ativo) quando ha um .cdr na lista
function Tem-Cdr { return (@($script:Fila | Where-Object { $e = ([string]$_).ToLower(); $e.EndsWith('.cdr') -or $e.EndsWith('.ai') }).Count -gt 0) }
function Ver-Corel { try { $chkCorel.Enabled = (-not $script:Ocupado) -and (Tem-Cdr) } catch { } }
function Juntar-Ficheiros([string[]]$lista) {
  foreach ($f in $lista) {
    if ($f -and ($f.ToLower().EndsWith('.cdr') -or (E-Pdf $f) -or (E-Imagem $f)) -and (Test-Path -LiteralPath $f) -and -not $script:Fila.Contains($f)) { [void]$script:Fila.Add($f) }
  }
  if ($script:Fila.Count -eq 1) { $drop.Textos([IO.Path]::GetFileName($script:Fila[0]), 'pronto - carregue em MELHORAR') }
  elseif ($script:Fila.Count -gt 1) { $drop.Textos("$($script:Fila.Count) ficheiros", 'prontos - carregue em MELHORAR') }
  Ver-Corel
  try { if (@($lista | Where-Object { ([string]$_).ToLower().EndsWith('.ai') }).Count -gt 0 -and (Tem-Illustrator)) { $chkCorel.Checked = $true } } catch { }
}

function Definicoes-Simples {
  $f = New-Object EasyForm; $f.Titulo = 'DEFINICOES'; $f.ClientSize = New-Object Drawing.Size 400, 190; $f.StartPosition = 'CenterParent'
  $l = New-Object Windows.Forms.Label; $l.Text = 'Caminho do chrome.exe (vazio = automatico):'; $l.AutoSize = $true; $l.Location = New-Object Drawing.Point 22, 50
  $tChr = New-Object Windows.Forms.TextBox; $tChr.Text = $script:Cfg.chrome; $tChr.Location = New-Object Drawing.Point 22, 68; $tChr.Width = 356
  $v = New-Object Windows.Forms.Label; $v.Text = "EasyScan v$EsVersao"; $v.AutoSize = $true; $v.ForeColor = [Drawing.Color]::Gray; $v.Location = New-Object Drawing.Point 22, 100
  $ok = New-Object EasyButton; $ok.Text = 'GRAVAR'; $ok.SetDestaque($true); $ok.Size = New-Object Drawing.Size 174, 40; $ok.Location = New-Object Drawing.Point 22, 132
  $cx = New-Object EasyButton; $cx.Text = 'CANCELAR'; $cx.Size = New-Object Drawing.Size 174, 40; $cx.Location = New-Object Drawing.Point 204, 132
  $ok.Add_Click({ $script:Cfg.chrome = $tChr.Text.Trim().Trim('"'); Gravar-Config; $f.Close() })
  $cx.Add_Click({ $f.Close() })
  $f.Controls.AddRange(@($l, $tChr, $v, $ok, $cx))
  [void]$f.ShowDialog($form)
}
# cria no ambiente de trabalho o "EasyScan Instalacao.zip" para os colegas (sem chaves; autorizacao ligada)
function Criar-Instalacao {
  # desde a 4.5 a instalacao nao leva chaves: os nomes e o Telegram passam pelo servidor da Graphic Producer
  $desk = [Environment]::GetFolderPath('Desktop')
  $zip = Join-Path $desk 'EasyScan Instalacao.zip'
  $tmp = Join-Path $env:TEMP ('es_inst_' + [guid]::NewGuid().ToString('N'))
  $dst = Join-Path $tmp 'EasyScan'
  [Windows.Forms.Cursor]::Current = [Windows.Forms.Cursors]::WaitCursor
  try {
    New-Item -ItemType Directory -Force $dst | Out-Null
    $fora = @('admin.dat', 'config.json', 'EasyScan.icover', 'Claude outputs', 'desktop.ini')
    Get-ChildItem -LiteralPath $Aqui -Force | Where-Object { ($fora -notcontains $_.Name) -and ($_.Name -notlike 'EasyScan_Ativador*') -and ($_.Name -notlike '*.zip') } |
      ForEach-Object { Copy-Item -LiteralPath $_.FullName -Destination $dst -Recurse -Force }
    $c = [ordered]@{ destino = ''; motor = $script:Cfg.motor; formato = 'tif'; preview = 'True'; youcamCmp = 'False'
      anthropicKey = ''; modelo = $script:Cfg.modelo; chrome = ''
      tgToken = ''; tgChat = ''; tgAviso = 'False'; tgGate = 'True'
      tgMensagem = $script:Cfg.tgMensagem; tgNome = ''; updateUrl = $script:Cfg.updateUrl }
    $c | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $dst 'config.json') -Encoding UTF8
    if (Test-Path -LiteralPath $zip) { Remove-Item -LiteralPath $zip -Force }
    [IO.Compression.ZipFile]::CreateFromDirectory($tmp, $zip, [IO.Compression.CompressionLevel]::Optimal, $false)
    [void][EasyBox]::Show("Pronto: 'EasyScan Instalacao.zip' esta no ambiente de trabalho.`nE esse que se da aos colegas.", 'EasyScan', 'OK', 'Information')
  } catch {
    [void][EasyBox]::Show("Nao consegui criar a instalacao:`n$($_.Exception.Message)", 'EasyScan', 'OK', 'Warning')
  } finally {
    [Windows.Forms.Cursor]::Current = [Windows.Forms.Cursors]::Default
    try { Remove-Item -LiteralPath $tmp -Recurse -Force } catch { }
  }
}
function Definicoes {
  if (-not (Es-Admin)) { Definicoes-Simples; return }
  $f = New-Object EasyForm; $f.Titulo = 'DEFINICOES (ADMINISTRADOR)'; $f.ClientSize = New-Object Drawing.Size 400, 660; $f.StartPosition = 'CenterParent'
  $mk = { param($t, $v, $pw)
    $l = New-Object Windows.Forms.Label; $l.Text = $t; $l.AutoSize = $true; $l.Location = New-Object Drawing.Point 22, $script:yy; $f.Controls.Add($l)
    $tb = New-Object Windows.Forms.TextBox; $tb.Text = $v; $tb.Location = New-Object Drawing.Point 22, ($script:yy + 18); $tb.Width = 356; $tb.UseSystemPasswordChar = $pw; $f.Controls.Add($tb)
    $script:yy += 50; return $tb }
  $script:yy = 46
  $tKey = & $mk 'Chave da API do Claude (nomes das imagens, sk-ant-...):' $script:Cfg.anthropicKey $true
  $tMod = & $mk 'Modelo do Claude:' $script:Cfg.modelo $false
  $tChr = & $mk 'Caminho do chrome.exe (vazio = automatico):' $script:Cfg.chrome $false

  $sep = New-Object Windows.Forms.Label; $sep.Text = 'Avisos (opcional)'; $sep.AutoSize = $true
  $sep.Font = New-Object Drawing.Font 'Segoe UI', 9, ([Drawing.FontStyle]::Bold); $sep.ForeColor = [Drawing.Color]::FromArgb(120, 90, 0)
  $sep.Location = New-Object Drawing.Point 22, ($script:yy + 2); $f.Controls.Add($sep); $script:yy += 26
  $tTok = & $mk 'Codigo de ligacao:' $script:Cfg.tgToken $true
  $tCht = New-Object Windows.Forms.TextBox; $tCht.Text = $script:Cfg.tgChat; $tCht.Location = New-Object Drawing.Point 22, ($script:yy + 18); $tCht.Width = 230
  $lCht = New-Object Windows.Forms.Label; $lCht.Text = 'Destino dos avisos:'; $lCht.AutoSize = $true; $lCht.Location = New-Object Drawing.Point 22, $script:yy
  $bCht = New-Object EasyButton; $bCht.Text = 'DESCOBRIR'; $bCht.Size = New-Object Drawing.Size 120, 26; $bCht.Location = New-Object Drawing.Point 258, ($script:yy + 17)
  $f.Controls.AddRange(@($lCht, $tCht, $bCht)); $script:yy += 50

  $chkAv = New-Object Windows.Forms.CheckBox; $chkAv.Text = 'Avisar sempre que o programa for usado'; $chkAv.AutoSize = $true
  $chkAv.Location = New-Object Drawing.Point 22, $script:yy; $chkAv.Checked = ($script:Cfg.tgAviso -eq 'True'); $f.Controls.Add($chkAv); $script:yy += 24
  $chkGt = New-Object Windows.Forms.CheckBox; $chkGt.Text = 'Pedir autorizacao (com horas) para abrir e usar'; $chkGt.AutoSize = $true
  $chkGt.Location = New-Object Drawing.Point 22, $script:yy; $chkGt.Checked = ($script:Cfg.tgGate -eq 'True'); $f.Controls.Add($chkGt); $script:yy += 28
  $tMsg = & $mk 'Mensagem do pedido de autorizacao:' $script:Cfg.tgMensagem $false

  $bTest = New-Object EasyButton; $bTest.Text = 'TESTAR AVISO'; $bTest.Size = New-Object Drawing.Size 356, 34; $bTest.Location = New-Object Drawing.Point 22, $script:yy; $f.Controls.Add($bTest)

  $grava = {
    $script:Cfg.anthropicKey = $tKey.Text.Trim()
    $script:Cfg.modelo = $(if ($tMod.Text.Trim()) { $tMod.Text.Trim() } else { 'claude-haiku-5-5' })
    $script:Cfg.chrome = $tChr.Text.Trim().Trim('"')
    $script:Cfg.tgToken = $tTok.Text.Trim()
    $script:Cfg.tgChat = $tCht.Text.Trim()
    $script:Cfg.tgAviso = "$($chkAv.Checked)"
    $script:Cfg.tgGate = "$($chkGt.Checked)"
    $script:Cfg.tgMensagem = $(if ($tMsg.Text.Trim()) { $tMsg.Text.Trim() } else { 'Autoriza abrir o EasyScan?' })
    Gravar-Config
  }
  $bCht.Add_Click({
    try { & $grava; $id = Telegram-DescobrirChat
      if ($id) { $tCht.Text = $id; [void][EasyBox]::Show("Destino encontrado: $id", 'EasyScan') }
      else { [void][EasyBox]::Show('Nao encontrei mensagens. Abra a app de avisos, envie /start ao destino e depois carregue aqui.', 'EasyScan') } }
    catch { [void][EasyBox]::Show($_.Exception.Message, 'EasyScan') }
  })
  $bTest.Add_Click({
    try { & $grava
      if (Telegram-Enviar ("Teste do EasyScan - esta a funcionar! " + (Get-Date -Format 'HH:mm'))) { [void][EasyBox]::Show('Mensagem enviada. Confirme no telemovel.', 'EasyScan') } }
    catch { [void][EasyBox]::Show("Nao deu: $($_.Exception.Message)", 'EasyScan', 'OK', 'Warning') }
  })

  $bInst = New-Object EasyButton; $bInst.Text = 'CRIAR INSTALACAO PARA COLEGAS'; $bInst.Size = New-Object Drawing.Size 356, 38; $bInst.Location = New-Object Drawing.Point 22, 556
  $bInst.Add_Click({ & $grava; Criar-Instalacao })
  $f.Controls.Add($bInst)
  $ok = New-Object EasyButton; $ok.Text = 'GRAVAR'; $ok.SetDestaque($true); $ok.Size = New-Object Drawing.Size 174, 40; $ok.Location = New-Object Drawing.Point 22, 604
  $cx = New-Object EasyButton; $cx.Text = 'CANCELAR'; $cx.Size = New-Object Drawing.Size 174, 40; $cx.Location = New-Object Drawing.Point 204, 604
  $ok.Add_Click({ & $grava; $f.Close() })
  $cx.Add_Click({ $f.Close() })
  $f.Controls.AddRange(@($ok, $cx))
  [void]$f.ShowDialog($form)
}

# ------------------------------------------------------------------ janela
# versao INSTALACAO: a autorizacao fica sempre ligada (nao se desliga nas DEFINICOES)
if (-not (Es-Admin)) { $script:Cfg.tgGate = 'True' }   # clientes: subscricao sempre ativa (pelo servidor se nao houver token)
if (-not (Verificar-Licenca)) { exit }

# avaliacao por utilizacoes (contadas em cada MELHORAR, dentro de Iniciar)

$form = New-Object EasyForm
$form.Titulo = $(if (Es-Admin) { 'EASY SCAN   -   ADMINISTRADOR' } else { 'EASY SCAN' }); $form.Text = 'EasyScan'; $form.PodeMin = $true; $form.ClientSize = New-Object Drawing.Size 380, 826
$M = 22; $L = 336

$drop = New-Object EasyDrop; $drop.Location = New-Object Drawing.Point $M, 52; $drop.Size = New-Object Drawing.Size $L, 92

$lbl = New-Object Windows.Forms.Label; $lbl.Text = 'Criar a pasta das imagens em:'; $lbl.AutoSize = $true; $lbl.Font = New-Object Drawing.Font 'Segoe UI', 9, ([Drawing.FontStyle]::Bold)
$lbl.Location = New-Object Drawing.Point $M, 156
$txtDestino = New-Object Windows.Forms.TextBox; $txtDestino.Location = New-Object Drawing.Point $M, 178; $txtDestino.Width = 268
$txtDestino.Font = New-Object Drawing.Font 'Segoe UI', 10; $txtDestino.Text = $script:Cfg.destino
$btnPasta = New-Object EasyButton; $btnPasta.SetEstilo(1); $btnPasta.Text = '...'; $btnPasta.Size = New-Object Drawing.Size 64, 32; $btnPasta.Location = New-Object Drawing.Point ($M + 274), 174

$lblM = New-Object Windows.Forms.Label; $lblM.Text = 'Motor de melhoria:'; $lblM.AutoSize = $true; $lblM.Font = $lbl.Font; $lblM.Location = New-Object Drawing.Point $M, 218
$tip = New-Object Windows.Forms.ToolTip
$script:MotorBtns = [ordered]@{}
$script:MostrarZenit = (Es-Admin) -or (Es-ValidadeOk) -or (Es-Licenciado)   # o modo online so aparece depois de ativar
$motores = @(
  @('auto', 'Sem web - escolhe o modo conforme a imagem'),
  @('upscayl-standard-4x', 'Sem web - equilibrado, bom para fotografias'),
  @('ultrasharp-4x', 'Sem web - o mais nitido, bom para texto e contornos'),
  @('digital-art-4x', 'Sem web - ilustracoes, logotipos e desenhos'),
  @('high-fidelity-4x', 'Sem web - mais fiel ao original'),
  @('nitido', 'Sem web - logotipos e texto: mantem as letras, nao usa a placa grafica'),
  @('youcam', 'Precisa de web - qualidade alta (pode ser mais lento), maximo 4096 px'))
$i = 0
$nMot = @($motores | Where-Object { $_[0] -ne 'youcam' -or $script:MostrarZenit }).Count
$dy = $(if ($nMot -gt 6) { 40 } else { 0 })   # linha extra para o ZENIT (ao centro, por baixo do PRIME)
foreach ($mt in $motores) {
  if ($mt[0] -eq 'youcam' -and -not $script:MostrarZenit) { continue }
  $b = New-Object EasyButton; $b.SetEstilo(1); $b.Text = (Rotulo $mt[0]); $b.Tag = $mt[0]
  $b.Font = New-Object Drawing.Font 'Segoe UI', 8.5, ([Drawing.FontStyle]::Bold)
  $b.Size = New-Object Drawing.Size 114, 38
  $col = $(if ($i -eq 6 -and $nMot -eq 7) { 1 } else { $i % 3 })
  $b.Location = New-Object Drawing.Point ([int]($M + $col * 112)), ([int](240 + [Math]::Floor($i / 3) * 40))
  $tip.SetToolTip($b, $mt[1])
  $b.Add_Click({ param($s, $e) if (-not $script:Ocupado) { Escolher-Motor ([string]$s.Tag) } })
  $script:MotorBtns[$mt[0]] = $b; $form.Controls.Add($b); $i++
}

$lblF = New-Object Windows.Forms.Label; $lblF.Text = 'Gravar em:'; $lblF.AutoSize = $true; $lblF.Font = $lbl.Font
$lblF.Location = New-Object Drawing.Point $M, (334 + $dy); $form.Controls.Add($lblF)
$script:FmtBtns = [ordered]@{}
$fx = 0
foreach ($ft in @(@('tif', 'TIFF', 'TIFF com transparencia (sem fundo), LZW, 300 dpi - para o Corel'),
                  @('png', 'PNG', 'PNG com transparencia (sem fundo), 300 dpi'),
                  @('jpg', 'JPEG', 'JPEG qualidade 95, fundo branco (o JPEG nao tem transparencia), 300 dpi'))) {
  $b = New-Object EasyButton; $b.SetEstilo(1); $b.Text = $ft[1]; $b.Tag = $ft[0]
  $b.Font = New-Object Drawing.Font 'Segoe UI', 8.5, ([Drawing.FontStyle]::Bold)
  $b.Size = New-Object Drawing.Size 86, 36; $b.Location = New-Object Drawing.Point ([int]($M + 84 + $fx * 84)), (324 + $dy)
  $tip.SetToolTip($b, $ft[2])
  $b.Add_Click({ param($s, $e) if (-not $script:Ocupado) { Escolher-Formato ([string]$s.Tag) } })
  $script:FmtBtns[$ft[0]] = $b; $form.Controls.Add($b); $fx++
}
$chkPreview = New-Object Windows.Forms.CheckBox; $chkPreview.Text = 'Comparar ANTES / DEPOIS e escolher o melhor motor'; $chkPreview.AutoSize = $true
$chkPreview.Location = New-Object Drawing.Point ($M + 2), (370 + $dy); $chkPreview.BackColor = [Drawing.Color]::Transparent
$chkPreview.Font = New-Object Drawing.Font 'Segoe UI', 9, ([Drawing.FontStyle]::Bold); $chkPreview.Checked = ($script:Cfg.preview -eq 'True')
$tip.SetToolTip($chkPreview, 'Gera a imagem com todos os motores e abre uma janela com a barra ANTES / DEPOIS para escolher')
$chkPreview.Visible = $false   # substituida pelos dois botoes em destaque
$fMod = New-Object Drawing.Font 'Segoe UI', 9, ([Drawing.FontStyle]::Bold); $wMod = [int](($L + 4 - 6) / 2)
$btnCmp = New-Object EasyButton; $btnCmp.SetEstilo(1); $btnCmp.Text = 'VER ANTES / DEPOIS'; $btnCmp.Font = $fMod
$btnCmp.Size = New-Object Drawing.Size $wMod, 30; $btnCmp.Location = New-Object Drawing.Point $M, (366 + $dy)
$btnAut = New-Object EasyButton; $btnAut.SetEstilo(1); $btnAut.Text = ('TUDO AUTOM' + [char]0x00C1 + 'TICO'); $btnAut.Font = $fMod
$btnAut.Size = New-Object Drawing.Size $wMod, 30; $btnAut.Location = New-Object Drawing.Point ($M + $wMod + 6), (366 + $dy)
$tip.SetToolTip($btnCmp, 'Abre a janela ANTES / DEPOIS para escolher o melhor motor em cada imagem')
$tip.SetToolTip($btnAut, 'Faz tudo sozinho com o motor escolhido, sem abrir a janela ANTES / DEPOIS')
function Modo-Cmp([bool]$v) { $chkPreview.Checked = $v; $btnCmp.SetDestaque($v); $btnAut.SetDestaque(-not $v); $chkYce.Enabled = $v }
$btnCmp.Add_Click({ Modo-Cmp $true }); $btnAut.Add_Click({ Modo-Cmp $false })
$form.Controls.AddRange(@($btnCmp, $btnAut))
$chkYce = New-Object Windows.Forms.CheckBox; $chkYce.Text = 'Incluir tambem o ZENIT na comparacao'; $chkYce.AutoSize = $true
$chkYce.Location = New-Object Drawing.Point ($M + 2), (404 + $dy); $chkYce.BackColor = [Drawing.Color]::Transparent; $chkYce.Checked = ($script:Cfg.youcamCmp -eq 'True')
if ((-not $script:MostrarZenit) -or (-not (Es-Admin))) { $chkYce.Checked = $false; $chkYce.Visible = $false }
$chkTexto = New-Object Windows.Forms.CheckBox; $chkTexto.Text = 'Tratar todas as imagens como texto'; $chkTexto.AutoSize = $true
$chkTexto.Location = New-Object Drawing.Point ($M + 2), (426 + $dy); $chkTexto.BackColor = [Drawing.Color]::Transparent
$chkCorel = New-Object Windows.Forms.CheckBox; $chkCorel.Text = 'Colocar os TIFF no CorelDRAW / Illustrator (pagina 2)'; $chkCorel.AutoSize = $true
$chkCorel.Location = New-Object Drawing.Point ($M + 2), (448 + $dy); $chkCorel.BackColor = [Drawing.Color]::Transparent
if ((-not $script:MostrarZenit) -or (-not (Es-Admin))) { $chkTexto.Top = 411 + $dy; $chkCorel.Top = 444 + $dy }   # sem a linha do ZENIT: espaco distribuido
$tip.SetToolTip($chkCorel, 'No fim, cria uma pagina 2 no .cdr (ou uma prancheta nova no .ai) com os TIFF no lugar das imagens. A original fica igual.')

$btnIniciar = New-Object EasyButton; $btnIniciar.SetEstilo(3); $btnIniciar.Text = 'MELHORAR'
$btnIniciar.Font = New-Object Drawing.Font 'Segoe UI', 11, ([Drawing.FontStyle]::Bold)
$btnIniciar.Size = New-Object Drawing.Size ($L + 4), 46; $btnIniciar.Location = New-Object Drawing.Point $M, (478 + $dy)

$script:barra = New-Object EasyProgress; $script:barra.Location = New-Object Drawing.Point $M, (534 + $dy); $script:barra.Width = $L

$script:txtLog = New-Object Windows.Forms.TextBox; $txtLog = $script:txtLog
$txtLog.Multiline = $true; $txtLog.ReadOnly = $true; $txtLog.ScrollBars = 'Vertical'; $txtLog.WordWrap = $true
$txtLog.Font = New-Object Drawing.Font 'Consolas', 8.5; $txtLog.BackColor = [Drawing.Color]::FromArgb(248, 248, 248)
$txtLog.Location = New-Object Drawing.Point $M, (556 + $dy); $txtLog.Size = New-Object Drawing.Size $L, (138 - [int]($dy / 2))

$fBar = New-Object Drawing.Font 'Segoe UI', 8.5, ([Drawing.FontStyle]::Bold); $yBar = 708 + [int]($dy / 2)
$btnDef = New-Object EasyButton; $btnDef.SetEstilo(2); $btnDef.Text = 'DEFINICOES'; $btnDef.Font = $fBar; $btnDef.Size = New-Object Drawing.Size 120, 28; $btnDef.Location = New-Object Drawing.Point $M, $yBar
$btnAbrir = New-Object EasyButton; $btnAbrir.SetEstilo(2); $btnAbrir.Font = $fBar
if (Es-Admin) {
  $btnAbrir.Text = 'PASTA DOS FICHEIROS GRAVADOS'; $btnAbrir.Size = New-Object Drawing.Size ($L + 4 - 126), 28; $btnAbrir.Location = New-Object Drawing.Point ($M + 126), $yBar
} else {
  $btnDef.Visible = $false   # o cliente nao tem definicoes
  $btnAbrir.Text = 'ABRIR A PASTA DOS FICHEIROS GRAVADOS'; $btnAbrir.Size = New-Object Drawing.Size ($L + 4), 28; $btnAbrir.Location = New-Object Drawing.Point $M, $yBar
}
$tip.SetToolTip($btnAbrir, 'Abre a pasta onde o EasyScan grava os ficheiros melhorados')

$logo = New-Object EasyLogo; $logo.Size = New-Object Drawing.Size 58, 56; $logo.Location = New-Object Drawing.Point $M, (764 + [int]($dy / 2))
$cpy = New-Object Windows.Forms.Label; $cpy.Text = [char]0x00A9 + ' Copyright by Graphic Producer 2026'; $cpy.AutoSize = $true
$cpy.ForeColor = [Drawing.Color]::FromArgb(120, 120, 120); $cpy.Font = New-Object Drawing.Font 'Segoe UI', 8; $cpy.BackColor = [Drawing.Color]::Transparent
$cpy.Location = New-Object Drawing.Point ($M + 64), (800 + [int]($dy / 2))
$ver = New-Object Windows.Forms.Label; $ver.Text = 'v' + $EsVersao; $ver.AutoSize = $true; $ver.ForeColor = [Drawing.Color]::Gray
$ver.Font = New-Object Drawing.Font 'Segoe UI', 10, ([Drawing.FontStyle]::Bold); $ver.ForeColor = [Drawing.Color]::FromArgb(90, 90, 90)
$ver.Location = New-Object Drawing.Point ($form.ClientSize.Width - 14 - [Windows.Forms.TextRenderer]::MeasureText($ver.Text, $ver.Font).Width), (798 + [int]($dy / 2)); $ver.BackColor = [Drawing.Color]::Transparent

$form.ClientSize = New-Object Drawing.Size 380, (826 + [int]($dy / 2))
# botao ACERCA DE, na barra de cima: versao, numero de serie e validade da licenca
$btnAcerca = New-Object Windows.Forms.Label; $btnAcerca.AutoSize = $false; $btnAcerca.Size = New-Object Drawing.Size 24, 24
$btnAcerca.Location = New-Object Drawing.Point ($form.ClientSize.Width - 76 - 30), 6; $btnAcerca.BackColor = [Drawing.Color]::Transparent; $btnAcerca.Cursor = [Windows.Forms.Cursors]::Hand
$btnAcerca.Add_Paint({
  param($sd, $e)
  $g = $e.Graphics; $g.SmoothingMode = 'AntiAlias'; $g.TextRenderingHint = 'AntiAliasGridFit'
  $g.FillEllipse([Drawing.Brushes]::Black, 1, 1, 21, 21)
  $fi = New-Object Drawing.Font 'Georgia', 11, ([Drawing.FontStyle]::Bold)
  $br = New-Object Drawing.SolidBrush ([ES]::Amarelo); $sf = New-Object Drawing.StringFormat; $sf.Alignment = 'Center'; $sf.LineAlignment = 'Center'
  $g.DrawString('i', $fi, $br, (New-Object Drawing.RectangleF 1, 1, 21, 21), $sf); $br.Dispose(); $fi.Dispose()
})
$btnAcerca.Add_Click({ Mostrar-Acerca })
$tip.SetToolTip($btnAcerca, 'Informações')
$form.Controls.AddRange(@($cpy, $drop, $lbl, $txtDestino, $btnPasta, $lblM, $chkPreview, $chkYce, $chkTexto, $chkCorel, $btnIniciar, $script:barra, $txtLog, $btnDef, $btnAbrir, $logo, $ver, $btnAcerca))

function Escolher-Motor([string]$m) {
  if (-not $script:MotorBtns.Contains($m)) { $m = 'auto' }
  $script:Motor = $m
  foreach ($k in @($script:MotorBtns.Keys)) { $script:MotorBtns[$k].SetDestaque($k -eq $m) }
}
function Escolher-Formato([string]$f) {
  if (-not $script:FmtBtns.Contains($f)) { $f = 'tif' }
  $script:Formato = $f
  foreach ($k in @($script:FmtBtns.Keys)) { $script:FmtBtns[$k].SetDestaque($k -eq $f) }
}
function Bloquear-Opcoes([bool]$sim) {
  foreach ($b in $script:MotorBtns.Values) { $b.Enabled = -not $sim }
  foreach ($b in $script:FmtBtns.Values) { $b.Enabled = -not $sim }
  $btnCmp.Enabled = -not $sim; $btnAut.Enabled = -not $sim; $chkPreview.Enabled = -not $sim; $chkYce.Enabled = (-not $sim) -and $chkPreview.Checked; $chkTexto.Enabled = -not $sim; $chkCorel.Enabled = (-not $sim) -and (Tem-Cdr)
}
Escolher-Motor $script:Cfg.motor
Escolher-Formato $script:Cfg.formato
Modo-Cmp $chkPreview.Checked
Ver-Corel

$drop.Add_DragEnter({ param($s, $e)
  if (-not $script:Ocupado -and $e.Data.GetDataPresent([Windows.Forms.DataFormats]::FileDrop)) { $e.Effect = 'Copy'; $drop.SetQuente($true) } else { $e.Effect = 'None' } })
$drop.Add_DragLeave({ $drop.SetQuente($false) })
$drop.Add_DragDrop({ param($s, $e)
  $drop.SetQuente($false)
  $l = [string[]]$e.Data.GetData([Windows.Forms.DataFormats]::FileDrop)
  $antes = $script:Fila.Count; Juntar-Ficheiros $l
  if ($script:Fila.Count -eq $antes) { Log 'So aceito ficheiros .cdr, .ai, .pdf, .jpg, .png, .tif ou .bmp.' } })
$drop.Add_Click({
  if ($script:Ocupado) { return }
  $d = New-Object Windows.Forms.OpenFileDialog; $d.Filter = 'CorelDRAW, Illustrator, PDF e imagens|*.cdr;*.ai;*.pdf;*.jpg;*.jpeg;*.png;*.tif;*.tiff;*.bmp|CorelDRAW (*.cdr)|*.cdr|Illustrator (*.ai)|*.ai|PDF (*.pdf)|*.pdf|Imagens|*.jpg;*.jpeg;*.png;*.tif;*.tiff;*.bmp'; $d.Multiselect = $true
  if ($d.ShowDialog($form) -eq 'OK') { Juntar-Ficheiros $d.FileNames } })
$btnPasta.Add_Click({
  $d = New-Object Windows.Forms.FolderBrowserDialog; $d.Description = 'Pasta onde gravar os TIFF'
  if ($txtDestino.Text -and (Test-Path -LiteralPath $txtDestino.Text)) { $d.SelectedPath = $txtDestino.Text }
  if ($d.ShowDialog($form) -eq 'OK') { $txtDestino.Text = $d.SelectedPath } })
$btnIniciar.Add_Click({ if ($script:Ocupado) { $script:Parar = $true; Log 'A parar...' } else { Iniciar } })
$btnDef.Add_Click({ if (-not $script:Ocupado) { Definicoes } })
$btnAbrir.Add_Click({ $p = $txtDestino.Text.Trim().Trim('"'); if ($p -and (Test-Path -LiteralPath $p)) { Start-Process explorer.exe "`"$p`"" } })
$form.Add_FormClosing({ param($s, $e)
  if ($script:Ocupado) { $script:Parar = $true } })

# icone do EasyScan (preto com letras amarelas, para distinguir do EasyPrint) e atalho no Ambiente de trabalho
$IcoFile = Join-Path $Aqui 'EasyScan.ico'
try {
  $marca = Join-Path $Aqui 'EasyScan.icover'
  if (-not (Test-Path -LiteralPath $IcoFile) -or -not (Test-Path -LiteralPath $marca) -or (Get-Content -LiteralPath $marca -ErrorAction SilentlyContinue) -ne 'v7') {
    try { if (Test-Path -LiteralPath $IcoFile) { (Get-Item -LiteralPath $IcoFile -Force).Attributes = 'Normal'; Remove-Item -LiteralPath $IcoFile -Force } } catch { }
    [EasyLogo]::GravarIcone($IcoFile, 'Scan'); Set-Content -LiteralPath $marca -Value 'v7'
    (Get-Item -LiteralPath $marca -Force).Attributes = 'Hidden, Archive'
  }
  $form.Icon = New-Object Drawing.Icon $IcoFile
  # forcar o Windows a largar a cache de icones antiga (o .exe tem o icone novo, mas o Explorer agarra o velho)
  try {
    Add-Type -Name Sh2 -Namespace EasyScanNative3 -MemberDefinition '[DllImport("shell32.dll")] public static extern void SHChangeNotify(int e, uint f, IntPtr a, IntPtr b);' -ErrorAction SilentlyContinue
    $marcaIco = Join-Path $env:APPDATA 'EasyScan\iconcache.v6'
    if (-not (Test-Path -LiteralPath $marcaIco)) {
      Start-Process -FilePath (Join-Path $env:WINDIR 'System32\ie4uinit.exe') -ArgumentList '-show' -WindowStyle Hidden -ErrorAction SilentlyContinue
      New-Item -ItemType Directory -Force (Join-Path $env:APPDATA 'EasyScan') | Out-Null
      Set-Content -LiteralPath $marcaIco -Value 'done'
    }
    [EasyScanNative3.Sh2]::SHChangeNotify(0x08000000, 0x0000, [IntPtr]::Zero, [IntPtr]::Zero)
  } catch { }
  # icone permanente na propria pasta do EasyScan (ve-se no Explorador e no Ambiente de trabalho)
  $ini = Join-Path $Aqui 'desktop.ini'
  if (-not (Test-Path -LiteralPath $ini)) {
    Set-Content -LiteralPath $ini -Encoding Unicode -Value "[.ShellClassInfo]`r`nIconResource=EasyScan.ico,0`r`nInfoTip=EasyScan - melhorar imagens do CorelDRAW, Illustrator e PDF`r`n"
    (Get-Item -LiteralPath $ini -Force).Attributes = 'Hidden, System, Archive'
    $di = Get-Item -LiteralPath $Aqui -Force; $di.Attributes = $di.Attributes -bor [IO.FileAttributes]::ReadOnly
    (Get-Item -LiteralPath $IcoFile -Force).Attributes = 'Hidden, Archive'
    try { Add-Type -Name Sh -Namespace EasyScanNative2 -MemberDefinition '[DllImport("shell32.dll")] public static extern void SHChangeNotify(int e, uint f, IntPtr a, IntPtr b);'
          [EasyScanNative2.Sh]::SHChangeNotify(0x08000000, 0, [IntPtr]::Zero, [IntPtr]::Zero) } catch { }
  }
  $alvo = Join-Path $env:WINDIR 'System32\wscript.exe'          # arranca pelo wscript (reconhecido): sem aviso SmartScreen
  $args = '"' + (Join-Path $Aqui 'EasyScan.vbs') + '"'
  $sh = New-Object -ComObject WScript.Shell
  # esconde o EasyScan.exe (ja nao e preciso; arranca-se pelo wscript) para ninguem lhe clicar
  try { $ex = Join-Path $Aqui 'EasyScan.exe'; if (Test-Path -LiteralPath $ex) { (Get-Item -LiteralPath $ex -Force).Attributes = 'Hidden, Archive' } } catch { }
  # cria o atalho com o logotipo no Ambiente de trabalho E dentro da pasta (clica-se este, nao o .bat)
  foreach ($dir in @(([Environment]::GetFolderPath('Desktop')), ([Environment]::GetFolderPath('Programs')), $Aqui)) {
    $lnk = Join-Path $dir 'EasyScan.lnk'
    $atalho = $sh.CreateShortcut($lnk)
    if (-not (Test-Path -LiteralPath $lnk) -or $atalho.TargetPath -ne $alvo -or $atalho.Arguments -ne $args) {
      $atalho.TargetPath = $alvo; $atalho.Arguments = $args; $atalho.WorkingDirectory = $Aqui
      $atalho.IconLocation = "$IcoFile,0"; $atalho.Description = 'EasyScan - melhorar imagens do CorelDRAW, Illustrator e PDF'
      $atalho.Save()
    }
  }
} catch { Log "Aviso (icone/atalho): $($_.Exception.Message)" }

if ($Ficheiros) { Juntar-Ficheiros $Ficheiros }
$form.Add_Shown({ try { Uso-Arranque } catch { }; try { Testar-IA } catch { } })
if ($script:ModoCorel) {
  try { $chkCorel.Checked = $true; $chkCorel.Enabled = $false } catch { }
  Log 'Aberto a partir do CorelDRAW / Illustrator: as imagens melhoradas vao direto para a pagina 2 (sem pasta no Ambiente de Trabalho).'
}
Log 'Arraste um .cdr, .ai, .pdf ou imagens (JPG, PNG, TIF), confirme a pasta e carregue em MELHORAR.'
try { [void]$form.ShowDialog() }
catch {
  $m = $_.Exception.ToString(); try { Add-Content -LiteralPath $LogFile -Value $m } catch { }
  try { [void][EasyBox]::Show($m, 'EasyScan - erro') } catch { [void][Windows.Forms.MessageBox]::Show($m, 'EasyScan - erro') }
}
