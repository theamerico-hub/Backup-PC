<#
===============================================================================
 Backup-Automatico.ps1  -  BackupPC  -  feito por Danilo Americo
-------------------------------------------------------------------------------
 Ferramenta de backup e restauracao para Windows, com interface grafica no
 mesmo padrao visual do DiagPC (tema escuro, cartoes arredondados, botoes
 com estilo Primario/Perigo/Normal).

   - Backup de pastas do usuario, perfil completo dos navegadores
     (favoritos, extensoes, historico e SENHAS cifradas) e .PST do Outlook
   - Restauracao de volta ao local de origem (via manifest.json)
   - Barra de progresso, verificacao de tamanho e aviso de arquivos do OneDrive
   - NAO descriptografa nada: so copia/restaura arquivos. Senhas voltam a
     funcionar apenas no MESMO usuario do Windows / mesma maquina (DPAPI).

 Execucao:
   powershell -ExecutionPolicy Bypass -File .\Backup-Automatico.ps1
   irm "https://raw.githubusercontent.com/theamerico-hub/Backup-PC/main/Backup-Automatico.ps1" | iex
===============================================================================
#>

#Requires -Version 5.1
$ErrorActionPreference = 'Continue'
$VersaoBackup = '2.0'

# ---------------------------------------------------------------------------
# Estado / constantes
# ---------------------------------------------------------------------------
$script:OneDriveSkipped = New-Object System.Collections.Generic.List[string]
$script:ErrosCopia      = New-Object System.Collections.Generic.List[string]

$FA_OFFLINE  = 0x00001000
$FA_RECALL_O = 0x00040000
$FA_RECALL_D = 0x00400000

$ExclusaoNavegador = @(
    'Cache','Code Cache','GPUCache','ShaderCache','GrShaderCache',
    'Service Worker','Crashpad','Dictionaries','component_crx_cache',
    'optimization_guide_model_store','Crash Reports','GraphiteDawnCache'
)

# ---------------------------------------------------------------------------
# Backend (sem GUI)
# ---------------------------------------------------------------------------
function Format-Tamanho([long]$bytes) {
    if ($bytes -ge 1GB) { return ("{0:N2} GB" -f ($bytes/1GB)) }
    if ($bytes -ge 1MB) { return ("{0:N2} MB" -f ($bytes/1MB)) }
    if ($bytes -ge 1KB) { return ("{0:N2} KB" -f ($bytes/1KB)) }
    return "$bytes B"
}
function Test-SomenteNuvem($item) {
    $a = [int]$item.Attributes
    return ( ($a -band $FA_OFFLINE) -or ($a -band $FA_RECALL_O) -or ($a -band $FA_RECALL_D) )
}
function Test-ExcluidoNavegador($fullPath, $raiz) {
    $rel = $fullPath.Substring($raiz.Length).TrimStart('\','/')
    foreach ($ex in $ExclusaoNavegador) {
        if ($rel -like "$ex\*" -or $rel -match [regex]::Escape("\$ex\")) { return $true }
    }
    return $false
}

function Get-Jobs {
    $jobs = New-Object System.Collections.Generic.List[object]
    $local = $env:LOCALAPPDATA; $roaming = $env:APPDATA

    $pastas = @(
        @{ Sub="PastasUsuario\Desktop";    Origem=[Environment]::GetFolderPath('Desktop') }
        @{ Sub="PastasUsuario\Documentos"; Origem=[Environment]::GetFolderPath('MyDocuments') }
        @{ Sub="PastasUsuario\Downloads";  Origem=(Join-Path $env:USERPROFILE 'Downloads') }
        @{ Sub="PastasUsuario\Imagens";    Origem=[Environment]::GetFolderPath('MyPictures') }
        @{ Sub="PastasUsuario\Videos";     Origem=[Environment]::GetFolderPath('MyVideos') }
        @{ Sub="PastasUsuario\Musicas";    Origem=[Environment]::GetFolderPath('MyMusic') }
        @{ Sub="PastasUsuario\Favoritos";  Origem=[Environment]::GetFolderPath('Favorites') }
    )
    foreach ($p in $pastas) {
        if ($p.Origem -and (Test-Path $p.Origem)) {
            $jobs.Add([pscustomobject]@{ Sub=$p.Sub; Origem=$p.Origem; Filtro='*'; ExcluirCache=$false; Cat='Usuario' })
        }
    }

    $perfis = @(
        @{ Sub="Navegadores\Chrome";  Origem=(Join-Path $local 'Google\Chrome\User Data') }
        @{ Sub="Navegadores\Edge";    Origem=(Join-Path $local 'Microsoft\Edge\User Data') }
        @{ Sub="Navegadores\Brave";   Origem=(Join-Path $local 'BraveSoftware\Brave-Browser\User Data') }
        @{ Sub="Navegadores\Firefox"; Origem=(Join-Path $roaming 'Mozilla\Firefox\Profiles') }
    )
    foreach ($b in $perfis) {
        if (Test-Path $b.Origem) {
            $jobs.Add([pscustomobject]@{ Sub=$b.Sub; Origem=$b.Origem; Filtro='*'; ExcluirCache=$true; Cat='Navegadores' })
        }
    }

    $regPaths = @(
        "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE"
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE"
    )
    $temOutlook = $false
    foreach ($rp in $regPaths) { if (Test-Path $rp) { $temOutlook = $true } }
    if ($temOutlook) {
        foreach ($lp in @((Join-Path $local 'Microsoft\Outlook'),
                          (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Outlook Files'))) {
            if (Test-Path $lp) {
                $jobs.Add([pscustomobject]@{ Sub="Outlook"; Origem=$lp; Filtro='*.pst'; ExcluirCache=$false; Cat='Outlook' })
            }
        }
    }
    return $jobs
}

function Get-DestinoRestauracao($sub) {
    $local = $env:LOCALAPPDATA; $roaming = $env:APPDATA
    switch -Regex ($sub) {
        '^PastasUsuario\\Desktop'    { return [Environment]::GetFolderPath('Desktop') }
        '^PastasUsuario\\Documentos' { return [Environment]::GetFolderPath('MyDocuments') }
        '^PastasUsuario\\Downloads'  { return (Join-Path $env:USERPROFILE 'Downloads') }
        '^PastasUsuario\\Imagens'    { return [Environment]::GetFolderPath('MyPictures') }
        '^PastasUsuario\\Videos'     { return [Environment]::GetFolderPath('MyVideos') }
        '^PastasUsuario\\Musicas'    { return [Environment]::GetFolderPath('MyMusic') }
        '^PastasUsuario\\Favoritos'  { return [Environment]::GetFolderPath('Favorites') }
        '^Navegadores\\Chrome'       { return (Join-Path $local 'Google\Chrome\User Data') }
        '^Navegadores\\Edge'         { return (Join-Path $local 'Microsoft\Edge\User Data') }
        '^Navegadores\\Brave'        { return (Join-Path $local 'BraveSoftware\Brave-Browser\User Data') }
        '^Navegadores\\Firefox'      { return (Join-Path $roaming 'Mozilla\Firefox\Profiles') }
        '^Outlook'                   { return (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Outlook Files') }
        default                      { return $null }
    }
}

# ---------------------------------------------------------------------------
# Design system compartilhado (identico ao DiagPC) + Logo/BarraProgresso
# ---------------------------------------------------------------------------
$CodigoGui = @'
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Windows.Forms;

public static class DT {
    public static Color Fundo = Color.FromArgb(15, 17, 22);
    public static Color Lateral = Color.FromArgb(22, 25, 32);
    public static Color Cartao = Color.FromArgb(24, 28, 36);
    public static Color Trilho = Color.FromArgb(39, 44, 55);
    public static Color Texto = Color.FromArgb(228, 232, 239);
    public static Color Suave = Color.FromArgb(139, 147, 163);
    public static Color Apagado = Color.FromArgb(95, 104, 121);
    public static Color Destaque = Color.FromArgb(79, 124, 255);
    public static Color Vermelho = Color.FromArgb(255, 107, 107);
    public static Color Amarelo = Color.FromArgb(245, 177, 76);
    public static Color Verde = Color.FromArgb(62, 207, 142);
    public static Color Lima = Color.FromArgb(163, 230, 53);
    public static string FonteUI = "Segoe UI";
    public static string FonteMono = "Consolas";

    public static GraphicsPath Arredondado(RectangleF r, float raio) {
        GraphicsPath p = new GraphicsPath();
        float d = Math.Min(raio * 2, Math.Min(r.Width, r.Height));
        if (d <= 1) { p.AddRectangle(r); return p; }
        p.AddArc(r.X, r.Y, d, d, 180, 90);
        p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
        p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
        p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
        p.CloseFigure();
        return p;
    }
    public static void Qualidade(Graphics g) {
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
    }
    public static Color CorTemp(double v, double aten, double crit) {
        if (double.IsNaN(v)) return Apagado;
        if (v >= crit) return Vermelho;
        if (v >= aten) return Amarelo;
        return Verde;
    }
    public static Color Fundir(Color a, Color b, float t) {
        return Color.FromArgb((int)(a.R + (b.R - a.R) * t), (int)(a.G + (b.G - a.G) * t), (int)(a.B + (b.B - a.B) * t));
    }
}

public class DControl : Control {
    public DControl() {
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.SupportsTransparentBackColor, true);
        BackColor = DT.Fundo; ForeColor = DT.Texto;
    }
}

// Painel com cantos arredondados e título opcional
public class Cartao : Panel {
    public int Raio = 13;
    public Color Preenchimento = DT.Cartao;
    public string Titulo = "";
    public Cartao() {
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        BackColor = DT.Fundo;
        Padding = new Padding(14, 12, 14, 12);
    }
    protected override void OnPaint(PaintEventArgs e) {
        DT.Qualidade(e.Graphics);
        using (GraphicsPath p = DT.Arredondado(new RectangleF(0, 0, Width - 1, Height - 1), Raio))
        using (SolidBrush b = new SolidBrush(Preenchimento)) e.Graphics.FillPath(b, p);
        if (!string.IsNullOrEmpty(Titulo)) {
            using (Font f = new Font(DT.FonteUI, 9.5f, FontStyle.Bold))
            using (SolidBrush b = new SolidBrush(DT.Suave)) e.Graphics.DrawString(Titulo, f, b, 14, 11);
        }
    }
}

// Medidor redondo (CPU, GPU, memória, fonte)

public class Botao : DControl {
    public string Estilo = "Normal";
    bool _sobre;
    public Botao() { Cursor = Cursors.Hand; Font = new Font(DT.FonteUI, 10f, FontStyle.Bold); Height = 38; }
    protected override void OnMouseEnter(EventArgs e) { _sobre = true; Invalidate(); base.OnMouseEnter(e); }
    protected override void OnMouseLeave(EventArgs e) { _sobre = false; Invalidate(); base.OnMouseLeave(e); }
    protected override void OnEnabledChanged(EventArgs e) { Invalidate(); base.OnEnabledChanged(e); }
    protected override void OnPaint(PaintEventArgs e) {
        Graphics g = e.Graphics; DT.Qualidade(g);
        Color fundo, texto, borda = Color.Empty;
        if (Estilo == "Primario") { fundo = DT.Destaque; texto = Color.White; }
        else if (Estilo == "Perigo") { fundo = Color.FromArgb(58, 26, 30); texto = Color.FromArgb(255, 138, 138); }
        else { fundo = Color.FromArgb(26, 30, 38); texto = DT.Texto; borda = Color.FromArgb(49, 56, 70); }
        if (!Enabled) { fundo = Color.FromArgb(30, 33, 40); texto = DT.Apagado; borda = Color.FromArgb(40, 45, 55); }
        else if (_sobre) fundo = DT.Fundir(fundo, Color.White, 0.08f);
        using (GraphicsPath p = DT.Arredondado(new RectangleF(0.5f, 0.5f, Width - 2, Height - 2), 9)) {
            using (SolidBrush b = new SolidBrush(fundo)) g.FillPath(b, p);
            if (borda != Color.Empty) using (Pen pn = new Pen(borda)) g.DrawPath(pn, p);
        }
        using (SolidBrush b = new SolidBrush(texto))
        using (StringFormat sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
            g.DrawString(Text, Font, b, new RectangleF(0, 0, Width, Height), sf);
    }
}

// Item de menu lateral
public class ItemMenu : DControl {
    public string Icone = "";
    public bool Selecionado;
    bool _sobre;
    public ItemMenu() { Cursor = Cursors.Hand; Height = 38; BackColor = DT.Lateral; Font = new Font(DT.FonteUI, 10f); }
    protected override void OnMouseEnter(EventArgs e) { _sobre = true; Invalidate(); base.OnMouseEnter(e); }
    protected override void OnMouseLeave(EventArgs e) { _sobre = false; Invalidate(); base.OnMouseLeave(e); }
    protected override void OnPaint(PaintEventArgs e) {
        Graphics g = e.Graphics; DT.Qualidade(g);
        if (Selecionado || _sobre) {
            using (GraphicsPath p = DT.Arredondado(new RectangleF(0, 0, Width - 1, Height - 1), 8))
            using (SolidBrush b = new SolidBrush(Selecionado ? Color.FromArgb(35, 40, 52) : Color.FromArgb(28, 32, 41))) g.FillPath(b, p);
        }
        Color c = Selecionado ? Color.White : Color.FromArgb(163, 171, 186);
        using (Font fi = new Font("Segoe MDL2 Assets", 11f))
        using (SolidBrush b = new SolidBrush(Selecionado ? DT.Destaque : c)) g.DrawString(Icone, fi, b, 10, (Height - 16) / 2f);
        using (Font ft = new Font(DT.FonteUI, 10f, Selecionado ? FontStyle.Bold : FontStyle.Regular))
        using (SolidBrush b = new SolidBrush(c))
        using (StringFormat sf = new StringFormat { LineAlignment = StringAlignment.Center, FormatFlags = StringFormatFlags.NoWrap, Trimming = StringTrimming.EllipsisCharacter })
            g.DrawString(Text, ft, b, new RectangleF(36, 0, Width - 40, Height), sf);
    }
}

// Etiqueta de status (EM ANDAMENTO, CONCLUÍDO...)
public class Selo : DControl {
    public Color CorFundo = Color.FromArgb(42, 29, 14);
    public Color CorTexto = Color.FromArgb(251, 146, 60);
    public Selo() { Font = new Font(DT.FonteUI, 8.5f, FontStyle.Bold); Height = 22; }
    public void Definir(string t, Color fundo, Color texto) {
        Text = t; CorFundo = fundo; CorTexto = texto;
        using (Graphics g = CreateGraphics()) Width = (int)g.MeasureString(t, Font).Width + 18;
        Invalidate();
    }
    protected override void OnPaint(PaintEventArgs e) {
        Graphics g = e.Graphics; DT.Qualidade(g);
        if (string.IsNullOrEmpty(Text)) return;
        using (GraphicsPath p = DT.Arredondado(new RectangleF(0, 0, Width - 1, Height - 1), 5))
        using (SolidBrush b = new SolidBrush(CorFundo)) g.FillPath(b, p);
        using (SolidBrush b = new SolidBrush(CorTexto))
        using (StringFormat sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
            g.DrawString(Text, Font, b, new RectangleF(0, 0, Width, Height), sf);
    }
}

// Cartão de opção selecionável (modos de teste)
public class Opcao : DControl {
    public string Descricao = "";
    public bool Selecionado;
    public string Grupo = "";
    bool _sobre;
    public event EventHandler Escolhido;
    public Opcao() { Cursor = Cursors.Hand; Height = 46; BackColor = DT.Cartao; }
    protected override void OnMouseEnter(EventArgs e) { _sobre = true; Invalidate(); base.OnMouseEnter(e); }
    protected override void OnMouseLeave(EventArgs e) { _sobre = false; Invalidate(); base.OnMouseLeave(e); }
    protected override void OnEnabledChanged(EventArgs e) { Invalidate(); base.OnEnabledChanged(e); }
    protected override void OnClick(EventArgs e) {
        if (!Enabled) return;
        if (Parent != null) foreach (Control c in Parent.Controls) { Opcao o = c as Opcao; if (o != null && o != this && o.Grupo == Grupo && o.Selecionado) { o.Selecionado = false; o.Invalidate(); } }
        Selecionado = true; Invalidate();
        if (Escolhido != null) Escolhido(this, EventArgs.Empty);
        base.OnClick(e);
    }
    protected override void OnPaint(PaintEventArgs e) {
        Graphics g = e.Graphics; DT.Qualidade(g);
        Color fundo = Selecionado ? Color.FromArgb(30, 38, 62) : (_sobre ? Color.FromArgb(31, 35, 45) : Color.FromArgb(28, 32, 41));
        using (GraphicsPath p = DT.Arredondado(new RectangleF(0.5f, 0.5f, Width - 2, Height - 2), 9)) {
            using (SolidBrush b = new SolidBrush(fundo)) g.FillPath(b, p);
            using (Pen pn = new Pen(Selecionado ? DT.Destaque : Color.FromArgb(44, 50, 62), Selecionado ? 1.6f : 1f)) g.DrawPath(pn, p);
        }
        float cx = 14, cy = Height / 2f;
        using (Pen pn = new Pen(Selecionado ? DT.Destaque : DT.Apagado, 1.6f)) g.DrawEllipse(pn, cx, cy - 7, 14, 14);
        if (Selecionado) using (SolidBrush b = new SolidBrush(DT.Destaque)) g.FillEllipse(b, cx + 3.5f, cy - 3.5f, 7, 7);
        Color ct = Enabled ? DT.Texto : DT.Apagado;
        bool temDesc = !string.IsNullOrEmpty(Descricao) && Height >= 40;
        using (Font ft = new Font(DT.FonteUI, 10f, FontStyle.Bold))
        using (Font fd = new Font(DT.FonteUI, 8.75f))
        using (SolidBrush bt = new SolidBrush(ct))
        using (SolidBrush bd = new SolidBrush(DT.Suave))
        using (StringFormat sf = new StringFormat { FormatFlags = StringFormatFlags.NoWrap, Trimming = StringTrimming.EllipsisCharacter }) {
            if (temDesc) {
                g.DrawString(Text, ft, bt, new RectangleF(38, cy - 19, Width - 46, 20), sf);
                g.DrawString(Descricao, fd, bd, new RectangleF(38, cy + 1, Width - 46, 18), sf);
            } else {
                sf.LineAlignment = StringAlignment.Center;
                g.DrawString(Text, ft, bt, new RectangleF(38, 0, Width - 46, Height), sf);
            }
        }
    }
}

// Caixa de seleção escura
public class Marca : DControl {
    bool _v;
    public string Descricao = "";
    public event EventHandler Mudou;
    public bool Marcado { get { return _v; } set { if (_v != value) { _v = value; Invalidate(); if (Mudou != null) Mudou(this, EventArgs.Empty); } } }
    public Marca() { Cursor = Cursors.Hand; Height = 26; BackColor = DT.Cartao; }
    protected override void OnEnabledChanged(EventArgs e) { Invalidate(); base.OnEnabledChanged(e); }
    protected override void OnClick(EventArgs e) { if (Enabled) Marcado = !Marcado; base.OnClick(e); }
    protected override void OnPaint(PaintEventArgs e) {
        Graphics g = e.Graphics; DT.Qualidade(g);
        RectangleF cx = new RectangleF(2, (Height - 16) / 2f, 16, 16);
        using (GraphicsPath p = DT.Arredondado(cx, 4)) {
            if (_v) using (SolidBrush b = new SolidBrush(Enabled ? DT.Destaque : DT.Apagado)) g.FillPath(b, p);
            else using (Pen pn = new Pen(Enabled ? DT.Suave : DT.Trilho, 1.4f)) g.DrawPath(pn, p);
        }
        if (_v) using (Pen pn = new Pen(Color.White, 2f)) { pn.StartCap = LineCap.Round; pn.EndCap = LineCap.Round; g.DrawLines(pn, new PointF[] { new PointF(cx.X + 4, cx.Y + 8.5f), new PointF(cx.X + 7, cx.Y + 11.5f), new PointF(cx.X + 12.5f, cx.Y + 5) }); }
        using (Font ft = new Font(DT.FonteUI, 9.75f))
        using (Font fd = new Font(DT.FonteUI, 8.5f))
        using (SolidBrush bt = new SolidBrush(Enabled ? DT.Texto : DT.Apagado))
        using (SolidBrush bd = new SolidBrush(DT.Apagado))
        using (StringFormat sf = new StringFormat { LineAlignment = StringAlignment.Center, FormatFlags = StringFormatFlags.NoWrap, Trimming = StringTrimming.EllipsisCharacter }) {
            SizeF sz = g.MeasureString(Text, ft);
            g.DrawString(Text, ft, bt, new RectangleF(26, 0, Width - 28, Height), sf);
            if (!string.IsNullOrEmpty(Descricao)) g.DrawString(Descricao, fd, bd, new RectangleF(30 + sz.Width, 1, Math.Max(0, Width - 34 - sz.Width), Height), sf);
        }
    }
}

// Logotipo da barra lateral

// Barra de progresso horizontal (padrao BackupPC/DiagPC)
public class BarraProgresso : DControl {
    double _v;
    public string Rotulo = "";
    public double Valor { get { return _v; } set { _v = Math.Max(0, Math.Min(1, value)); Invalidate(); } }
    public BarraProgresso() { Height = 26; BackColor = DT.Fundo; }
    protected override void OnPaint(PaintEventArgs e) {
        Graphics g = e.Graphics; DT.Qualidade(g);
        RectangleF tr = new RectangleF(0, (Height - 12) / 2f, Width, 12);
        using (GraphicsPath p = DT.Arredondado(tr, 6)) using (SolidBrush b = new SolidBrush(DT.Trilho)) g.FillPath(b, p);
        if (_v > 0) {
            float w = (float)Math.Max(12, Width * _v);
            RectangleF fr = new RectangleF(0, (Height - 12) / 2f, w, 12);
            using (GraphicsPath p = DT.Arredondado(fr, 6)) using (SolidBrush b = new SolidBrush(DT.Destaque)) g.FillPath(b, p);
        }
        string txt = string.IsNullOrEmpty(Rotulo) ? ((int)Math.Round(_v * 100)) + "%" : Rotulo;
        using (Font f = new Font(DT.FonteUI, 8.5f, FontStyle.Bold))
        using (SolidBrush b = new SolidBrush(DT.Texto))
        using (StringFormat sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
            g.DrawString(txt, f, b, new RectangleF(0, 0, Width, Height), sf);
    }
}

// Logotipo da barra lateral (BackupPC)
public class Logo : DControl {
    public Logo() { BackColor = DT.Lateral; Height = 64; }
    protected override void OnPaint(PaintEventArgs e) {
        Graphics g = e.Graphics; DT.Qualidade(g);
        RectangleF q = new RectangleF(6, 12, 34, 34);
        using (GraphicsPath p = DT.Arredondado(q, 9)) using (SolidBrush b = new SolidBrush(DT.Destaque)) g.FillPath(b, p);
        // icone: disco + seta de backup
        using (Pen pn = new Pen(Color.White, 2.3f)) {
            pn.LineJoin = LineJoin.Round; pn.StartCap = LineCap.Round; pn.EndCap = LineCap.Round;
            g.DrawArc(pn, 13, 18, 20, 20, 25, 290);
            g.DrawLines(pn, new PointF[] { new PointF(23, 16), new PointF(30, 18), new PointF(29, 25) });
        }
        using (Font f1 = new Font(DT.FonteUI, 12.5f, FontStyle.Bold))
        using (Font f2 = new Font(DT.FonteUI, 8f))
        using (SolidBrush bw = new SolidBrush(Color.White))
        using (SolidBrush ba = new SolidBrush(DT.Destaque))
        using (SolidBrush bs = new SolidBrush(DT.Suave)) {
            g.DrawString("BACKUP", f1, bw, 46, 10);
            SizeF s = g.MeasureString("BACKUP", f1);
            g.DrawString("PC", f1, ba, 46 + s.Width - 7, 10);
            g.DrawString("por Danilo Américo", f2, bs, 47, 32);
        }
    }
}
'@

# ---------------------------------------------------------------------------
# Carrega assemblies e o design system
# ---------------------------------------------------------------------------
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()
if (-not ('DT' -as [type])) {
    Add-Type -TypeDefinition $CodigoGui -ReferencedAssemblies System.Windows.Forms, System.Drawing -Language CSharp -ErrorAction Stop
}

# Cores dos selos de estado
$SeloCores = @{
    Pronto    = @([System.Drawing.Color]::FromArgb(24,40,74),  [System.Drawing.Color]::FromArgb(122,162,255))
    Andamento = @([System.Drawing.Color]::FromArgb(42,29,14),  [System.Drawing.Color]::FromArgb(251,146,60))
    Concluido = @([System.Drawing.Color]::FromArgb(23,58,43),  [System.Drawing.Color]::FromArgb(95,224,165))
    Erro      = @([System.Drawing.Color]::FromArgb(58,26,30),  [System.Drawing.Color]::FromArgb(255,138,138))
}
$G = @{}

function New-Lbl($texto,$x,$y,$w,$h,$tam,$estilo,$cor,$fonte='Segoe UI') {
    $l = New-Object Windows.Forms.Label
    $l.Text = $texto; $l.Location = New-Object Drawing.Point($x,$y); $l.Size = New-Object Drawing.Size($w,$h)
    $l.Font = New-Object Drawing.Font($fonte,$tam,[Drawing.FontStyle]::$estilo)
    $l.ForeColor = $cor; $l.BackColor = [System.Drawing.Color]::Transparent
    return $l
}

# ---------------------------------------------------------------------------
# Janela principal
# ---------------------------------------------------------------------------
$f = New-Object Windows.Forms.Form
$G.f = $f
$wa = [Windows.Forms.Screen]::PrimaryScreen.WorkingArea
$f.Text = "BackupPC v$VersaoBackup - feito por Danilo Americo"
$f.ClientSize = New-Object Drawing.Size([Math]::Min(960,$wa.Width-40), [Math]::Min(640,$wa.Height-50))
$f.MinimumSize = New-Object Drawing.Size(840,580)
$f.StartPosition = 'CenterScreen'
$f.BackColor = [DT]::Fundo; $f.ForeColor = [DT]::Texto
$f.Font = New-Object Drawing.Font('Segoe UI',9.5)

$raiz = New-Object Windows.Forms.TableLayoutPanel
$raiz.Dock = 'Fill'; $raiz.ColumnCount = 2; $raiz.RowCount = 1; $raiz.BackColor = [DT]::Fundo; $raiz.Margin = 0; $raiz.Padding = 0
[void]$raiz.ColumnStyles.Add((New-Object Windows.Forms.ColumnStyle('Absolute',204)))
[void]$raiz.ColumnStyles.Add((New-Object Windows.Forms.ColumnStyle('Percent',100)))
[void]$raiz.RowStyles.Add((New-Object Windows.Forms.RowStyle('Percent',100)))
$f.Controls.Add($raiz)

# ---- barra lateral ----
$lat = New-Object Windows.Forms.TableLayoutPanel
$lat.Dock = 'Fill'; $lat.BackColor = [DT]::Lateral; $lat.Margin = 0; $lat.Padding = New-Object Windows.Forms.Padding(12,10,12,12)
$lat.ColumnCount = 1; $lat.RowCount = 3
[void]$lat.RowStyles.Add((New-Object Windows.Forms.RowStyle('Absolute',74)))
[void]$lat.RowStyles.Add((New-Object Windows.Forms.RowStyle('Percent',100)))
[void]$lat.RowStyles.Add((New-Object Windows.Forms.RowStyle('Absolute',78)))

$logo = New-Object Logo; $logo.Dock = 'Fill'
$lat.Controls.Add($logo,0,0)

$nav = New-Object Windows.Forms.FlowLayoutPanel
$nav.Dock = 'Fill'; $nav.FlowDirection = 'TopDown'; $nav.WrapContents = $false; $nav.BackColor = [DT]::Lateral; $nav.Margin = 0
$G.menu = @{}
$itens = @(@('backup','Fazer backup',[char]0xE74E), @('restaurar','Restaurar backup',[char]0xE777))
foreach ($it in $itens) {
    $b = New-Object ItemMenu; $b.Text = $it[1]; $b.Icone = "$($it[2])"; $b.Width = 178
    $b.Margin = New-Object Windows.Forms.Padding(0,0,0,3); $b.Tag = $it[0]
    $b.Selecionado = ($it[0] -eq 'backup')
    $b.Add_Click({ Mostrar-Pagina $this.Tag })
    $nav.Controls.Add($b); $G.menu[$it[0]] = $b
}
$lat.Controls.Add($nav,0,1)

$info = New-Object Cartao; $info.Dock = 'Fill'; $info.Preenchimento = [Drawing.Color]::FromArgb(29,33,41); $info.BackColor = [DT]::Lateral; $info.Margin = 0
$li = New-Lbl "$env:COMPUTERNAME" 12 12 160 20 9 'Bold' ([DT]::Suave); $info.Controls.Add($li)
$lv = New-Lbl "versao $VersaoBackup" 12 36 160 20 9 'Bold' ([DT]::Destaque); $info.Controls.Add($lv)
$lat.Controls.Add($info,0,2)
$raiz.Controls.Add($lat,0,0)

# ---- area principal ----
$main = New-Object Windows.Forms.Panel
$main.Dock = 'Fill'; $main.BackColor = [DT]::Fundo; $main.Padding = New-Object Windows.Forms.Padding(20,14,20,16)
$raiz.Controls.Add($main,1,0)

# conteudo (preenche) - adicionado primeiro para ficar no centro
$conteudo = New-Object Windows.Forms.Panel
$conteudo.Dock = 'Fill'; $conteudo.BackColor = [DT]::Fundo
$main.Controls.Add($conteudo)

# cabecalho (topo)
$cab = New-Object Windows.Forms.Panel; $cab.Dock = 'Top'; $cab.Height = 68; $cab.BackColor = [DT]::Fundo
$G.selo = New-Object Selo; $G.selo.Location = New-Object Drawing.Point(0,2); $G.selo.BackColor = [DT]::Fundo
$G.titulo = New-Lbl '' 0 24 600 30 15 'Regular' ([DT]::Texto) 'Segoe UI Semibold'
$G.sub    = New-Lbl '' 2 52 600 16 9 'Regular' ([DT]::Suave) 'Consolas'
$cab.Controls.Add($G.selo); $cab.Controls.Add($G.titulo); $cab.Controls.Add($G.sub)
$main.Controls.Add($cab)

# rodape (baixo): progresso + log
$rod = New-Object Windows.Forms.Panel; $rod.Dock = 'Bottom'; $rod.Height = 232; $rod.BackColor = [DT]::Fundo
$G.barra = New-Object BarraProgresso; $G.barra.Dock = 'Top'; $G.barra.Height = 26; $G.barra.Margin = 0
$G.status = New-Lbl 'Pronto.' 0 30 600 18 9 'Regular' ([DT]::Suave) 'Consolas'; $G.status.Dock = 'Top'; $G.status.Height = 22
$cardLog = New-Object Cartao; $cardLog.Dock = 'Fill'; $cardLog.Titulo = 'Registro'; $cardLog.Padding = New-Object Windows.Forms.Padding(12,30,12,12)
$G.log = New-Object Windows.Forms.TextBox
$G.log.Multiline = $true; $G.log.ScrollBars = 'Vertical'; $G.log.ReadOnly = $true; $G.log.Dock = 'Fill'
$G.log.BorderStyle = 'None'; $G.log.BackColor = [DT]::Cartao; $G.log.ForeColor = [DT]::Texto
$G.log.Font = New-Object Drawing.Font('Consolas',9)
$cardLog.Controls.Add($G.log)
$rod.Controls.Add($cardLog); $rod.Controls.Add($G.status); $rod.Controls.Add($G.barra)
$main.Controls.Add($rod)

# ---------------------------------------------------------------------------
# Pagina: BACKUP
# ---------------------------------------------------------------------------
function New-CampoTexto {
    $t = New-Object Windows.Forms.TextBox
    $t.BorderStyle = 'FixedSingle'; $t.BackColor = [System.Drawing.Color]::FromArgb(20,23,30)
    $t.ForeColor = [DT]::Texto; $t.Font = New-Object Drawing.Font('Segoe UI',10)
    return $t
}

function New-Pagina($linhas) {
    $p = New-Object Windows.Forms.TableLayoutPanel
    $p.Dock = 'Fill'; $p.BackColor = [DT]::Fundo; $p.ColumnCount = 1; $p.Margin = 0; $p.Padding = 0
    [void]$p.ColumnStyles.Add((New-Object Windows.Forms.ColumnStyle('Percent',100)))
    $p.RowCount = $linhas.Count
    foreach ($h in $linhas) {
        if ($h -eq 'fill') { [void]$p.RowStyles.Add((New-Object Windows.Forms.RowStyle('Percent',100))) }
        else { [void]$p.RowStyles.Add((New-Object Windows.Forms.RowStyle('Absolute',[int]$h))) }
    }
    return $p
}

$pgBackup = New-Pagina @(92,164,'fill',56); $pgBackup.Visible = $true

$cDest = New-Object Cartao; $cDest.Titulo = 'Pasta de destino (HD externo recomendado)'; $cDest.Dock = 'Fill'; $cDest.Margin = New-Object Windows.Forms.Padding(0,0,0,8)
$G.txtDest = New-CampoTexto; $G.txtDest.Location = New-Object Drawing.Point(14,44); $G.txtDest.Size = New-Object Drawing.Size(500,26); $G.txtDest.Anchor = 'Top,Left,Right'
$btnProc = New-Object Botao; $btnProc.Text = 'Procurar...'; $btnProc.Location = New-Object Drawing.Point(532,43); $btnProc.Size = New-Object Drawing.Size(116,30); $btnProc.Anchor = 'Top,Right'; $btnProc.BackColor = [DT]::Cartao
$cDest.Controls.Add($G.txtDest); $cDest.Controls.Add($btnProc)
$pgBackup.Controls.Add($cDest,0,0)

$cInc = New-Object Cartao; $cInc.Titulo = 'O que incluir no backup'; $cInc.Dock = 'Fill'; $cInc.Margin = New-Object Windows.Forms.Padding(0,0,0,8)
$G.chkUsuario = New-Object Marca; $G.chkUsuario.Text = 'Pastas do usuario'; $G.chkUsuario.Descricao = 'Desktop, Documentos, Downloads, Imagens, Videos, Musicas'; $G.chkUsuario.Marcado = $true
$G.chkUsuario.Location = New-Object Drawing.Point(14,42); $G.chkUsuario.Size = New-Object Drawing.Size(632,26); $G.chkUsuario.Anchor='Top,Left,Right'; $G.chkUsuario.BackColor=[DT]::Cartao
$G.chkNav = New-Object Marca; $G.chkNav.Text = 'Navegadores'; $G.chkNav.Descricao = 'favoritos, extensoes, historico e senhas (Chrome/Edge/Brave/Firefox)'; $G.chkNav.Marcado = $true
$G.chkNav.Location = New-Object Drawing.Point(14,80); $G.chkNav.Size = New-Object Drawing.Size(632,26); $G.chkNav.Anchor='Top,Left,Right'; $G.chkNav.BackColor=[DT]::Cartao
$G.chkOutlook = New-Object Marca; $G.chkOutlook.Text = 'Outlook'; $G.chkOutlook.Descricao = 'arquivos .PST, se instalado'; $G.chkOutlook.Marcado = $true
$G.chkOutlook.Location = New-Object Drawing.Point(14,118); $G.chkOutlook.Size = New-Object Drawing.Size(632,26); $G.chkOutlook.Anchor='Top,Left,Right'; $G.chkOutlook.BackColor=[DT]::Cartao
$cInc.Controls.Add($G.chkUsuario); $cInc.Controls.Add($G.chkNav); $cInc.Controls.Add($G.chkOutlook)
$pgBackup.Controls.Add($cInc,0,1)

$espB = New-Object Windows.Forms.Panel; $espB.Dock='Fill'; $espB.BackColor=[DT]::Fundo; $pgBackup.Controls.Add($espB,0,2)

$barB = New-Object Windows.Forms.Panel; $barB.Dock = 'Fill'; $barB.BackColor = [DT]::Fundo
$G.btnBackup = New-Object Botao; $G.btnBackup.Text = 'Fazer backup'; $G.btnBackup.Estilo = 'Primario'
$G.btnBackup.Location = New-Object Drawing.Point(0,8); $G.btnBackup.Size = New-Object Drawing.Size(200,42); $G.btnBackup.BackColor = [DT]::Fundo
$barB.Controls.Add($G.btnBackup); $pgBackup.Controls.Add($barB,0,3)
$conteudo.Controls.Add($pgBackup)

# ---------------------------------------------------------------------------
# Pagina: RESTAURAR
# ---------------------------------------------------------------------------
$pgRest = New-Pagina @(92,70,'fill',56); $pgRest.Visible = $false

$cOrig = New-Object Cartao; $cOrig.Titulo = 'Pasta do backup (a que contem o manifest.json)'; $cOrig.Dock = 'Fill'; $cOrig.Margin = New-Object Windows.Forms.Padding(0,0,0,8)
$G.txtOrig = New-CampoTexto; $G.txtOrig.Location = New-Object Drawing.Point(14,44); $G.txtOrig.Size = New-Object Drawing.Size(500,26); $G.txtOrig.Anchor = 'Top,Left,Right'
$btnProc2 = New-Object Botao; $btnProc2.Text = 'Procurar...'; $btnProc2.Location = New-Object Drawing.Point(532,43); $btnProc2.Size = New-Object Drawing.Size(116,30); $btnProc2.Anchor = 'Top,Right'; $btnProc2.BackColor = [DT]::Cartao
$cOrig.Controls.Add($G.txtOrig); $cOrig.Controls.Add($btnProc2)
$pgRest.Controls.Add($cOrig,0,0)

$cAviso = New-Object Windows.Forms.Panel; $cAviso.Dock = 'Fill'; $cAviso.BackColor = [DT]::Fundo
$lblAviso = New-Lbl "A restauracao devolve cada item ao local de origem e SOBRESCREVE os arquivos atuais. Feche os navegadores e o Outlook antes. As senhas so voltam no mesmo usuario / mesma maquina." 2 6 650 56 9.5 'Regular' ([DT]::Suave)
$lblAviso.Dock = 'Fill'
$cAviso.Controls.Add($lblAviso); $pgRest.Controls.Add($cAviso,0,1)

$espR = New-Object Windows.Forms.Panel; $espR.Dock='Fill'; $espR.BackColor=[DT]::Fundo; $pgRest.Controls.Add($espR,0,2)

$barR = New-Object Windows.Forms.Panel; $barR.Dock = 'Fill'; $barR.BackColor = [DT]::Fundo
$G.btnRest = New-Object Botao; $G.btnRest.Text = 'Restaurar backup'; $G.btnRest.Estilo = 'Primario'
$G.btnRest.Location = New-Object Drawing.Point(0,8); $G.btnRest.Size = New-Object Drawing.Size(200,42); $G.btnRest.BackColor = [DT]::Fundo
$barR.Controls.Add($G.btnRest); $pgRest.Controls.Add($barR,0,3)
$conteudo.Controls.Add($pgRest)

# ---------------------------------------------------------------------------
# Helpers de UI
# ---------------------------------------------------------------------------
function Log($msg) {
    $script:G.log.AppendText(("[{0}] {1}`r`n" -f (Get-Date -Format 'HH:mm:ss'), $msg))
    [System.Windows.Forms.Application]::DoEvents()
}
function Set-Status($pct,$txt) {
    if ($pct -ge 0) { $script:G.barra.Valor = [double]($pct/100.0) }
    if ($txt) { $script:G.status.Text = $txt }
    [System.Windows.Forms.Application]::DoEvents()
}
function Set-Selo($estado,$texto) {
    $c = $script:SeloCores[$estado]
    $script:G.selo.Definir($texto, $c[0], $c[1])
    [System.Windows.Forms.Application]::DoEvents()
}
function Set-Ocupado($ocupado) {
    $script:G.btnBackup.Enabled = -not $ocupado
    $script:G.btnRest.Enabled   = -not $ocupado
    foreach ($m in $script:G.menu.Values) { $m.Enabled = -not $ocupado }
    [System.Windows.Forms.Application]::DoEvents()
}
function Mostrar-Pagina($nome) {
    foreach ($k in $script:G.menu.Keys) { $script:G.menu[$k].Selecionado = ($k -eq $nome); $script:G.menu[$k].Invalidate() }
    if ($nome -eq 'backup') {
        $pgBackup.Visible = $true; $pgRest.Visible = $false
        $script:G.titulo.Text = 'Fazer backup'
        $script:G.sub.Text = 'Escolha o destino e o que salvar'
    } else {
        $pgBackup.Visible = $false; $pgRest.Visible = $true
        $script:G.titulo.Text = 'Restaurar backup'
        $script:G.sub.Text = 'Escolha a pasta do backup a restaurar'
    }
    Set-Selo 'Pronto' 'PRONTO'
}

# ---------------------------------------------------------------------------
# Eventos
# ---------------------------------------------------------------------------
$btnProc.Add_Click({
    $dlg = New-Object Windows.Forms.FolderBrowserDialog
    $dlg.Description = 'Selecione a pasta/HD externo'
    $dlg.ShowNewFolderButton = $true
    if ($dlg.ShowDialog() -eq [Windows.Forms.DialogResult]::OK) { $script:G.txtDest.Text = $dlg.SelectedPath }
})
$btnProc2.Add_Click({
    $dlg = New-Object Windows.Forms.FolderBrowserDialog
    $dlg.Description = 'Selecione a pasta do backup (Backup_...)'
    if ($dlg.ShowDialog() -eq [Windows.Forms.DialogResult]::OK) { $script:G.txtOrig.Text = $dlg.SelectedPath }
})

$G.btnBackup.Add_Click({
    if ([string]::IsNullOrWhiteSpace($script:G.txtDest.Text)) {
        [Windows.Forms.MessageBox]::Show('Escolha a pasta de destino primeiro.','Atencao',0,48) | Out-Null; return
    }
    $aviso = [Windows.Forms.MessageBox]::Show("FECHE os navegadores e o Outlook antes de continuar, senao alguns arquivos (incluindo senhas) podem ficar travados.`n`nContinuar?",'Antes de comecar',4,48)
    if ($aviso -ne [Windows.Forms.DialogResult]::Yes) { return }

    Set-Ocupado $true
    Set-Selo 'Andamento' 'EM ANDAMENTO'
    $script:OneDriveSkipped = New-Object System.Collections.Generic.List[string]
    $script:ErrosCopia      = New-Object System.Collections.Generic.List[string]
    $script:G.log.Clear()
    try {
        $carimbo = Get-Date -Format 'yyyy-MM-dd_HH-mm'
        $destino = Join-Path $script:G.txtDest.Text ("Backup_{0}_{1}" -f $env:COMPUTERNAME, $carimbo)
        New-Item -ItemType Directory -Path $destino -Force | Out-Null
        Log "Destino: $destino"

        $cats = @()
        if ($script:G.chkUsuario.Marcado) { $cats += 'Usuario' }
        if ($script:G.chkNav.Marcado)     { $cats += 'Navegadores' }
        if ($script:G.chkOutlook.Marcado) { $cats += 'Outlook' }

        Log 'Mapeando arquivos...'
        Set-Status 0 'Mapeando arquivos (pode demorar)...'
        $jobs = Get-Jobs | Where-Object { $cats -contains $_.Cat }
        $itens = New-Object System.Collections.Generic.List[object]
        foreach ($job in $jobs) {
            Log "  + $($job.Sub)"
            $destSub = Join-Path $destino $job.Sub
            Get-ChildItem -LiteralPath $job.Origem -Recurse -File -Force -Filter $job.Filtro -ErrorAction SilentlyContinue | ForEach-Object {
                if (Test-SomenteNuvem $_) { $script:OneDriveSkipped.Add($_.FullName); return }
                if ($job.ExcluirCache -and (Test-ExcluidoNavegador $_.FullName $job.Origem)) { return }
                $rel = $_.FullName.Substring($job.Origem.Length).TrimStart('\','/')
                $itens.Add([pscustomobject]@{ Source=$_.FullName; Target=(Join-Path $destSub $rel); Length=$_.Length })
            }
        }

        $total = ($itens | Measure-Object -Property Length -Sum).Sum; if (-not $total) { $total = 0 }
        Log ("Copiando {0} arquivos ({1})" -f $itens.Count, (Format-Tamanho $total))
        $copiado = [long]0; $n = 0
        foreach ($it in $itens) {
            $n++
            try {
                $dir = Split-Path $it.Target -Parent
                if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
                Copy-Item -LiteralPath $it.Source -Destination $it.Target -Force -ErrorAction Stop
                $copiado += $it.Length
            } catch { $script:ErrosCopia.Add("$($it.Source) -> $($_.Exception.Message)") }
            if ($total -gt 0) { Set-Status (($copiado/$total)*100) ("{0}/{1} | {2} de {3}" -f $n,$itens.Count,(Format-Tamanho $copiado),(Format-Tamanho $total)) }
        }

        $subs = $jobs | Select-Object -ExpandProperty Sub -Unique
        $manifest = foreach ($s in $subs) { [pscustomobject]@{ Sub=$s; Destino=(Get-DestinoRestauracao $s) } }
        [pscustomobject]@{ Computador=$env:COMPUTERNAME; Usuario=$env:USERNAME; Data=(Get-Date -Format 'o'); Itens=@($manifest) } |
            ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $destino 'manifest.json') -Encoding UTF8

        $destBytes = (Get-ChildItem $destino -Recurse -File -Force -ErrorAction SilentlyContinue | Measure-Object -Property Length -Sum).Sum
        if (-not $destBytes) { $destBytes = 0 }
        Log ("Verificacao: origem {0} / destino {1}" -f (Format-Tamanho $total), (Format-Tamanho $destBytes))
        if ([math]::Abs($total - $destBytes) -le 1MB) { Log 'OK - tamanho confere.' } else { Log 'ATENCAO - diferenca de tamanho (veja OneDrive/erros).' }
        if ($script:OneDriveSkipped.Count -gt 0) { Log ("{0} arquivo(s) so no OneDrive - continuam salvos la." -f $script:OneDriveSkipped.Count) }
        if ($script:ErrosCopia.Count -gt 0) { Log ("{0} arquivo(s) com erro." -f $script:ErrosCopia.Count) }

        $rel = Join-Path $destino 'RELATORIO_BACKUP.txt'
        $sb = New-Object System.Text.StringBuilder
        [void]$sb.AppendLine("RELATORIO DE BACKUP - $env:COMPUTERNAME / $env:USERNAME - $(Get-Date)")
        [void]$sb.AppendLine(''); [void]$sb.AppendLine('== SOMENTE NA NUVEM (OneDrive) ==')
        foreach ($x in $script:OneDriveSkipped) { [void]$sb.AppendLine($x) }
        [void]$sb.AppendLine(''); [void]$sb.AppendLine('== ERROS ==')
        foreach ($x in $script:ErrosCopia) { [void]$sb.AppendLine($x) }
        $sb.ToString() | Set-Content -LiteralPath $rel -Encoding UTF8

        Set-Status 100 'Backup concluido!'
        Set-Selo 'Concluido' 'CONCLUIDO'
        Log 'BACKUP CONCLUIDO!'
        [Windows.Forms.MessageBox]::Show('Backup concluido com sucesso!','Pronto',0,64) | Out-Null
    } catch {
        Set-Selo 'Erro' 'ERRO'
        Log "ERRO: $($_.Exception.Message)"
        [Windows.Forms.MessageBox]::Show("Ocorreu um erro: $($_.Exception.Message)",'Erro',0,16) | Out-Null
    } finally { Set-Ocupado $false }
})

$G.btnRest.Add_Click({
    if ([string]::IsNullOrWhiteSpace($script:G.txtOrig.Text)) {
        [Windows.Forms.MessageBox]::Show('Escolha a pasta do backup primeiro.','Atencao',0,48) | Out-Null; return
    }
    $root = $script:G.txtOrig.Text
    $mf = Join-Path $root 'manifest.json'
    if (-not (Test-Path $mf)) {
        [Windows.Forms.MessageBox]::Show('manifest.json nao encontrado nessa pasta.','Atencao',0,48) | Out-Null; return
    }
    $conf = [Windows.Forms.MessageBox]::Show("Isso vai SOBRESCREVER os arquivos atuais com os do backup.`nFeche navegadores e Outlook antes.`n`nContinuar?",'Confirmar restauracao',4,48)
    if ($conf -ne [Windows.Forms.DialogResult]::Yes) { return }

    Set-Ocupado $true
    Set-Selo 'Andamento' 'EM ANDAMENTO'
    $script:ErrosCopia = New-Object System.Collections.Generic.List[string]
    $script:G.log.Clear()
    try {
        $manifest = Get-Content -LiteralPath $mf -Raw | ConvertFrom-Json
        $itens = New-Object System.Collections.Generic.List[object]
        foreach ($entry in $manifest.Itens) {
            $origemBk = Join-Path $root $entry.Sub
            if (-not $entry.Destino) { Log "(pulado, sem destino) $($entry.Sub)"; continue }
            if (-not (Test-Path $origemBk)) { continue }
            Log "  + $($entry.Sub) -> $($entry.Destino)"
            Get-ChildItem -LiteralPath $origemBk -Recurse -File -Force -ErrorAction SilentlyContinue | ForEach-Object {
                $rel = $_.FullName.Substring($origemBk.Length).TrimStart('\','/')
                $itens.Add([pscustomobject]@{ Source=$_.FullName; Target=(Join-Path $entry.Destino $rel); Length=$_.Length })
            }
        }
        $total = ($itens | Measure-Object -Property Length -Sum).Sum; if (-not $total) { $total = 0 }
        Log ("Restaurando {0} arquivos ({1})" -f $itens.Count, (Format-Tamanho $total))
        $feito = [long]0; $n = 0
        foreach ($it in $itens) {
            $n++
            try {
                $dir = Split-Path $it.Target -Parent
                if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
                Copy-Item -LiteralPath $it.Source -Destination $it.Target -Force -ErrorAction Stop
                $feito += $it.Length
            } catch { $script:ErrosCopia.Add("$($it.Source) -> $($_.Exception.Message)") }
            if ($total -gt 0) { Set-Status (($feito/$total)*100) ("{0}/{1} | {2} de {3}" -f $n,$itens.Count,(Format-Tamanho $feito),(Format-Tamanho $total)) }
        }
        Set-Status 100 'Restauracao concluida!'
        Set-Selo 'Concluido' 'CONCLUIDO'
        Log 'RESTAURACAO CONCLUIDA!'
        if ($script:ErrosCopia.Count -gt 0) { Log ("{0} arquivo(s) com erro." -f $script:ErrosCopia.Count) }
        [Windows.Forms.MessageBox]::Show("Restauracao concluida!`nSe restaurou PSTs, reabra-os no Outlook (Arquivo > Abrir).",'Pronto',0,64) | Out-Null
    } catch {
        Set-Selo 'Erro' 'ERRO'
        Log "ERRO: $($_.Exception.Message)"
        [Windows.Forms.MessageBox]::Show("Ocorreu um erro: $($_.Exception.Message)",'Erro',0,16) | Out-Null
    } finally { Set-Ocupado $false }
})

# ---------------------------------------------------------------------------
# Inicio
# ---------------------------------------------------------------------------
Mostrar-Pagina 'backup'
[void]$f.ShowDialog()
