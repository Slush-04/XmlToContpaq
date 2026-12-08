using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;

namespace XmlToContpaqi;

/// <summary>
/// Sistema de diseño editorial con acento azul y soporte de
/// modo claro y modo oscuro. La app usa exclusivamente los roles de esta paleta,
/// por lo que cambiar de modo solo exige recalcular los colores y volver a
/// aplicar el tema a las ventanas abiertas.
/// </summary>
public static class Tema
{
    private static bool _oscuro;

    // --- Índices de rol dentro de la paleta ---
    private const int RolTinta = 0;
    private const int RolTintaSuave = 1;
    private const int RolGrafito = 2;
    private const int RolTexto = 3;
    private const int RolApagado = 4;
    private const int RolTenue = 5;
    private const int RolBorde = 6;
    private const int RolBordeFuerte = 7;
    private const int RolSuperficie = 8;
    private const int RolSuperficie2 = 9;
    private const int RolPapel = 10;
    private const int RolHover = 11;
    private const int RolSeleccion = 12;

    /// <summary>Paleta clara: papel blanco, tinta negra, bordes nítidos y estilizados.</summary>
    private static readonly Color[] PaletaClara =
    {
        Color.FromArgb(10, 10, 10),    // Tinta
        Color.FromArgb(28, 28, 28),    // TintaSuave
        Color.FromArgb(64, 64, 64),    // Grafito
        Color.FromArgb(38, 38, 38),    // Texto
        Color.FromArgb(115, 115, 115), // Apagado
        Color.FromArgb(158, 158, 158), // Tenue
        Color.FromArgb(222, 225, 230), // Borde: línea fina estilizada de 1px
        Color.FromArgb(180, 185, 195), // BordeFuerte: contraste medio elegante (no negro puro)
        Color.FromArgb(246, 246, 246), // Superficie
        Color.FromArgb(250, 250, 250), // Superficie2
        Color.White,                   // Papel
        Color.FromArgb(238, 238, 238), // Hover
        Color.FromArgb(225, 239, 244), // Seleccion
        Color.FromArgb(20, 104, 128)   // Acento
    };

    /// <summary>Paleta oscura: carbón profundo, tinta clara, bordes luminosos y uniformes.</summary>
    private static readonly Color[] PaletaOscura =
    {
        Color.FromArgb(237, 237, 237), // Tinta
        Color.FromArgb(220, 220, 220), // TintaSuave
        Color.FromArgb(198, 198, 198), // Grafito
        Color.FromArgb(212, 212, 212), // Texto
        Color.FromArgb(146, 146, 146), // Apagado
        Color.FromArgb(104, 104, 104), // Tenue
        Color.FromArgb(50, 52, 58),    // Borde: línea fina estilizada de 1px
        Color.FromArgb(80, 84, 92),    // BordeFuerte: contraste medio elegante (no blanco puro)
        Color.FromArgb(24, 24, 24),    // Superficie
        Color.FromArgb(31, 31, 31),    // Superficie2
        Color.FromArgb(16, 16, 16),    // Papel
        Color.FromArgb(39, 39, 39),    // Hover
        Color.FromArgb(31, 57, 66),    // Seleccion
        Color.FromArgb(111, 202, 220)  // Acento
    };

    public const string FuenteBase = "Segoe UI";
    public const string FuenteMono = "Consolas";
    public const string FuenteIconos = "Segoe MDL2 Assets";

    /// <summary>
    /// Escala tipográfica global. La app se diseñó a 1.0; durante un tiempo se
    /// redujo a 0.81 para "que cupiera todo" y el texto quedó por debajo de
    /// 8 pt (ilegible en pantallas de 1366×768). Ahora se usa el tamaño real
    /// de diseño y el espacio se gana con la barra lateral auto-ocultable.
    /// </summary>
    public const float Escala = 1.0F;

    /// <summary>True cuando está activo el modo oscuro.</summary>
    public static bool ModoOscuro => _oscuro;

    /// <summary>Se dispara después de cambiar de modo y reaplicar el tema.</summary>
    public static event Action? CambioModo;

    // --- Roles de color (se resuelven siempre contra la paleta activa) ---
    public static Color Tinta => Rol(RolTinta);
    public static Color TintaSuave => Rol(RolTintaSuave);
    public static Color Grafito => Rol(RolGrafito);
    public static Color Texto => Rol(RolTexto);
    public static Color Apagado => Rol(RolApagado);
    public static Color Tenue => Rol(RolTenue);
    public static Color Borde => Rol(RolBorde);
    public static Color BordeFuerte => Rol(RolBordeFuerte);
    public static Color Superficie => Rol(RolSuperficie);
    public static Color Superficie2 => Rol(RolSuperficie2);
    public static Color Papel => Rol(RolPapel);
    public static Color Hover => Rol(RolHover);
    public static Color Seleccion => Rol(RolSeleccion);
    public static Color Acento => Rol(13);

    private static Color Rol(int indice) => (_oscuro ? PaletaOscura : PaletaClara)[indice];

    private static float Esc(float tam) => Math.Max(7.0F, (float)Math.Round(tam * Escala, 1));

    /// <summary>Fuente exacta escalada.</summary>
    public static Font Exacta(float tam, FontStyle estilo = FontStyle.Regular) =>
        new(FuenteBase, Esc(tam), estilo);

    public static Font F(float tam) => Exacta(tam, FontStyle.Regular);
    public static Font FB(float tam) => Exacta(tam, FontStyle.Bold);
    public static Font FI(float tam) => Exacta(tam, FontStyle.Italic);
    public static Font FM(float tam) => new(FuenteMono, Esc(tam));

    /// <summary>Fuente de iconos del sistema (Segoe MDL2 Assets, presente desde Windows 10).</summary>
    public static Font Icono(float tam) => new(FuenteIconos, Esc(tam));

    // --- CAMBIO DE MODO ---

    /// <summary>Activa o desactiva el modo oscuro y reaplica el tema a todas las ventanas.</summary>
    public static void CambiarModo(bool oscuro)
    {
        _oscuro = oscuro;
        AplicarATodasLasVentanas();
        CambioModo?.Invoke();
    }

    /// <summary>Alterna entre modo claro y modo oscuro.</summary>
    public static void AlternarModo() => CambiarModo(!_oscuro);

    /// <summary>Reaplica el tema a cada formulario abierto.</summary>
    public static void AplicarATodasLasVentanas()
    {
        foreach (var form in Application.OpenForms.Cast<Form>().ToArray())
        {
            try
            {
                Aplicar(form);
                form.Invalidate(true);
            }
            catch
            {
                // Una ventana que se está cerrando no debe interrumpir el cambio de tema.
            }
        }
    }

    // --- TRADUCCIÓN DE COLORES ---

    /// <summary>
    /// Traduce un color de fondo heredado al rol equivalente de la paleta activa.
    /// Los colores que ya pertenecen a la paleta conservan su rol (Papel sigue siendo
    /// Papel) aunque su valor cambie entre modo claro y oscuro.
    /// </summary>
    public static Color TraducirFondo(Color c)
    {
        if (c.IsEmpty || c == Color.Transparent) return c;

        var actual = _oscuro ? PaletaOscura : PaletaClara;
        var contraria = _oscuro ? PaletaClara : PaletaOscura;

        int rol = Array.IndexOf(actual, c);
        if (rol >= 0) return actual[rol];

        rol = Array.IndexOf(contraria, c);
        if (rol >= 0) return actual[rol];

        return MapearLuminanciaFondo(c, _oscuro);
    }

    /// <summary>Traduce un color de texto al rol equivalente de la paleta activa.</summary>
    public static Color TraducirTexto(Color c)
    {
        if (c.IsEmpty || c == Color.Transparent) return c;

        var actual = _oscuro ? PaletaOscura : PaletaClara;
        var contraria = _oscuro ? PaletaClara : PaletaOscura;

        int rol = Array.IndexOf(actual, c);
        if (rol >= 0) return actual[rol];

        rol = Array.IndexOf(contraria, c);
        if (rol >= 0) return actual[rol];

        int lum = Luminancia(c);
        if (!_oscuro) return lum > 220 ? Tinta : Texto;
        if (lum < 96) return Texto;
        if (lum < 160) return Apagado;
        return c;
    }

    /// <summary>Compatible con la API anterior: convierte un color heredado a un rol de fondo.</summary>
    public static Color Mapear(Color c) => TraducirFondo(c);

    private static int Luminancia(Color c) => (int)(0.299 * c.R + 0.587 * c.G + 0.114 * c.B);

    private static Color MapearLuminanciaFondo(Color c, bool oscuro)
    {
        if (c.R == c.G && c.G == c.B)
        {
            if (!oscuro)
            {
                // Quitar fondo negro heredado: cualquier color oscuro se convierte a blanco.
                return c.R < 40 ? Papel : c;
            }

            if (c.R >= 235) return Papel;
            if (c.R >= 200) return Superficie;
            if (c.R >= 150) return Apagado;
            if (c.R >= 70) return Tenue;
            return c;
        }

        int lum = Luminancia(c);
        if (!oscuro)
        {
            if (lum >= 235) return Papel;
            if (lum >= 200) return Superficie;
            if (lum >= 150) return Tenue;
            if (lum >= 110) return Apagado;
            if (lum >= 70) return Grafito;
            return Papel; // NUNCA devolver fondo negro
        }

        if (lum >= 235) return Papel;
        if (lum >= 200) return Superficie;
        if (lum >= 150) return Apagado;
        if (lum >= 90) return Tenue;
        return c;
    }

    // --- APLICACIÓN DEL TEMA ---

    /// <summary>Aplica el tema a todo el árbol de controles.</summary>
    public static void Aplicar(Control raiz)
    {
        if (raiz is Form form)
        {
            form.HandleCreated -= AlCrearHandleFormulario;
            form.HandleCreated += AlCrearHandleFormulario;
            if (form.IsHandleCreated) AplicarTituloVentana(form);
        }

        AplicarRec(raiz);
    }

    private static void AlCrearHandleFormulario(object? s, EventArgs e)
    {
        if (s is Form form) AplicarTituloVentana(form);
    }

    [DllImport("dwmapi.dll")]
    private static extern int DwmSetWindowAttribute(IntPtr hwnd, int atributo, ref int valor, int tamano);

    /// <summary>
    /// Tiñe la barra de título nativa de Windows para que combine con el modo activo.
    /// En versiones antiguas de Windows la API no existe y se conserva el título del sistema.
    /// </summary>
    public static void AplicarTituloVentana(Form form)
    {
        if (!form.IsHandleCreated) return;

        try
        {
            int oscuro = _oscuro ? 1 : 0;
            const int DwmwaUseImmersiveDarkMode = 20;
            const int DwmwaUseImmersiveDarkModeLegacy = 19;

            int resultado = DwmSetWindowAttribute(form.Handle, DwmwaUseImmersiveDarkMode,
                ref oscuro, sizeof(int));
            if (resultado != 0)
                DwmSetWindowAttribute(form.Handle, DwmwaUseImmersiveDarkModeLegacy,
                    ref oscuro, sizeof(int));
        }
        catch
        {
            // Sin soporte de DWM: la app sigue funcionando con el título estándar.
        }
    }

    private static void AplicarRec(Control c)
    {
        string tag = c.Tag as string ?? "";
        bool conservar = tag.Contains("keep", StringComparison.OrdinalIgnoreCase);

        c.BackColor = TraducirFondo(c.BackColor);
        c.ForeColor = TraducirTexto(c.ForeColor);

        if (conservar)
        {
            // Los controles con Tag "keep" conservan su diseño propio,
            // pero sus colores planos deben seguir el modo activo.
            if (c is Button kb)
            {
                kb.FlatAppearance.BorderColor = TraducirFondo(kb.FlatAppearance.BorderColor);
                kb.FlatAppearance.MouseOverBackColor = TraducirFondo(kb.FlatAppearance.MouseOverBackColor);
                kb.FlatAppearance.MouseDownBackColor = TraducirFondo(kb.FlatAppearance.MouseDownBackColor);
            }
        }
        else
        {
            switch (c)
            {
                case DataGridView g: EstilizarGrid(g); break;
                case Button b: EstilizarBoton(b); break;
                case Label l: l.UseMnemonic = false; break;
                case TextBox t:
                    t.BackColor = t.ReadOnly ? Superficie : Papel;
                    t.ForeColor = t.ReadOnly ? Apagado : Texto;
                    t.BorderStyle = BorderStyle.FixedSingle;
                    if (t.Font.FontFamily.Name != FuenteBase && t.Font.FontFamily.Name != FuenteMono)
                        t.Font = new Font(FuenteBase, t.Font.Size, t.Font.Style);
                    break;
                case DateTimePicker dtp:
                    EstilizarFecha(dtp);
                    break;
                case ComboBox cb:
                    cb.FlatStyle = FlatStyle.Flat;
                    cb.BackColor = Papel;
                    cb.ForeColor = Texto;
                    if (cb.Font.FontFamily.Name != FuenteBase)
                        cb.Font = new Font(FuenteBase, cb.Font.Size, cb.Font.Style);
                    break;
                case ListBox lb:
                    EstilizarLista(lb);
                    break;
                case StatusStrip ss:
                    ss.BackColor = Papel;
                    ss.ForeColor = Apagado;
                    ss.SizingGrip = false;
                    foreach (ToolStripItem item in ss.Items)
                        item.ForeColor = TraducirTexto(item.ForeColor);
                    break;
                case TabControl tc:
                    tc.Appearance = TabAppearance.FlatButtons;
                    break;
                case SplitContainer sc:
                    sc.BackColor = Borde;
                    sc.Panel1.BackColor = TraducirFondo(sc.Panel1.BackColor);
                    sc.Panel2.BackColor = TraducirFondo(sc.Panel2.BackColor);
                    break;
                case GroupBox gb:
                    gb.BackColor = Papel;
                    gb.ForeColor = Tinta;
                    gb.Font = FB(8F);
                    break;
            }
        }

        foreach (Control hijo in c.Controls) AplicarRec(hijo);
    }

    /// <summary>Botón plano: borde uniforme estilizado de 1px (tinta para primario, contorno sutil para normal).</summary>
    public static void EstilizarBoton(Button b, bool? primario = null)
    {
        bool esPri = primario ?? (b.Font.Bold || b.FlatAppearance.BorderSize == 2);

        b.FlatStyle = FlatStyle.Flat;
        b.FlatAppearance.BorderSize = 1;
        b.FlatAppearance.BorderColor = esPri ? Tinta : BordeFuerte;
        b.Font = esPri ? FB(9F) : F(9F);
        b.Cursor = Cursors.Hand;
        b.UseVisualStyleBackColor = false;
        b.UseMnemonic = false;
        b.TextAlign = ContentAlignment.MiddleCenter;
        b.Padding = new Padding(8, 2, 8, 2);

        b.BackColor = esPri ? Tinta : Papel;
        b.ForeColor = esPri ? Papel : Tinta;
        b.FlatAppearance.MouseOverBackColor = esPri ? TintaSuave : Hover;
        b.FlatAppearance.MouseDownBackColor = esPri ? Grafito : Seleccion;
        b.Region = null;

        b.Paint -= PintarBotonBorde;
        b.Paint += PintarBotonBorde;
    }

    private static void PintarBotonBorde(object? s, PaintEventArgs e)
    {
        if (s is not Button b || b.Width <= 0 || b.Height <= 0 || e.Graphics == null) return;
        bool esPri = b.BackColor.ToArgb() == Tinta.ToArgb();
        using var pen = new Pen(esPri ? Tinta : BordeFuerte, 1);
        e.Graphics.DrawRectangle(pen, 0, 0, b.Width - 1, b.Height - 1);
    }

    public static bool EsOscuro(Color c) => Luminancia(c) < 128;

    /// <summary>Grid editorial: cabecera con línea fuerte, filas alternas y marco de tinta.</summary>
    public static void EstilizarGrid(DataGridView g)
    {
        g.BackgroundColor = Papel;
        g.BorderStyle = BorderStyle.None;
        g.GridColor = Borde;
        g.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
        g.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.None;
        g.RowHeadersBorderStyle = DataGridViewHeaderBorderStyle.None;
        g.EnableHeadersVisualStyles = false;

        g.ColumnHeadersDefaultCellStyle = new DataGridViewCellStyle
        {
            BackColor = Superficie,
            ForeColor = Tinta,
            Font = FB(8.5F),
            Alignment = DataGridViewContentAlignment.MiddleLeft,
            Padding = new Padding(8, 6, 8, 6),
            SelectionBackColor = Superficie,
            SelectionForeColor = Tinta
        };

        g.DefaultCellStyle = new DataGridViewCellStyle
        {
            Font = F(9F),
            BackColor = Papel,
            ForeColor = Texto,
            SelectionBackColor = Seleccion,
            SelectionForeColor = Tinta,
            Padding = new Padding(8, 4, 8, 4),
            WrapMode = DataGridViewTriState.False
        };

        g.AlternatingRowsDefaultCellStyle = new DataGridViewCellStyle
        {
            BackColor = Superficie2,
            ForeColor = Texto,
            SelectionBackColor = Seleccion,
            SelectionForeColor = Tinta
        };

        g.RowTemplate.Height = 31;
        g.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
        g.ColumnHeadersHeight = 38;
        g.RowHeadersVisible = false;
        g.ScrollBars = ScrollBars.Both;

        TraducirEstilosGrid(g);

        g.CellPainting -= PintarCabeceraGrid;
        g.CellPainting += PintarCabeceraGrid;
        g.Paint -= PintarMarcoGrid;
        g.Paint += PintarMarcoGrid;
    }

    /// <summary>
    /// Los estilos por fila/columna/celda que se asignan en tiempo de ejecución
    /// (por ejemplo, filas con problemas) también deben seguir el modo activo.
    /// </summary>
    private static void TraducirEstilosGrid(DataGridView g)
    {
        void Traducir(DataGridViewCellStyle s)
        {
            s.ForeColor = TraducirTexto(s.ForeColor);
            s.BackColor = TraducirFondo(s.BackColor);
            s.SelectionForeColor = TraducirTexto(s.SelectionForeColor);
            s.SelectionBackColor = TraducirFondo(s.SelectionBackColor);
        }

        foreach (DataGridViewColumn col in g.Columns)
            Traducir(col.DefaultCellStyle);

        foreach (DataGridViewRow row in g.Rows)
        {
            Traducir(row.DefaultCellStyle);
            foreach (DataGridViewCell cell in row.Cells)
                Traducir(cell.Style);
        }
    }

    private static void PintarCabeceraGrid(object? s, DataGridViewCellPaintingEventArgs e)
    {
        if (s is not DataGridView || e.RowIndex != -1 || e.ColumnIndex < 0 || e.Graphics == null) return;

        e.Paint(e.ClipBounds, DataGridViewPaintParts.All);
        using (var pen = new Pen(BordeFuerte, 1))
        {
            var r = e.CellBounds;
            e.Graphics.DrawLine(pen, r.Left, r.Bottom - 1, r.Right, r.Bottom - 1);
        }
        e.Handled = true;
    }

    private static void PintarMarcoGrid(object? s, PaintEventArgs e)
    {
        if (s is not DataGridView g || g.Width <= 0 || g.Height <= 0 || e.Graphics == null) return;
        using var pen = new Pen(Borde, 1);
        e.Graphics.DrawRectangle(pen, 0, 0, g.Width - 1, g.Height - 1);

        // Línea inferior continua del encabezado de columnas (de lado a lado del grid)
        if (g.ColumnHeadersVisible && g.ColumnHeadersHeight > 0)
        {
            using var penHeader = new Pen(BordeFuerte, 1);
            int yHeader = g.ColumnHeadersHeight - 1;
            e.Graphics.DrawLine(penHeader, 0, yHeader, g.Width - 1, yHeader);
        }
    }

    /// <summary>Selector de fecha coherente con la paleta: campo y calendario desplegable.</summary>
    public static void EstilizarFecha(DateTimePicker dtp)
    {
        dtp.Font = new Font(FuenteBase, dtp.Font.Size, dtp.Font.Style);
        dtp.BackColor = Papel;
        dtp.ForeColor = Texto;
        dtp.CalendarMonthBackground = Papel;
        dtp.CalendarForeColor = Texto;
        dtp.CalendarTitleBackColor = Tinta;
        dtp.CalendarTitleForeColor = Papel;
        dtp.CalendarTrailingForeColor = Tenue;
    }

    /// <summary>Lista editorial: filas compactas y selección con barra de tinta.</summary>
    public static void EstilizarLista(ListBox lb)
    {
        lb.BackColor = Papel;
        lb.ForeColor = Texto;
        lb.BorderStyle = BorderStyle.None;
        lb.DrawMode = DrawMode.OwnerDrawFixed;
        lb.ItemHeight = 30;
        lb.Font = F(9.5F);
        lb.DrawItem -= DibujarItemLista;
        lb.DrawItem += DibujarItemLista;
    }

    private static void DibujarItemLista(object? s, DrawItemEventArgs e)
    {
        if (s is not ListBox lb || e.Index < 0 || e.Index >= lb.Items.Count || e.Graphics == null) return;

        bool sel = (e.State & DrawItemState.Selected) != 0;
        using (var fondo = new SolidBrush(sel ? Superficie : Papel))
            e.Graphics.FillRectangle(fondo, e.Bounds);

        if (sel)
        {
            using var marca = new SolidBrush(Tinta);
            e.Graphics.FillRectangle(marca, e.Bounds.Left, e.Bounds.Top, 3, e.Bounds.Height);
        }

        string texto = lb.GetItemText(lb.Items[e.Index]) ?? "";
        var area = new Rectangle(e.Bounds.X + 12, e.Bounds.Y, e.Bounds.Width - 16, e.Bounds.Height);
        TextRenderer.DrawText(e.Graphics, texto, lb.Font, area,
            sel ? Tinta : Texto,
            TextFormatFlags.Left | TextFormatFlags.VerticalCenter |
            TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);

        if ((e.State & DrawItemState.Focus) != 0)
            e.DrawFocusRectangle();

        using var pen = new Pen(Borde, 1);
        e.Graphics.DrawLine(pen, e.Bounds.Left, e.Bounds.Bottom - 1,
            e.Bounds.Right - 1, e.Bounds.Bottom - 1);
    }

    /// <summary>Tarjeta: fondo del papel activo con borde de 1px uniforme. Sin sombras.</summary>
    public static void EstilizarTarjeta(Panel p)
    {
        p.BackColor = Papel;
        p.Paint -= PintarBordeTarjeta;
        p.Paint += PintarBordeTarjeta;
        p.Resize -= RedibujarTarjeta;
        p.Resize += RedibujarTarjeta;
    }

    private static void PintarBordeTarjeta(object? s, PaintEventArgs e)
    {
        if (s is not Panel p || p.Width <= 0 || p.Height <= 0 || e.Graphics == null) return;
        using var pen = new Pen(Borde, 1);
        e.Graphics.DrawRectangle(pen, 0, 0, p.Width - 1, p.Height - 1);
    }

    private static void RedibujarTarjeta(object? s, EventArgs e)
    {
        if (s is Panel p) p.Invalidate();
    }

    /// <summary>Línea horizontal inferior de 1px, resuelta contra la paleta activa en cada repintado.</summary>
    public static void LineaInferior(Control c, Color? color = null)
    {
        c.Paint += (_, e) =>
        {
            if (e.Graphics == null) return;
            var col = TraducirFondo(color ?? Borde);
            using var pen = new Pen(col, 1);
            e.Graphics.DrawLine(pen, 0, c.Height - 1, c.Width - 1, c.Height - 1);
        };
    }

    /// <summary>Línea horizontal superior de 1px, resuelta contra la paleta activa en cada repintado.</summary>
    public static void LineaSuperior(Control c, Color? color = null)
    {
        c.Paint += (_, e) =>
        {
            if (e.Graphics == null) return;
            var col = TraducirFondo(color ?? Borde);
            using var pen = new Pen(col, 1);
            e.Graphics.DrawLine(pen, 0, 0, c.Width - 1, 0);
        };
    }

    /// <summary>Etiqueta de sección: mayúsculas pequeñas.</summary>
    public static Label Etiqueta(string texto, float tam = 8F, Color? color = null) => new()
    {
        Text = texto.ToUpperInvariant(),
        Font = FB(tam),
        ForeColor = color ?? Apagado,
        AutoSize = true
    };
}

/// <summary>
/// Botón de navegación lateral: fondo del papel activo y barra de tinta cuando está activo.
/// Admite un icono (Segoe MDL2) y un modo compacto de riel: solo icono, centrado.
/// </summary>
public sealed class NavButton : Button
{
    private bool _hover;
    private string? _icono;

    public bool Activo { get; private set; }

    /// <summary>True cuando la barra lateral está en modo riel (solo iconos).</summary>
    public bool Compacto { get; private set; }

    /// <summary>Etiqueta completa, que se conserva aunque el botón esté compacto.</summary>
    public string TextoLargo { get; }

    public NavButton(string texto, string? icono = null)
    {
        TextoLargo = texto;
        _icono = icono;

        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                 ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        Text = "";
        Dock = DockStyle.Top;
        Height = 44;
        FlatStyle = FlatStyle.Flat;
        FlatAppearance.BorderSize = 0;
        Cursor = Cursors.Hand;
        Font = Tema.F(9.5F);
        TabStop = true;
        UseMnemonic = false;
        BackColor = Tema.Papel;
        ForeColor = Tema.Tinta;
        AccessibleName = texto;
        Tag = "keep";
    }

    public void EstablecerIcono(string? icono)
    {
        _icono = icono;
        Invalidate();
    }

    /// <summary>Riel (solo icono) o barra completa (icono + etiqueta).</summary>
    public void EstablecerCompacto(bool compacto)
    {
        if (Compacto == compacto) return;
        Compacto = compacto;
        Invalidate();
    }

    public void EstablecerActivo(bool activo)
    {
        Activo = activo;
        Font = Tema.Exacta(9.5F, activo ? FontStyle.Bold : FontStyle.Regular);
        Invalidate();
    }

    protected override void OnMouseEnter(EventArgs e) { _hover = true; Invalidate(); base.OnMouseEnter(e); }
    protected override void OnMouseLeave(EventArgs e) { _hover = false; Invalidate(); base.OnMouseLeave(e); }
    protected override void OnGotFocus(EventArgs e) { base.OnGotFocus(e); Invalidate(); }
    protected override void OnLostFocus(EventArgs e) { base.OnLostFocus(e); Invalidate(); }

    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        Color fondo = Activo ? Tema.Seleccion : _hover ? Tema.Superficie : Tema.Papel;
        using (var b = new SolidBrush(fondo)) g.FillRectangle(b, ClientRectangle);

        if (Activo)
        {
            using var marca = new SolidBrush(Tema.Acento);
            g.FillRectangle(marca, 0, 8, 3, Height - 16);
        }

        Color tinta = Activo ? Tema.Acento : _hover ? Tema.Tinta : Tema.Grafito;

        // El icono SIEMPRE se dibuja centrado en la franja del riel (0 a 56 px).
        // Así nunca vibra, se desplaza ni salta durante las animaciones.
        if (_icono != null)
        {
            using var fuenteIcono = Tema.Icono(13F);
            var areaIcono = new Rectangle(0, 0, 56, Height);
            TextRenderer.DrawText(g, _icono, fuenteIcono, areaIcono,
                Activo ? Tema.Acento : _hover ? Tema.Tinta : Tema.Apagado,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter |
                TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding);
        }

        // El texto se dibuja a partir de x = 56 con recorte suave (ellipsis)
        if (Width > 64)
        {
            // Área estable: el borde de la barra revela el texto sin recalcular
            // puntos suspensivos distintos en cada frame de la animación.
            var areaTexto = new Rectangle(56, 0, Math.Max(160, Width - 64), Height);
            TextRenderer.DrawText(g, TextoLargo, Font, areaTexto, tinta,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter |
                TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
        }

        if (Focused && ShowFocusCues)
            ControlPaint.DrawFocusRectangle(g, Rectangle.Inflate(ClientRectangle, -5, -5), tinta, fondo);
    }
}

/// <summary>
/// Botón grande de barra de herramientas al estilo CONTPAQi: icono (Segoe MDL2)
/// arriba y etiqueta pequeña abajo. Se dibuja por completo para conservar el
/// diseño monocromático en modo claro y oscuro.
/// </summary>
public sealed class BotonHerramienta : Button
{
    private bool _hover;
    private bool _presionado;

    /// <summary>Glifo de Segoe MDL2 Assets que se dibuja en la parte superior.</summary>
    public string Icono { get; set; }

    /// <summary>True para la acción principal (fondo de tinta, texto de papel).</summary>
    public bool Resaltado { get; set; }

    /// <summary>Etiqueta visible debajo del icono.</summary>
    public string TextoLargo { get; }

    public BotonHerramienta(string texto, string icono, bool resaltado = false)
    {
        TextoLargo = texto;
        Icono = icono;
        Resaltado = resaltado;

        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                 ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);

        Text = "";
        FlatStyle = FlatStyle.Flat;
        FlatAppearance.BorderSize = 0;
        Size = new Size(56, 42);
        Margin = new Padding(1, 2, 1, 2);
        Cursor = Cursors.Hand;
        Font = Tema.F(6.5F);
        TabStop = true;
        UseMnemonic = false;
        BackColor = Tema.Papel;
        ForeColor = Tema.Tinta;
        Tag = "keep";
        AccessibleName = texto;
    }

    protected override void OnMouseEnter(EventArgs e) { _hover = true; Invalidate(); base.OnMouseEnter(e); }
    protected override void OnMouseLeave(EventArgs e) { _hover = false; _presionado = false; Invalidate(); base.OnMouseLeave(e); }
    protected override void OnMouseDown(MouseEventArgs e) { _presionado = true; Invalidate(); base.OnMouseDown(e); }
    protected override void OnMouseUp(MouseEventArgs e) { _presionado = false; Invalidate(); base.OnMouseUp(e); }
    protected override void OnEnabledChanged(EventArgs e) { Invalidate(); base.OnEnabledChanged(e); }
    protected override void OnGotFocus(EventArgs e) { base.OnGotFocus(e); Invalidate(); }
    protected override void OnLostFocus(EventArgs e) { base.OnLostFocus(e); Invalidate(); }

    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        bool activo = Enabled;

        Color fondo = !activo ? Tema.Superficie
            : Resaltado ? (_presionado ? Tema.TintaSuave : Tema.Tinta)
            : _presionado ? Tema.Seleccion
            : _hover ? Tema.Superficie
            : Tema.Papel;

        using (var b = new SolidBrush(fondo))
            g.FillRectangle(b, ClientRectangle);

        if (Focused && ShowFocusCues)
            ControlPaint.DrawFocusRectangle(g, Rectangle.Inflate(ClientRectangle, -3, -3),
                Resaltado ? Tema.Papel : Tema.Tinta, fondo);

        if (!Resaltado && _hover && activo)
        {
            using var pen = new Pen(Tema.BordeFuerte, 1);
            g.DrawRectangle(pen, 0, 0, Width - 1, Height - 1);
        }

        Color tintaIcono = !activo ? Tema.Tenue : Resaltado ? Tema.Papel : Tema.Tinta;
        using (var fuenteIcono = Tema.Icono(10F))
        {
            var areaIcono = new Rectangle(0, 2, Width, 15);
            TextRenderer.DrawText(g, Icono, fuenteIcono, areaIcono, tintaIcono,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter |
                TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding);
        }

        Color tintaTexto = !activo ? Tema.Tenue : Resaltado ? Tema.Papel : Tema.Grafito;
        using var fuenteTexto = Tema.F(6.5F);
        var areaTexto = new Rectangle(2, 16, Width - 4, Height - 17);
        TextRenderer.DrawText(g, TextoLargo, fuenteTexto, areaTexto, tintaTexto,
            TextFormatFlags.HorizontalCenter | TextFormatFlags.Top |
            TextFormatFlags.WordBreak | TextFormatFlags.NoPrefix);
    }
}
