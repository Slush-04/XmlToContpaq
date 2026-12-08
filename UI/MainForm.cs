using System.Data;
using System.Diagnostics;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;

namespace XmlToContpaqi;

public sealed class MainForm : Form
{
    private Dictionary<string, CfdiInfo> _xmlIndice = new(StringComparer.OrdinalIgnoreCase);
    private List<string> _erroresEscaneo = new();
    private Dictionary<string, CuentaConfig> _mapaCuentas = new(StringComparer.OrdinalIgnoreCase);
    private List<ReglaConfig> _reglas = new();
    private List<PolizaRow> _polizas = new();

    private DataTable _dtPolizas = null!;
    private DataTable _dtXmls = null!;
    private DataTable _dtCuentas = null!;
    private DataTable _dtReglas = null!;

    private BindingSource _bsPolizas = null!;
    private BindingSource _bsXmls = null!;
    private BindingSource _bsCuentas = null!;
    private BindingSource _bsReglas = null!;

    private DataGridView _gridPolizas = null!;
    private DataGridView _gridXmls = null!;
    private DataGridView _gridCuentas = null!;
    private DataGridView _gridReglas = null!;

    private Panel _sidebar = null!;
    private Panel _espacioSidebar = null!;
    private Panel _pnlBrand = null!;
    private Panel _pnlCliente = null!;
    private Label _lblBrand = null!;
    private Label _lblSubBrand = null!;
    private Label _lblMarcaCompacta = null!;
    private Button _btnFijar = null!;
    private ToolTip _tipBarra = null!;
    private System.Windows.Forms.Timer _tmrAnim = null!;
    private System.Windows.Forms.Timer _tmrHover = null!;
    private bool _barraFijada = true;
    private bool _navCompacto;
    private bool _compactoAplicado;
    private bool _noExpandirHastaSalir;
    private bool _cerrando;
    private int _anchoObjetivo = AnchoBarra;
    private readonly Stopwatch _relojBarra = new();
    private readonly Stopwatch _relojSalidaBarra = new();
    private int _anchoInicioBarra;
    private bool _focoBarraTeclado;
    private const double DuracionBarraMs = 180;

    private const int AnchoRiel = 56;
    private const int AnchoBarra = 224;
    private const int AltoHeaderCompleto = 128;
    private const int AltoHeaderCompacto = 70;
    private const int PaginaContabilizadorIndex = 5;
    private Panel _header = null!;
    private FlowLayoutPanel _pnlHeaderAcciones = null!;
    private Label _lblHeaderTitle = null!;
    private Label _lblHeaderSub = null!;
    private TextBox _txtSearch = null!;
    private TabControl _tabMain = null!;
    private PaginaAddMetadata _paginaAddMetadata = null!;
    private PaginaContabilizador _paginaContabilizador = null!;

    private Label _lblKpiTotalXmls = null!;
    private Label _lblKpiMontoTotal = null!;
    private Label _lblKpiPolizasListas = null!;
    private Label _lblKpiRfcsCount = null!;

    private Label _lblCliNom = null!;
    private Label _lblCliRfc = null!;
    private Label _lblCliCarpeta = null!;

    /// <summary>Actualiza la tarjeta de configuración con la empresa CONTPAQi del cliente.</summary>
    private Action? _actualizarTarjetaEmpresa;

    private TextBox _txtDashboardXmlPath = null!;
    private TextBox _txtPolizaConceptoMov = null!;
    private Label _lblPolizaConceptoHeader = null!;

    private ToolStripStatusLabel _lblStatusText = null!;
    private ToolStripStatusLabel _lblDbPath = null!;

    private Dictionary<string, RegistroExportacion> _mapaHistorialExportaciones = new(StringComparer.OrdinalIgnoreCase);
    private Font? _fontGridBold;
    private readonly HashSet<string> _foliosUnificados = new(StringComparer.OrdinalIgnoreCase);

    // Controles del Probador / Simulador de Reglas
    private TextBox _txtSimuladorConcepto = null!;
    private Panel _cardSimuladorResultado = null!;
    private Label _lblSimuladorGanador = null!;
    private Label _lblSimuladorDetalle = null!;
    private FlowLayoutPanel _pnlSimuladorKeywords = null!;
    private Label _lblSimuladorRunnerUps = null!;

    private ComboBox _cmbTipoGlobal = null!;
    private ToolStripStatusLabel _lblTema = null!;
    private int _tipoPolGlobal = 1;
    private int _modoMultiConcepto = 1;

    public bool SolicitoCambioCliente { get; private set; }

    private readonly List<NavButton> _navButtons = new();
    private bool _suspendido;

    public MainForm()
    {
        Program.Diag("ctor: InicializarBaseDatos");
        DbService.InicializarBaseDatos();
        Program.Diag("ctor: Recargar catálogo de cuentas");
        CuentasDisponibles.Recargar();
        Program.Diag("ctor: ObtenerTipoPolGlobal");
        _tipoPolGlobal = DbService.ObtenerTipoPolGlobal();
        Program.Diag("ctor: ObtenerModoMultiConcepto");
        _modoMultiConcepto = DbService.ObtenerModoMultiConcepto();

        Font = Tema.F(9.5F);
        Text = "XmlToContpaqi · Suite de Pólizas para CONTPAQi®";
        StartPosition = FormStartPosition.CenterScreen;
        Size = new Size(1280, 780);
        MinimumSize = new Size(1100, 660);
        KeyPreview = true;
        BackColor = Tema.Papel;

        SetStyle(ControlStyles.OptimizedDoubleBuffer |
                 ControlStyles.AllPaintingInWmPaint |
                 ControlStyles.ResizeRedraw, true);
        DoubleBuffered = true;

        KeyDown += (_, e) =>
        {
            if (e.Control && e.KeyCode == Keys.F && _txtSearch.Visible)
            {
                _txtSearch.Focus();
                _txtSearch.SelectAll();
                e.SuppressKeyPress = true;
                return;
            }
            if (e.KeyCode == Keys.F5) { CargarDatosYEscaneo(); e.Handled = true; }
            else if (e.KeyCode == Keys.F9) { GenerarTxtContpaqi(); e.Handled = true; }
            else if (e.Control && e.KeyCode == Keys.S) { GuardarTodoEnDb(); e.Handled = true; }
            else if (e.Control && e.KeyCode == Keys.T) { AlternarModoTema(); e.Handled = true; }
            else if (e.Control && e.KeyCode == Keys.B) { AlternarFijarBarra(); e.Handled = true; }
        };

        FormClosing += (_, _) =>
        {
            // Los temporizadores de la barra deben morir con la ventana.
            _cerrando = true;
            _tmrHover?.Stop();
            _tmrAnim?.Stop();
            GuardarTodoEnDb();
        };

        Program.Diag("ctor: ConstruirUi");
        ConstruirUi();
        Program.Diag("ctor: fin OK");

        Shown += (_, _) =>
        {
            TopMost = true;
            BringToFront();
            Activate();
            TopMost = false;
            CargarDatosYEscaneo();
        };
    }

    private void ConstruirUi()
    {
        // 1. Sidebar (Izquierda) — blanco con borde negro, tipografía suiza
        _barraFijada = TemaPreferencia.CargarBarraFijada();

        // Solo este espacio participa en el layout de las tablas. En modo automático
        // el menú se despliega por encima, sin redimensionar la página en cada frame.
        _espacioSidebar = new Panel
        {
            Dock = DockStyle.Left,
            Width = _barraFijada ? AnchoBarra : AnchoRiel,
            BackColor = Tema.Papel,
            TabStop = false
        };

        _sidebar = new Panel
        {
            Dock = DockStyle.None,
            Width = _barraFijada ? AnchoBarra : AnchoRiel,
            BackColor = Tema.Papel,
            Padding = new Padding(0, 0, 1, 0)
        };
        // Habilitar doble buffer en el sidebar para evitar parpadeo durante la animación.
        typeof(Panel).GetProperty("DoubleBuffered",
            System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)
            ?.SetValue(_sidebar, true);
        _sidebar.Paint += (_, e) =>
        {
            if (e.Graphics == null) return;
            using var pen = new Pen(Tema.Borde, 1);
            e.Graphics.DrawLine(pen, _sidebar.Width - 1, 0, _sidebar.Width - 1, _sidebar.Height);
        };

        _pnlBrand = new Panel
        {
            Dock = DockStyle.Top,
            Height = 92,
            BackColor = Tema.Papel
        };
        typeof(Panel).GetProperty("DoubleBuffered",
            System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)
            ?.SetValue(_pnlBrand, true);

        _lblBrand = new Label
        {
            Text = "XmlToContpaqi",
            Font = Tema.FB(14F),
            ForeColor = Tema.Tinta,
            AutoSize = true,
            Location = new Point(22, 18),
            UseMnemonic = false
        };

        _lblSubBrand = new Label
        {
            Text = "Pólizas para CONTPAQi®",
            Font = Tema.F(8.5F),
            ForeColor = Tema.Apagado,
            AutoSize = true,
            Location = new Point(23, 46),
            UseMnemonic = false
        };

        // Monograma que sustituye al logotipo cuando la barra está en riel (centrado en 56px)
        _lblMarcaCompacta = new Label
        {
            Text = "X",
            Font = Tema.FB(18F),
            ForeColor = Tema.Tinta,
            TextAlign = ContentAlignment.MiddleCenter,
            Size = new Size(AnchoRiel, 92),
            Location = new Point(0, 0),
            Visible = false,
            UseMnemonic = false
        };

        _btnFijar = new Button
        {
            Text = "\uE842",
            Size = new Size(26, 26),
            Location = new Point(AnchoBarra - 38, 15),
            FlatStyle = FlatStyle.Flat,
            BackColor = Tema.Papel,
            ForeColor = Tema.Apagado,
            Font = Tema.F(12F),
            Cursor = Cursors.Hand,
            TabStop = false,
            Tag = "keep"
        };
        _btnFijar.FlatAppearance.BorderSize = 0;
        _btnFijar.FlatAppearance.MouseOverBackColor = Tema.Superficie;
        _btnFijar.Click += (_, _) => AlternarFijarBarra();

        _tipBarra = new ToolTip();

        var pnlBrandLine = new Panel
        {
            Dock = DockStyle.Bottom,
            Height = 1,
            BackColor = Tema.Borde
        };

        _pnlBrand.Controls.Add(_btnFijar);
        _pnlBrand.Controls.Add(_lblBrand);
        _pnlBrand.Controls.Add(_lblSubBrand);
        _pnlBrand.Controls.Add(pnlBrandLine);
        _pnlBrand.Controls.Add(_lblMarcaCompacta);

        _pnlCliente = new Panel
        {
            Dock = DockStyle.Bottom,
            Height = 136,
            BackColor = Tema.Papel,
            Padding = new Padding(18, 14, 18, 14)
        };
        typeof(Panel).GetProperty("DoubleBuffered",
            System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)
            ?.SetValue(_pnlCliente, true);
        _pnlCliente.Paint += (_, e) =>
        {
            if (e.Graphics == null) return;
            using var pen = new Pen(Tema.Borde, 1);
            e.Graphics.DrawLine(pen, 0, 0, _pnlCliente.Width - 1, 0);
        };
        _lblCliNom = new Label
        {
            Text = SesionCliente.Actual?.Nombre ?? "Sin cliente",
            Font = Tema.FB(10F),
            ForeColor = Tema.Tinta,
            Dock = DockStyle.Top,
            Height = 24,
            AutoEllipsis = true
        };
        _lblCliRfc = new Label
        {
            Text = SesionCliente.Actual?.Rfc ?? "",
            Font = Tema.F(8F),
            ForeColor = Tema.Apagado,
            Dock = DockStyle.Top,
            Height = 18
        };
        _lblCliCarpeta = new Label
        {
            Font = Tema.F(8F),
            ForeColor = Tema.Apagado,
            Dock = DockStyle.Top,
            Height = 22,
            AutoEllipsis = true,
            Cursor = Cursors.Hand
        };
        var tipCarpeta = new ToolTip();
        tipCarpeta.SetToolTip(_lblCliCarpeta, "Clic para abrir la carpeta de la empresa en CONTPAQi");
        _lblCliCarpeta.Click += (_, _) => AbrirCarpetaContpaq();
        var btnCambiar = new Button
        {
            Text = "Cambiar cliente",
            Dock = DockStyle.Bottom,
            Height = 32,
            Cursor = Cursors.Hand,
            Tag = "keep"
        };
        Tema.EstilizarBoton(btnCambiar, primario: false);
        btnCambiar.Click += (_, _) =>
        {
            GuardarTodoEnDb();
            SolicitoCambioCliente = true;
            Close();
        };
        _pnlCliente.Controls.Add(btnCambiar);
        _pnlCliente.Controls.Add(_lblCliCarpeta);
        _pnlCliente.Controls.Add(_lblCliRfc);
        _pnlCliente.Controls.Add(_lblCliNom);

        var pnlNavContainer = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Tema.Papel,
            Padding = new Padding(0, 14, 0, 0)
        };

        var btnNavDashboard = CrearBotonNav("Dashboard & CFDIs", 0, "\uE80F");
        var btnNavPolizas = CrearBotonNav("Generador de Pólizas", 1, "\uE8A5");
        var btnNavCuentas = CrearBotonNav("Mapeo RFC", 2, "\uE77B");
        var btnNavReglas = CrearBotonNav("Reglas de Clasificación", 3, "\uE71C");
        var btnNavConfig = CrearBotonNav("Configuración & Datos", 4, "\uE713");
        var btnNavConta = CrearBotonNav("Contabilizador", 5, "\uE9D5");
        var btnNavCatalogo = CrearBotonNav("Catálogo de Cuentas", 6, "\uE8F1");
        var btnNavAdd = CrearBotonNav("Metadatos ADD", 7, "\uE8EC");

        pnlNavContainer.Controls.Add(btnNavAdd);
        pnlNavContainer.Controls.Add(btnNavCatalogo);
        pnlNavContainer.Controls.Add(btnNavConta);
        pnlNavContainer.Controls.Add(btnNavConfig);
        pnlNavContainer.Controls.Add(btnNavReglas);
        pnlNavContainer.Controls.Add(btnNavCuentas);
        pnlNavContainer.Controls.Add(btnNavPolizas);
        pnlNavContainer.Controls.Add(btnNavDashboard);

        _sidebar.Controls.Add(pnlNavContainer);
        _sidebar.Controls.Add(_pnlCliente);
        _sidebar.Controls.Add(_pnlBrand);

        // 2. Header (Top) — blanco, línea inferior fina
        _header = new Panel
        {
            Dock = DockStyle.Top,
            Height = AltoHeaderCompleto,
            BackColor = Tema.Papel,
            Padding = new Padding(26, 14, 26, 10)
        };
        _header.Paint += (_, e) =>
        {
            if (e.Graphics == null) return;
            using var pen = new Pen(Tema.Borde, 1);
            // Línea horizontal entre título y barra de acciones (solo si la barra está visible)
            if (_pnlHeaderAcciones == null || _pnlHeaderAcciones.Visible)
                e.Graphics.DrawLine(pen, 0, 68, _header.Width - 1, 68);
            // Línea divisoria completa al borde inferior del header
            e.Graphics.DrawLine(pen, 0, _header.Height - 1, _header.Width - 1, _header.Height - 1);
        };

        _lblHeaderTitle = new Label
        {
            Text = "Dashboard & Facturas CFDIs",
            Font = Tema.FB(15F),
            ForeColor = Tema.Tinta,
            AutoSize = false,
            AutoEllipsis = true,
            Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
            Size = new Size(900, 30),
            Location = new Point(26, 14)
        };

        _lblHeaderSub = new Label
        {
            Text = "Resumen de comprobantes XML indexados desde la carpeta local.",
            Font = Tema.F(8.5F),
            ForeColor = Tema.Apagado,
            AutoSize = false,
            AutoEllipsis = true,
            Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
            Size = new Size(900, 22),
            Location = new Point(27, 44)
        };

        _pnlHeaderAcciones = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            Height = 48,
            AutoSize = false,
            WrapContents = false,
            AutoScroll = true,
            FlowDirection = FlowDirection.RightToLeft,
            Padding = new Padding(0, 4, 0, 0)
        };

        _txtSearch = new TextBox
        {
            Width = 230,
            Font = Tema.F(9.5F),
            ForeColor = Tema.Texto,
            PlaceholderText = "Buscar en la tabla…  Ctrl+F",
            AccessibleName = "Buscar en la tabla actual",
            Margin = new Padding(0, 6, 10, 0)
        };
        _txtSearch.TextChanged += (_, _) => FiltrarGridActual();
        _txtSearch.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Escape)
            {
                _txtSearch.Clear();
                e.SuppressKeyPress = true;
            }
        };

        var btnHeaderScan = CrearBotonAccion("Escanear XMLs", Tema.Papel, Tema.Tinta);
        btnHeaderScan.Click += (_, _) => CargarDatosYEscaneo();

        var btnHeaderAuto = CrearBotonAccion("Auto-Conceptos", Tema.Papel, Tema.Tinta);
        btnHeaderAuto.Click += (_, _) => AutoCompletarConceptos();

        var btnHeaderGenerar = CrearBotonAccion("Generar TXT CONTPAQi", Tema.Tinta, Tema.Papel);
        btnHeaderGenerar.Click += (_, _) => GenerarTxtContpaqi();

        _pnlHeaderAcciones.Controls.Add(btnHeaderGenerar);
        _pnlHeaderAcciones.Controls.Add(btnHeaderAuto);
        _pnlHeaderAcciones.Controls.Add(btnHeaderScan);
        _pnlHeaderAcciones.Controls.Add(_txtSearch);

        _header.Controls.Add(_pnlHeaderAcciones);
        _header.Controls.Add(_lblHeaderTitle);
        _header.Controls.Add(_lblHeaderSub);
        _header.Resize += (_, _) =>
        {
            _lblHeaderTitle.Width = Math.Max(100, _header.ClientSize.Width - 52);
            _lblHeaderSub.Width = Math.Max(100, _header.ClientSize.Width - 54);
        };

        // 3. Main TabControl (Ocultando pestañas tradicionales)
        _tabMain = new TabControl
        {
            Dock = DockStyle.Fill,
            SizeMode = TabSizeMode.Fixed,
            ItemSize = new Size(0, 1),
            Appearance = TabAppearance.FlatButtons
        };
        // El borde nativo de TabControl permanece blanco en modo oscuro.
        // Recortar únicamente ese marco deja visible el fondo del formulario.
        _tabMain.SizeChanged += (_, _) =>
        {
            int borde = Math.Max(1, (int)Math.Round(4 * _tabMain.DeviceDpi / 96d));
            if (_tabMain.Width <= borde * 2 || _tabMain.Height <= borde * 2) return;
            var anterior = _tabMain.Region;
            _tabMain.Region = new Region(Rectangle.Inflate(_tabMain.ClientRectangle, -borde, -borde));
            anterior?.Dispose();
        };

        ConstruirTablasData();
        ConstruirGrids();

        Program.Diag("ui: paginas base");
        _tabMain.TabPages.Add(CrearPaginaDashboard());
        _tabMain.TabPages.Add(CrearPaginaPolizas());
        _tabMain.TabPages.Add(CrearPaginaCuentas());
        _tabMain.TabPages.Add(CrearPaginaReglas());
        _tabMain.TabPages.Add(CrearPaginaConfiguracion());
        Program.Diag("ui: PaginaContabilizador");
        _paginaContabilizador = new PaginaContabilizador { EnviarAMetadatos = EnviarUuidsAMetadatos };
        _tabMain.TabPages.Add(_paginaContabilizador);
        Program.Diag("ui: PaginaCatalogo");
        _tabMain.TabPages.Add(new PaginaCatalogo());
        Program.Diag("ui: PaginaAddMetadata");
        _paginaAddMetadata = new PaginaAddMetadata(() => _xmlIndice.Values.ToList());
        _tabMain.TabPages.Add(_paginaAddMetadata);
        Program.Diag("ui: fin");

        // 4. Status Bar
        var statusBar = new StatusStrip
        {
            BackColor = Tema.Papel,
            ForeColor = Tema.Apagado,
            Font = Tema.F(8.5F),
            SizingGrip = false
        };

        _lblStatusText = new ToolStripStatusLabel
        {
            Text = "Base de datos local SQLite activa.",
            Spring = true,
            TextAlign = ContentAlignment.MiddleLeft,
            ForeColor = Tema.Apagado
        };

        _lblDbPath = new ToolStripStatusLabel
        {
            Text = "DB: XmlToContpaqi.db",
            ForeColor = Tema.Tenue
        };

        _lblTema = new ToolStripStatusLabel
        {
            Text = "◐ Modo oscuro",
            ForeColor = Tema.Apagado,
            IsLink = true,
            LinkColor = Tema.Apagado,
            ActiveLinkColor = Tema.Tinta,
            VisitedLinkColor = Tema.Apagado,
            Margin = new Padding(0, 3, 14, 2)
        };
        _lblTema.Click += (_, _) => AlternarModoTema();
        ActualizarBotonTema();

        statusBar.Items.Add(_lblStatusText);
        statusBar.Items.Add(_lblDbPath);
        statusBar.Items.Add(_lblTema);

        Controls.Add(_tabMain);
        Controls.Add(_header);
        Controls.Add(_espacioSidebar);
        Controls.Add(_sidebar);
        Controls.Add(statusBar);
        _espacioSidebar.LocationChanged += (_, _) => AjustarPosicionBarra();
        _espacioSidebar.SizeChanged += (_, _) => AjustarPosicionBarra();
        AjustarPosicionBarra();
        _sidebar.BringToFront();

        Tema.Aplicar(this);

        // Barra lateral auto-ocultable: animación y vigilancia del cursor.
        _tmrAnim = new System.Windows.Forms.Timer { Interval = 15 };
        _tmrAnim.Tick += (_, _) => PasoAnimacionBarra();

        _tmrHover = new System.Windows.Forms.Timer { Interval = 50 };
        _tmrHover.Tick += (_, _) => VigilarCursorBarra();
        _tmrHover.Start();

        RegistrarRatonBarra(_sidebar);

        if (!_barraFijada)
        {
            _anchoObjetivo = AnchoRiel;
            _sidebar.Width = AnchoRiel;
            AplicarModoCompacto(true);
        }
        else
        {
            _anchoObjetivo = AnchoBarra;
            _sidebar.Width = AnchoBarra;
            AplicarModoCompacto(false);
        }
        ActualizarEstadoFijar();

        ActualizarDatosClienteSidebar();
        SeleccionarNavegacion(0);
    }

    /// <summary>Refresca nombre, RFC y empresa de CONTPAQi en la barra lateral.</summary>
    private void ActualizarDatosClienteSidebar()
    {
        var c = SesionCliente.Actual;
        _lblCliNom.Text = c?.Nombre ?? "Sin cliente";
        _lblCliRfc.Text = c?.Rfc ?? "";

        if (c == null || string.IsNullOrWhiteSpace(c.CarpetaContpaq))
        {
            _lblCliCarpeta.Text = "Sin empresa CONTPAQi";
            _lblCliCarpeta.ForeColor = Tema.Tenue;
            return;
        }

        bool existe = Directory.Exists(c.CarpetaContpaq);
        string nombre = Path.GetFileName(c.CarpetaContpaq.TrimEnd(
            Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar));
        _lblCliCarpeta.Text = existe ? $"CONTPAQi · {nombre}" : $"CONTPAQi · {nombre} (no disponible)";
        _lblCliCarpeta.ForeColor = existe ? Tema.Apagado : Tema.Tenue;
    }

    private void ActualizarResumenEmpresaCard() => _actualizarTarjetaEmpresa?.Invoke();

    private void AbrirCarpetaContpaq()
    {
        string carpeta = SesionCliente.CarpetaContpaq;
        if (carpeta.Length == 0 || !Directory.Exists(carpeta))
        {
            MessageBox.Show(this,
                "Este cliente no tiene una carpeta de CONTPAQi disponible.\n\n" +
                "Puedes vincularla en Configuración & Datos o al editar el cliente.",
                "Empresa CONTPAQi", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        try { Process.Start(new ProcessStartInfo("explorer.exe", $"\"{carpeta}\"") { UseShellExecute = true }); }
        catch (Exception ex) { MessageBox.Show(this, ex.Message, "Abrir carpeta", MessageBoxButtons.OK, MessageBoxIcon.Warning); }
    }

    private NavButton CrearBotonNav(string texto, int tabIndex, string? icono = null)
    {
        var btn = new NavButton(texto, icono);
        btn.Click += (_, _) => SeleccionarNavegacion(tabIndex);
        _navButtons.Add(btn);
        return btn;
    }

    // --- Barra lateral auto-ocultable (riel de iconos) ---

    private void AjustarPosicionBarra()
    {
        _sidebar.SetBounds(_espacioSidebar.Left, _espacioSidebar.Top,
            _sidebar.Width, _espacioSidebar.Height);
    }

    private void RegistrarRatonBarra(Control control)
    {
        // MouseEnter del panel no se dispara al entrar directamente sobre un hijo.
        control.MouseEnter += (_, _) =>
        {
            _relojSalidaBarra.Reset();
            if (!_barraFijada && !_noExpandirHastaSalir && ActiveForm == this)
                IniciarAnimacion(AnchoBarra);
        };
        control.MouseDown += (_, _) => _focoBarraTeclado = false;
        foreach (Control hijo in control.Controls) RegistrarRatonBarra(hijo);
    }

    protected override bool ProcessDialogKey(Keys keyData)
    {
        bool resultado = base.ProcessDialogKey(keyData);
        if ((keyData & Keys.KeyCode) == Keys.Tab && _sidebar != null && _tmrAnim != null)
        {
            _focoBarraTeclado = _sidebar.ContainsFocus;
            if (_focoBarraTeclado && !_barraFijada)
            {
                _noExpandirHastaSalir = false;
                IniciarAnimacion(AnchoBarra);
            }
        }
        return resultado;
    }

    /// <summary>Fija o libera la barra (Ctrl+B). La preferencia se guarda por equipo.</summary>
    private void AlternarFijarBarra()
    {
        _barraFijada = !_barraFijada;
        TemaPreferencia.GuardarBarraFijada(_barraFijada);

        _noExpandirHastaSalir = false;
        _relojSalidaBarra.Reset();
        _espacioSidebar.Width = _barraFijada ? AnchoBarra : AnchoRiel;
        ActualizarEstadoFijar();

        if (_barraFijada)
        {
            IniciarAnimacion(AnchoBarra);
        }
        else
        {
            var rect = _sidebar.RectangleToScreen(_sidebar.ClientRectangle);
            if (!rect.Contains(Cursor.Position))
            {
                IniciarAnimacion(AnchoRiel);
            }
        }
    }

    private void ActualizarEstadoFijar()
    {
        if (_btnFijar == null) return;

        // Chincheta rellena = barra fija; contorno = auto-ocultable.
        _btnFijar.Font = Tema.Icono(12F);
        _btnFijar.Text = _barraFijada ? "\uE842" : "\uE840";
        _btnFijar.ForeColor = _barraFijada ? Tema.Tinta : Tema.Apagado;
        _tipBarra?.SetToolTip(_btnFijar, _barraFijada
            ? "Barra fija · clic para auto-ocultar (Ctrl+B)"
            : "Auto-ocultar · clic para fijar (Ctrl+B)");
    }

    private void IniciarAnimacion(int objetivo)
    {
        // Los eventos de los hijos no deben reiniciar la transición ya en curso.
        if (_tmrAnim.Enabled && _anchoObjetivo == objetivo) return;
        _anchoObjetivo = objetivo;
        _relojSalidaBarra.Reset();
        if (_sidebar.Width == objetivo)
        {
            _tmrAnim.Stop();
            _relojBarra.Reset();
            AplicarModoCompacto(objetivo <= AnchoRiel);
            return;
        }

        _anchoInicioBarra = _sidebar.Width;
        _relojBarra.Restart();
        // Si Windows tiene desactivadas las animaciones, respetar esa preferencia.
        if (!SystemInformation.IsMenuAnimationEnabled)
        {
            _sidebar.Width = objetivo;
            _tmrAnim.Stop();
            AplicarModoCompacto(objetivo <= AnchoRiel);
            return;
        }
        _tmrAnim.Start();
    }

    /// <summary>Duración real de 180 ms, independiente del número de ticks recibidos.</summary>
    private void PasoAnimacionBarra()
    {
        if (_cerrando || IsDisposed || _sidebar.IsDisposed)
        {
            _tmrAnim?.Stop();
            return;
        }

        double progreso = Math.Clamp(_relojBarra.Elapsed.TotalMilliseconds / DuracionBarraMs, 0, 1);
        double curva = 1 - Math.Pow(1 - progreso, 3);
        _sidebar.Width = (int)Math.Round(_anchoInicioBarra + (_anchoObjetivo - _anchoInicioBarra) * curva);
        if (progreso >= 1)
        {
            _sidebar.Width = _anchoObjetivo;
            _tmrAnim.Stop();
            _relojBarra.Reset();
            AplicarModoCompacto(_anchoObjetivo <= AnchoRiel);
        }
    }

    /// <summary>
    /// Riel (solo iconos) o barra completa.
    /// </summary>
    private void AplicarModoCompacto(bool compacto)
    {
        if (_compactoAplicado && _navCompacto == compacto) return;

        _compactoAplicado = true;
        _navCompacto = compacto;

        _sidebar.SuspendLayout();
        _lblBrand.Visible = !compacto;
        _lblSubBrand.Visible = !compacto;
        _lblMarcaCompacta.Visible = compacto;
        _btnFijar.Visible = !compacto;
        if (!compacto)
        {
            _btnFijar.Left = _pnlBrand.ClientSize.Width - _btnFijar.Width - 12;
            _btnFijar.BringToFront();
        }
        _pnlCliente.Visible = !compacto;

        foreach (var b in _navButtons)
        {
            b.EstablecerCompacto(compacto);
            _tipBarra?.SetToolTip(b, compacto ? b.TextoLargo : string.Empty);
            if (!compacto) _tipBarra?.Hide(b);
        }
        _sidebar.ResumeLayout(true);
    }

    /// <summary>
    /// Muestreo del cursor: detecta entrada y salida de forma continua y sin trabas.
    /// Si el cursor entra mientras se cerraba, revierte la animación inmediatamente.
    /// </summary>
    private void VigilarCursorBarra()
    {
        if (_cerrando || IsDisposed || _sidebar.IsDisposed)
        {
            _tmrHover?.Stop();
            return;
        }

        if (_barraFijada || !Visible || WindowState == FormWindowState.Minimized)
        {
            _relojSalidaBarra.Reset();
            return;
        }

        // La tolerancia solo mantiene abierto el menú: no lo activa desde la tabla.
        var rect = _sidebar.RectangleToScreen(_sidebar.ClientRectangle);
        if (_anchoObjetivo == AnchoBarra) rect.Width += 8;
        bool dentro = ActiveForm == this && rect.Contains(Cursor.Position);

        if (dentro)
        {
            _relojSalidaBarra.Reset();
            if (!_noExpandirHastaSalir && _anchoObjetivo != AnchoBarra)
            {
                IniciarAnimacion(AnchoBarra);
            }
        }
        else
        {
            _noExpandirHastaSalir = false;

            bool focoTeclado = ActiveForm == this && _focoBarraTeclado && _sidebar.ContainsFocus;
            if (_anchoObjetivo != AnchoRiel && !focoTeclado)
            {
                if (!_relojSalidaBarra.IsRunning) _relojSalidaBarra.Start();
                // Una salida breve o cruzar el borde no invierte la animación.
                if (_relojSalidaBarra.ElapsedMilliseconds >= 220)
                {
                    IniciarAnimacion(AnchoRiel);
                }
            }
            else
            {
                _relojSalidaBarra.Reset();
            }
        }
    }

    internal void IrAPestana(int index) => SeleccionarNavegacion(Math.Clamp(index, 0, _navButtons.Count - 1));

    private void SeleccionarNavegacion(int index)
    {
        _tabMain.SelectedIndex = index;
        for (int i = 0; i < _navButtons.Count; i++)
            _navButtons[i].EstablecerActivo(i == index);

        // Con la barra auto-ocultable, al elegir una sección se retira sola
        if (!_barraFijada)
        {
            _noExpandirHastaSalir = true;
            IniciarAnimacion(AnchoRiel);
            ActiveControl = _tabMain;
        }

        switch (index)
        {
            case 0:
                _lblHeaderTitle.Text = "Dashboard & Facturas CFDIs";
                _lblHeaderSub.Text = "Resumen de comprobantes XML indexados y métricas generales.";
                break;
            case 1:
                _lblHeaderTitle.Text = "Generador de Pólizas CONTPAQi®";
                _lblHeaderSub.Text = "Edita la configuración de las pólizas que serán exportadas al archivo TXT.";
                break;
            case 2:
                _lblHeaderTitle.Text = "Mapeo de Cuentas por RFC";
                _lblHeaderSub.Text = "Asociación permanente de cuentas contables de Ingreso, Gasto, Banco e IVA.";
                break;
            case 3:
                _lblHeaderTitle.Text = "Reglas de Clasificación Automática";
                _lblHeaderSub.Text = "Palabras clave que determinan automáticamente la cuenta de ingreso y el diario de cada póliza.";
                break;
            case 4:
                _lblHeaderTitle.Text = "Configuración y Base de Datos";
                _lblHeaderSub.Text = "Administración de carpetas, importación/exportación de datos e instrucciones.";
                break;
            case 5:
                _lblHeaderTitle.Text = "Contabilizador · Asientos manuales";
                _lblHeaderSub.Text = "Crea asientos personalizados, guárdalos como plantillas y exporta el TXT para CONTPAQi®.";
                break;
            case 6:
                _lblHeaderTitle.Text = "Catálogo de Cuentas";
                _lblHeaderSub.Text = "Cuentas de mayor y subcuentas del cliente activo. Control total al buscar, editar y agregar.";
                break;
            case 7:
                _lblHeaderTitle.Text = "Metadatos del ADD · Referencia y Observaciones";
                _lblHeaderSub.Text = "Escribe ReferenceApp y NotesApp de los XML ya cargados en el ADD, sin F7/F8 manual.";
                break;
        }

        // Las páginas con herramientas propias no necesitan acciones globales ni
        // un buscador que no filtra su contenido.
        bool compacto = index >= 4;
        if (_pnlHeaderAcciones != null)
        {
            _pnlHeaderAcciones.Visible = !compacto;
            _header.Height = compacto ? AltoHeaderCompacto : AltoHeaderCompleto;
            _header.Invalidate();
        }

        FiltrarGridActual();
    }

    private static Button CrearBotonAccion(string texto, Color backColor, Color foreColor)
    {
        // El color de fondo identifica la intención (Tinta = primario) en ambos modos.
        bool primario = backColor.ToArgb() == Tema.Tinta.ToArgb();
        var btn = new Button
        {
            Text = texto,
            AutoSize = true,
            Height = 32,
            FlatStyle = FlatStyle.Flat,
            BackColor = Tema.Papel,
            ForeColor = Tema.Tinta,
            Margin = new Padding(4, 0, 4, 0)
        };
        Tema.EstilizarBoton(btn, primario);
        return btn;
    }

    /// <summary>Alterna el modo claro/oscuro, lo reaplica a todas las ventanas y lo guarda.</summary>
    private void AlternarModoTema()
    {
        Tema.AlternarModo();
        TemaPreferencia.Guardar(Tema.ModoOscuro);
        ActualizarBotonTema();
    }

    private void ActualizarBotonTema()
    {
        if (_lblTema == null) return;

        _lblTema.Text = Tema.ModoOscuro ? "☀ Modo claro" : "◐ Modo oscuro";
        _lblTema.LinkColor = Tema.Apagado;
        _lblTema.VisitedLinkColor = Tema.Apagado;
        _lblTema.ActiveLinkColor = Tema.Tinta;
        _lblTema.ForeColor = Tema.Apagado;
    }

    // --- PÁGINAS ---

    private TabPage CrearPaginaDashboard()
    {
        var page = new TabPage { BackColor = Tema.Superficie, Padding = new Padding(24) };

        // Card Container Top
        var pnlKpis = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            Height = 112,
            ColumnCount = 4,
            RowCount = 1,
            Margin = new Padding(0, 0, 0, 18)
        };
        pnlKpis.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
        pnlKpis.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
        pnlKpis.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
        pnlKpis.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));

        _lblKpiTotalXmls = CrearCardKpi(pnlKpis, 0, "CFDIs Indexados", "0 XMLs", Tema.Tinta);
        _lblKpiMontoTotal = CrearCardKpi(pnlKpis, 1, "Monto Total Facturado", "$0.00 MXN", Tema.Tinta);
        _lblKpiPolizasListas = CrearCardKpi(pnlKpis, 2, "Pólizas Listas", "0 Pólizas", Tema.Tinta);
        _lblKpiRfcsCount = CrearCardKpi(pnlKpis, 3, "RFCs en Catálogo", "0 Registros", Tema.Tinta);

        var pnlFolder = new Panel
        {
            Dock = DockStyle.Top,
            Height = 56,
            BackColor = Tema.Papel,
            Margin = new Padding(0),
            Padding = new Padding(16, 8, 16, 8)
        };
        Tema.EstilizarTarjeta(pnlFolder);

        var lblFolderTit = new Label
        {
            Text = "CARPETA XMLS",
            Font = Tema.FB(8F),
            ForeColor = Tema.Apagado,
            Location = new Point(18, 22),
            AutoSize = true
        };

        _txtDashboardXmlPath = new TextBox
        {
            Location = new Point(140, 17),
            Width = 500,
            ReadOnly = true,
            BackColor = Tema.Papel,
            BorderStyle = BorderStyle.FixedSingle,
            Font = Tema.F(9F)
        };

        var btnFolderBrowse = CrearBotonAccion("Seleccionar carpeta", Tema.Papel, Tema.Tinta);
        btnFolderBrowse.Location = new Point(652, 13);
        btnFolderBrowse.Click += (_, _) =>
        {
            using var dlg = new FolderBrowserDialog { SelectedPath = AppPaths.CarpetaXml, Description = "Selecciona la carpeta donde se leerán los archivos CFDI (.xml)" };
            if (dlg.ShowDialog(this) == DialogResult.OK)
            {
                AppPaths.EstablecerCarpeta(dlg.SelectedPath);
                DbService.GuardarConfig("CarpetaXml", dlg.SelectedPath);
                _txtDashboardXmlPath.Text = dlg.SelectedPath;
                CargarDatosYEscaneo();
            }
        };

        pnlFolder.Controls.Add(lblFolderTit);
        pnlFolder.Controls.Add(_txtDashboardXmlPath);
        pnlFolder.Controls.Add(btnFolderBrowse);
        void AjustarCarpeta()
        {
            btnFolderBrowse.Left = pnlFolder.ClientSize.Width - btnFolderBrowse.Width - 16;
            _txtDashboardXmlPath.Width = Math.Max(100, btnFolderBrowse.Left - _txtDashboardXmlPath.Left - 12);
        }
        pnlFolder.Resize += (_, _) => AjustarCarpeta();
        btnFolderBrowse.SizeChanged += (_, _) => AjustarCarpeta();

        var pnlGridHost = new Panel { Dock = DockStyle.Fill, Padding = new Padding(0, 18, 0, 0) };
        pnlGridHost.Controls.Add(_gridXmls);

        page.Controls.Add(pnlGridHost);
        page.Controls.Add(pnlFolder);
        page.Controls.Add(pnlKpis);
        return page;
    }

    private static Label CrearCardKpi(TableLayoutPanel parent, int col, string titulo, string valorInicial, Color accentColor)
    {
        var card = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Tema.Papel,
            Margin = new Padding(0, 0, col == 3 ? 0 : 12, 16),
            Padding = new Padding(16, 12, 16, 10)
        };
        Tema.EstilizarTarjeta(card);

        var lblTit = new Label
        {
            Text = titulo,
            Font = Tema.F(9F),
            ForeColor = Tema.Apagado,
            Dock = DockStyle.Top,
            Height = 24,
            AutoEllipsis = true
        };

        var lblVal = new Label
        {
            Text = valorInicial,
            Font = Tema.FB(col == 1 ? 14F : 18F),
            ForeColor = col == 0 ? Tema.Acento : Tema.Tinta,
            Dock = DockStyle.Fill,
            AutoEllipsis = true,
            TextAlign = ContentAlignment.MiddleLeft
        };

        card.Controls.Add(lblVal);
        card.Controls.Add(lblTit);
        var tipValor = new ToolTip();
        lblVal.TextChanged += (_, _) => tipValor.SetToolTip(lblVal, lblVal.Text);
        tipValor.SetToolTip(lblVal, valorInicial);
        card.Disposed += (_, _) => tipValor.Dispose();

        parent.Controls.Add(card, col, 0);
        return lblVal;
    }

    private TabPage CrearPaginaPolizas()
    {
        var page = new TabPage { BackColor = Tema.Superficie, Padding = new Padding(24) };

        var pnlBar = new Panel
        {
            Dock = DockStyle.Top,
            Height = 46,
            BackColor = Tema.Superficie
        };

        var pnlBarIzq = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            Padding = new Padding(0, 4, 0, 0),
            BackColor = Tema.Superficie
        };

        var btnAdd = CrearBotonAccion("Agregar Póliza", Tema.Papel, Tema.Tinta);
        btnAdd.Click += (_, _) =>
        {
            _dtPolizas.Rows.Add("", 0, DateTime.Today.ToString("dd/MM/yyyy"), (_dtPolizas.Rows.Count + 1).ToString(), "", 0, "", "", "", "", "", "", "", "", "");
            GuardarTodoEnDb();
        };

        var btnImportarSeries = CrearBotonAccion("Importar Series", Tema.Papel, Tema.Tinta);
        btnImportarSeries.Click += (_, _) => MostrarDialogoImportarSeries();

        var btnAuto = CrearBotonAccion("Auto-completar", Tema.Papel, Tema.Tinta);
        btnAuto.Click += (_, _) => AutoCompletarConceptos();

        var btnDel = CrearBotonAccion("Eliminar", Tema.Papel, Tema.Tinta);
        btnDel.Click += (_, _) =>
        {
            if (_gridPolizas.CurrentRow != null && !_gridPolizas.CurrentRow.IsNewRow)
            {
                string sf = _gridPolizas.CurrentRow.Cells["SerieFolio"].Value?.ToString() ?? "";
                _gridPolizas.Rows.Remove(_gridPolizas.CurrentRow);
                if (!string.IsNullOrEmpty(sf)) DbService.EliminarPoliza(sf);
                RefrescarCalculadosYMetricas();
            }
        };

        var btnSync = CrearBotonAccion("Sincronizar XMLs", Tema.Papel, Tema.Tinta);
        btnSync.Click += (_, _) => SincronizarPolizasDesdeXmls();

        // Control Global de Tipo de Póliza
        var pnlTipo = new Panel { AutoSize = true, Height = 36, Margin = new Padding(4, 2, 10, 2) };
        var lblTipo = new Label
        {
            Text = "TIPO GLOBAL",
            Font = Tema.FB(8F),
            ForeColor = Tema.Apagado,
            AutoSize = true,
            Location = new Point(0, 11)
        };
        _cmbTipoGlobal = new ComboBox
        {
            DropDownStyle = ComboBoxStyle.DropDownList,
            Font = Tema.F(9F),
            Width = 130,
            Location = new Point(92, 6),
            FlatStyle = FlatStyle.Flat
        };
        _cmbTipoGlobal.Items.AddRange(new object[] { "1 · Ingreso", "2 · Egreso", "3 · Diario" });
        _cmbTipoGlobal.SelectedIndex = (_tipoPolGlobal is >= 1 and <= 3) ? _tipoPolGlobal - 1 : 0;
        _cmbTipoGlobal.SelectedIndexChanged += (_, _) =>
        {
            _tipoPolGlobal = _cmbTipoGlobal.SelectedIndex + 1;
            DbService.GuardarTipoPolGlobal(_tipoPolGlobal);
            RefrescarCalculadosYMetricas();
        };
        pnlTipo.Controls.Add(lblTipo);
        pnlTipo.Controls.Add(_cmbTipoGlobal);

        pnlBarIzq.Controls.Add(btnAdd);
        pnlBarIzq.Controls.Add(btnImportarSeries);
        pnlBarIzq.Controls.Add(btnAuto);
        pnlBarIzq.Controls.Add(btnSync);
        pnlBarIzq.Controls.Add(btnDel);

        var pnlBarDer = new FlowLayoutPanel
        {
            Dock = DockStyle.Right,
            AutoSize = true,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            Padding = new Padding(0, 4, 0, 0),
            BackColor = Tema.Superficie
        };
        pnlBarDer.Controls.Add(pnlTipo);

        pnlBar.Controls.Add(pnlBarIzq);
        pnlBar.Controls.Add(pnlBarDer);

        var pnlConceptoBanner = new Panel
        {
            Dock = DockStyle.Top,
            Height = 80,
            BackColor = Tema.Papel,
            Padding = new Padding(18, 8, 18, 10),
            Margin = new Padding(0, 0, 0, 8)
        };
        Tema.EstilizarTarjeta(pnlConceptoBanner);

        _lblPolizaConceptoHeader = new Label
        {
            Text = "CONCEPTO DEL MOVIMIENTO (EXTRAÍDO DEL CFDI XML SELECCIONADO)",
            Font = Tema.FB(8F),
            ForeColor = Tema.Apagado,
            Dock = DockStyle.Top,
            Height = 20,
            AutoSize = false
        };

        _txtPolizaConceptoMov = new TextBox
        {
            Dock = DockStyle.Fill,
            Font = Tema.F(9.5F),
            BackColor = Tema.Papel,
            ForeColor = Tema.Texto,
            BorderStyle = BorderStyle.FixedSingle,
            Multiline = true,
            ScrollBars = ScrollBars.Vertical
        };

        _txtPolizaConceptoMov.TextChanged += (_, _) =>
        {
            if (_suspendido) return;
            if (_gridPolizas.CurrentRow != null && !_gridPolizas.CurrentRow.IsNewRow)
            {
                var drv = _gridPolizas.CurrentRow.DataBoundItem as DataRowView;
                if (drv != null && drv["ConceptoMov"]?.ToString() != _txtPolizaConceptoMov.Text)
                {
                    drv["ConceptoMov"] = _txtPolizaConceptoMov.Text;
                    GuardarTodoEnDb();
                }
            }
        };

        pnlConceptoBanner.Controls.Add(_txtPolizaConceptoMov);
        pnlConceptoBanner.Controls.Add(_lblPolizaConceptoHeader);

        page.Controls.Add(_gridPolizas);
        page.Controls.Add(new Panel { Dock = DockStyle.Top, Height = 8 });
        page.Controls.Add(pnlConceptoBanner);
        page.Controls.Add(pnlBar);
        return page;
    }

    private TabPage CrearPaginaCuentas()
    {
        var page = new TabPage { BackColor = Tema.Superficie, Padding = new Padding(24) };

        var pnlBar = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 42, FlowDirection = FlowDirection.LeftToRight };
        var btnAdd = CrearBotonAccion("Nuevo RFC", Tema.Papel, Tema.Tinta);
        btnAdd.Click += (_, _) => _dtCuentas.Rows.Add("NUEVO_RFC", "", "", "", "", "", "");

        var btnImp = CrearBotonAccion("Importar CSV", Tema.Papel, Tema.Tinta);
        btnImp.Click += (_, _) => ImportarCsvCuentas();

        var btnCat = CrearBotonAccion("Importar catálogo CONTPAQi", Tema.Papel, Tema.Tinta);
        btnCat.Click += (_, _) => AbrirImportarCatalogo();

        var btnExp = CrearBotonAccion("Exportar CSV", Tema.Papel, Tema.Tinta);
        btnExp.Click += (_, _) => AppService.GuardarCuentas(AppPaths.ArchivoCuentasCsv, LeerCuentas());

        var btnDel = CrearBotonAccion("Eliminar RFC", Tema.Papel, Tema.Tinta);
        btnDel.Click += (_, _) =>
        {
            if (_gridCuentas.CurrentRow != null && !_gridCuentas.CurrentRow.IsNewRow)
            {
                string rfc = _gridCuentas.CurrentRow.Cells["RFC"].Value?.ToString() ?? "";
                _gridCuentas.Rows.Remove(_gridCuentas.CurrentRow);
                if (!string.IsNullOrEmpty(rfc)) DbService.EliminarCuenta(rfc);
                GuardarTodoEnDb();
            }
        };

        pnlBar.Controls.Add(btnAdd);
        pnlBar.Controls.Add(btnImp);
        pnlBar.Controls.Add(btnCat);
        pnlBar.Controls.Add(btnExp);
        pnlBar.Controls.Add(btnDel);

        page.Controls.Add(_gridCuentas);
        page.Controls.Add(pnlBar);
        return page;
    }

    private TabPage CrearPaginaReglas()
    {
        var page = new TabPage { BackColor = Tema.Superficie, Padding = new Padding(24) };

        var pnlBar = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 42, FlowDirection = FlowDirection.LeftToRight };
        var btnAdd = CrearBotonAccion("Nueva Regla", Tema.Papel, Tema.Tinta);
        btnAdd.Click += (_, _) =>
        {
            int maxOrden = 0;
            foreach (DataRow r in _dtReglas.Rows)
            {
                if (r.RowState != DataRowState.Deleted && int.TryParse(r["Orden"]?.ToString(), out int o))
                    maxOrden = Math.Max(maxOrden, o);
            }
            _dtReglas.Rows.Add(0, "PALABRA", "400-0001", "CONCEPTO", "", "", maxOrden + 1);
        };

        var btnSave = CrearBotonAccion("Guardar Reglas", Tema.Tinta, Tema.Papel);
        btnSave.Font = Tema.FB(9.5F);
        btnSave.Click += (_, _) =>
        {
            try
            {
                _gridReglas.EndEdit();
                BindingContext![_dtReglas].EndCurrentEdit();

                bool hayReglas = _dtReglas.Rows.Cast<DataRow>().Any(r =>
                    r.RowState != DataRowState.Deleted &&
                    (r["PalabrasClave"]?.ToString() ?? "").Trim().Length > 0);

                if (!hayReglas)
                {
                    MessageBox.Show(this, "No hay reglas para guardar. Captura al menos una regla con palabras clave.", "Guardar Reglas", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                GuardarReglasDesdeGrid();
                ActualizarSimuladorReglas();
                _lblStatusText.Text = $"Reglas guardadas: {_reglas.Count} regla(s) almacenadas en la base de datos.";
                MessageBox.Show(this,
                    $"Se guardaron {_reglas.Count} regla(s) correctamente.\n\nEl algoritmo de scoring evaluará estas reglas para clasificar automáticamente las pólizas.",
                    "Reglas guardadas", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, $"Error al guardar reglas:\n{ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        };

        var btnImp = CrearBotonAccion("Importar CSV", Tema.Papel, Tema.Tinta);
        btnImp.Click += (_, _) => { ImportarCsvReglas(); ActualizarSimuladorReglas(); };

        var btnExp = CrearBotonAccion("Exportar CSV", Tema.Papel, Tema.Tinta);
        btnExp.Click += (_, _) => AppService.GuardarReglas(AppPaths.ArchivoReglasCsv, LeerReglas());

        var btnDel = CrearBotonAccion("Eliminar Regla", Tema.Papel, Tema.Tinta);
        btnDel.Click += (_, _) =>
        {
            if (_gridReglas.CurrentRow != null && !_gridReglas.CurrentRow.IsNewRow)
            {
                if (int.TryParse(_gridReglas.CurrentRow.Cells["Id"].Value?.ToString(), out int id) && id > 0)
                    DbService.EliminarRegla(id);
                _gridReglas.Rows.Remove(_gridReglas.CurrentRow);
                GuardarTodoEnDb();
                ActualizarSimuladorReglas();
            }
        };

        pnlBar.Controls.Add(btnAdd);
        pnlBar.Controls.Add(btnSave);
        pnlBar.Controls.Add(btnImp);
        pnlBar.Controls.Add(btnExp);
        pnlBar.Controls.Add(btnDel);

        // --- PANEL DEL SIMULADOR / PROBADOR DE REGLAS ---
        var pnlTester = new Panel
        {
            Dock = DockStyle.Top,
            Height = 158,
            BackColor = Tema.Papel,
            Padding = new Padding(18, 12, 18, 12),
            Margin = new Padding(0, 0, 0, 10)
        };
        Tema.EstilizarTarjeta(pnlTester);

        var lblTesterTitle = new Label
        {
            Text = "PROBADOR & SIMULADOR DE REGLAS EN TIEMPO REAL",
            Font = Tema.FB(8.5F),
            ForeColor = Tema.Apagado,
            Dock = DockStyle.Top,
            Height = 22
        };

        var splitTester = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            Padding = new Padding(0, 4, 0, 0)
        };
        splitTester.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 44F));
        splitTester.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 56F));

        // Columna Izquierda: Input de prueba
        var pnlInputHost = new Panel { Dock = DockStyle.Fill, Padding = new Padding(0, 0, 8, 0) };
        var lblInputPrompt = new Label
        {
            Text = "Pega o escribe la descripción de un CFDI XML:",
            Font = Tema.F(8.5F),
            ForeColor = Tema.Apagado,
            Dock = DockStyle.Top,
            Height = 18
        };
        _txtSimuladorConcepto = new TextBox
        {
            Dock = DockStyle.Fill,
            Multiline = true,
            ScrollBars = ScrollBars.Vertical,
            Font = Tema.F(9.5F),
            BackColor = Tema.Papel,
            ForeColor = Tema.Texto,
            BorderStyle = BorderStyle.FixedSingle,
            PlaceholderText = "Ej: CURSO INTEGRACION DEL SBC: CASOS PRACTICOS ESPECIALES, CUOTA NORMAL, ASOCIADA DE OTRA FEDERADA..."
        };
        _txtSimuladorConcepto.TextChanged += (_, _) => ActualizarSimuladorReglas();
        pnlInputHost.Controls.Add(_txtSimuladorConcepto);
        pnlInputHost.Controls.Add(lblInputPrompt);

        // Columna Derecha: Card de Resultado
        _cardSimuladorResultado = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Tema.Papel,
            Padding = new Padding(14, 10, 14, 10)
        };
        Tema.EstilizarTarjeta(_cardSimuladorResultado);

        _lblSimuladorGanador = new Label
        {
            Text = "Escribe un concepto a la izquierda para simular el matching.",
            Font = Tema.FB(9.5F),
            ForeColor = Tema.Apagado,
            Dock = DockStyle.Top,
            Height = 22,
            AutoEllipsis = true
        };

        _lblSimuladorDetalle = new Label
        {
            Text = "El algoritmo de scoring evaluará todas las reglas y mostrará la ganadora y competidoras.",
            Font = Tema.F(8.5F),
            ForeColor = Tema.Apagado,
            Dock = DockStyle.Top,
            Height = 20,
            AutoEllipsis = true
        };

        _pnlSimuladorKeywords = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            Height = 26,
            FlowDirection = FlowDirection.LeftToRight,
            AutoScroll = false,
            WrapContents = false,
            Padding = new Padding(0, 1, 0, 1)
        };

        _lblSimuladorRunnerUps = new Label
        {
            Text = "",
            Font = Tema.FI(8F),
            ForeColor = Tema.Apagado,
            Dock = DockStyle.Fill,
            AutoEllipsis = true
        };

        _cardSimuladorResultado.Controls.Add(_lblSimuladorRunnerUps);
        _cardSimuladorResultado.Controls.Add(_pnlSimuladorKeywords);
        _cardSimuladorResultado.Controls.Add(_lblSimuladorDetalle);
        _cardSimuladorResultado.Controls.Add(_lblSimuladorGanador);

        splitTester.Controls.Add(pnlInputHost, 0, 0);
        splitTester.Controls.Add(_cardSimuladorResultado, 1, 0);

        pnlTester.Controls.Add(splitTester);
        pnlTester.Controls.Add(lblTesterTitle);

        page.Controls.Add(_gridReglas);
        page.Controls.Add(new Panel { Dock = DockStyle.Top, Height = 10 });
        page.Controls.Add(pnlTester);
        page.Controls.Add(pnlBar);
        return page;
    }

    private TabPage CrearPaginaConfiguracion()
    {
        var page = new TabPage { BackColor = Tema.Superficie, Padding = new Padding(24) };

        var columnas = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            BackColor = Tema.Superficie
        };
        columnas.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
        columnas.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));

        var colIzq = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoScroll = true,
            FlowDirection = FlowDirection.TopDown,
            WrapContents = false,
            Padding = new Padding(0, 0, 12, 0),
            BackColor = Tema.Superficie
        };

        var colDer = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoScroll = true,
            FlowDirection = FlowDirection.TopDown,
            WrapContents = false,
            Padding = new Padding(12, 0, 0, 0),
            BackColor = Tema.Superficie
        };

        // Group 1: Carpeta XMLs
        var pnlXml = CrearPanelCard("Carpeta con Archivos CFDI (.xml)", 470, 110);
        var txtPathXml = new TextBox
        {
            Text = AppPaths.CarpetaXml,
            Width = 300,
            Location = new Point(22, 52),
            ReadOnly = true
        };
        var btnExaXml = CrearBotonAccion("Examinar...", Tema.Papel, Tema.Tinta);
        btnExaXml.Location = new Point(332, 49);
        btnExaXml.Click += (_, _) =>
        {
            using var dlg = new FolderBrowserDialog { SelectedPath = AppPaths.CarpetaXml };
            if (dlg.ShowDialog(this) == DialogResult.OK)
            {
                AppPaths.EstablecerCarpeta(dlg.SelectedPath);
                DbService.GuardarConfig("CarpetaXml", dlg.SelectedPath);
                txtPathXml.Text = dlg.SelectedPath;
                CargarDatosYEscaneo();
            }
        };
        pnlXml.Controls.Add(txtPathXml);
        pnlXml.Controls.Add(btnExaXml);

        // Group 2: Base de Datos Interna
        var pnlDb = CrearPanelCard("Base de Datos Interna SQLite", 470, 140);
        var lblDbInfo = new Label
        {
            Text = "Los datos de cuentas, reglas y pólizas están almacenados internamente en la base de datos de la aplicación.",
            Location = new Point(22, 46),
            Size = new Size(426, 38),
            ForeColor = Tema.Apagado
        };
        var btnReImp = CrearBotonAccion("Re-importar desde CSVs locales", Tema.Papel, Tema.Tinta);
        btnReImp.Location = new Point(22, 90);
        btnReImp.Click += (_, _) =>
        {
            DbService.InicializarBaseDatos();
            CargarDatosYEscaneo();
            MessageBox.Show(this, "Datos re-importados desde archivos CSV si existían.", "Éxito", MessageBoxButtons.OK, MessageBoxIcon.Information);
        };
        pnlDb.Controls.Add(lblDbInfo);
        pnlDb.Controls.Add(btnReImp);

        // Group: Origen de los XML del Visor (carpeta del proyecto o empresa del ADD)
        var pnlOrigenVisor = CrearPanelCard("Origen de los XML del Visor", 470, 196);
        pnlOrigenVisor.Controls.Add(new Label
        {
            Text = "Elige de dónde toma los comprobantes el Visor XML: la carpeta del proyecto o una empresa del ADD.",
            Location = new Point(22, 44),
            Size = new Size(426, 34),
            ForeColor = Tema.Apagado,
            Font = Tema.F(8.5F)
        });

        var cmbOrigenVisor = new ComboBox
        {
            Location = new Point(22, 84),
            Width = 300,
            DropDownStyle = ComboBoxStyle.DropDownList,
            Font = Tema.F(9F)
        };

        var btnFavoritasAdd = CrearBotonAccion("Favoritas…", Tema.Papel, Tema.Tinta);
        btnFavoritasAdd.Location = new Point(330, 82);

        var lblOrigenVisorInfo = new Label
        {
            Text = "",
            Location = new Point(22, 120),
            Size = new Size(426, 40),
            ForeColor = Tema.Apagado,
            Font = Tema.F(8F)
        };

        void LlenarOrigenVisor(IReadOnlyList<AddEmpresa> empresas, string actual, bool sinFavoritas)
        {
            cmbOrigenVisor.SelectedIndexChanged -= OrigenVisorCambiado;
            cmbOrigenVisor.BeginUpdate();
            try
            {
                cmbOrigenVisor.Items.Clear();
                cmbOrigenVisor.Items.Add(new OrigenVisorItem
                {
                    Guid = "",
                    Texto = "Carpeta del proyecto"
                });

                foreach (var emp in empresas.OrderBy(e => e.Nombre, StringComparer.OrdinalIgnoreCase))
                {
                    cmbOrigenVisor.Items.Add(new OrigenVisorItem
                    {
                        Guid = emp.Guid,
                        Texto = string.IsNullOrWhiteSpace(emp.Rfc) ? emp.Nombre : $"{emp.Nombre} · {emp.Rfc}"
                    });
                }

                int idx = 0;
                for (int i = 0; i < cmbOrigenVisor.Items.Count; i++)
                {
                    if (cmbOrigenVisor.Items[i] is OrigenVisorItem it &&
                        it.Guid.Equals(actual, StringComparison.OrdinalIgnoreCase))
                    { idx = i; break; }
                }
                cmbOrigenVisor.SelectedIndex = idx;
            }
            finally
            {
                cmbOrigenVisor.EndUpdate();
                cmbOrigenVisor.SelectedIndexChanged += OrigenVisorCambiado;
            }

            lblOrigenVisorInfo.Text = sinFavoritas
                ? "Sin favoritas: se listan todas las empresas del ADD. Usa «Favoritas…» para dejar solo las que usas."
                : "Solo se listan las empresas marcadas como favoritas.";
        }

        void RefrescarOrigenVisor()
        {
            string actual = VisorOrigenConfig.Origen;
            var favoritas = VisorOrigenConfig.Favoritas;

            LlenarOrigenVisor(favoritas, actual, favoritas.Count == 0);

            if (favoritas.Count == 0)
                _ = CargarOrigenVisorAddAsync(actual);
        }

        async Task CargarOrigenVisorAddAsync(string actual)
        {
            try
            {
                var empresas = await VisorOrigenConfig.CatalogoAddAsync();
                if (IsDisposed) return;

                // Si mientras tanto se marcaron favoritas, esa lista manda.
                if (VisorOrigenConfig.Favoritas.Count > 0) return;

                if (empresas.Count == 0)
                {
                    lblOrigenVisorInfo.Text = "El ADD no devolvió empresas con documentos.";
                    return;
                }

                LlenarOrigenVisor(empresas, actual, true);
            }
            catch (Exception ex)
            {
                if (!IsDisposed)
                    lblOrigenVisorInfo.Text = "No se pudieron leer las empresas del ADD: " + ex.Message;
            }
        }

        void OrigenVisorCambiado(object? sender, EventArgs e)
        {
            if (cmbOrigenVisor.SelectedItem is not OrigenVisorItem item) return;
            VisorOrigenConfig.GuardarOrigen(item.Guid.Length == 0
                ? VisorOrigenConfig.OrigenCarpeta
                : item.Guid);
            _lblStatusText.Text = item.Guid.Length == 0
                ? "Visor XML: usará la carpeta del proyecto."
                : $"Visor XML: usará la empresa del ADD {item.Texto}.";
        }

        btnFavoritasAdd.Click += (_, _) =>
        {
            using var favoritas = new EmpresasFavoritasForm();
            favoritas.ShowDialog(this);
            RefrescarOrigenVisor();
        };

        RefrescarOrigenVisor();

        pnlOrigenVisor.Controls.Add(cmbOrigenVisor);
        pnlOrigenVisor.Controls.Add(btnFavoritasAdd);
        pnlOrigenVisor.Controls.Add(lblOrigenVisorInfo);

        // Group 3: Modalidad de Registro Multi-Concepto
        var pnlModo = CrearPanelCard("Facturas con Varios Conceptos / Movimientos", 470, 208);
        var lblModoDesc = new Label
        {
            Text = "Define cómo se estructurarán los movimientos contables cuando un XML contenga 2 o más conceptos:",
            Location = new Point(22, 44),
            Size = new Size(426, 34),
            ForeColor = Tema.Grafito,
            Font = Tema.FB(8.5F)
        };

        var rdoModo1 = new RadioButton
        {
            Text = "Opción 1: Cargo global a Cta. Banco por el total del CFDI\n             Abono a Cta. Ingreso por cada concepto (Mov. 1, 2, ...)",
            Location = new Point(22, 82),
            Size = new Size(426, 42),
            Checked = _modoMultiConcepto == 1,
            Font = Tema.F(8.5F)
        };

        var rdoModo2 = new RadioButton
        {
            Text = "Opción 2: Cargo a Banco y Abono a Ingreso en parejas por concepto\n             (Cargo Mov 1 - Abono Mov 1, Cargo Mov 2 - Abono Mov 2)",
            Location = new Point(22, 132),
            Size = new Size(426, 42),
            Checked = _modoMultiConcepto == 2,
            Font = Tema.F(8.5F)
        };

        rdoModo1.CheckedChanged += (_, _) =>
        {
            if (rdoModo1.Checked)
            {
                _modoMultiConcepto = 1;
                DbService.GuardarModoMultiConcepto(1);
            }
        };

        rdoModo2.CheckedChanged += (_, _) =>
        {
            if (rdoModo2.Checked)
            {
                _modoMultiConcepto = 2;
                DbService.GuardarModoMultiConcepto(2);
            }
        };

        pnlModo.Controls.Add(lblModoDesc);
        pnlModo.Controls.Add(rdoModo1);
        pnlModo.Controls.Add(rdoModo2);

        // Group 4: Historial de Exportaciones (Detector de Duplicados)
        var pnlHistorial = CrearPanelCard("Historial de Exportaciones (Duplicados)", 470, 140);
        int totalHistorial = DbService.ObtenerHistorialExportaciones().Count;
        var lblHistorialInfo = new Label
        {
            Text = $"Se tienen {totalHistorial} comprobante(s) UUID registrados en el historial para prevenir duplicados en CONTPAQi®.",
            Location = new Point(22, 46),
            Size = new Size(426, 38),
            ForeColor = Tema.Apagado
        };
        var btnLimpiarHist = CrearBotonAccion("Limpiar Historial de Exportaciones", Tema.Papel, Tema.Tinta);
        btnLimpiarHist.Location = new Point(22, 90);
        btnLimpiarHist.Click += (_, _) =>
        {
            var r = MessageBox.Show(this,
                "¿Estás seguro de que deseas limpiar el historial de exportaciones?\n\nAl limpiarlo, el sistema no recordará qué facturas ya fueron exportadas anteriormente.",
                "Limpiar Historial", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            if (r == DialogResult.Yes)
            {
                DbService.LimpiarHistorialExportaciones();
                _mapaHistorialExportaciones.Clear();
                CargarDatosYEscaneo();
                MessageBox.Show(this, "Historial de exportaciones limpiado correctamente.", "Historial Limpiado", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        };
        pnlHistorial.Controls.Add(lblHistorialInfo);
        pnlHistorial.Controls.Add(btnLimpiarHist);

        // Group 5: Guía de Importación CONTPAQi
        var pnlGuia = CrearPanelCard("Instrucciones de Importación en CONTPAQi®", 470, 210);
        var lblGuia = new Label
        {
            Text = "1. Abre CONTPAQi® Contabilidad y selecciona tu empresa.\n" +
                   "2. Ve al menú: Pólizas  >  Cargar Pólizas.\n" +
                   "3. En 'Datos de Entrada': selecciona el archivo 'polizas_importar.txt'.\n" +
                   "4. En 'Configuración de Datos': elige la plantilla estándar 'CT_EST_Poliza_NG.xls'.\n" +
                   "5. Haz clic en 'Cargar' y revisa la bitácora resultante.",
            Location = new Point(22, 46),
            Size = new Size(426, 140),
            Font = Tema.F(8.5F),
            ForeColor = Tema.Texto
        };
        pnlGuia.Controls.Add(lblGuia);

        colIzq.Controls.Add(pnlXml);
        colIzq.Controls.Add(pnlDb);
        colIzq.Controls.Add(pnlHistorial);

        // Group 0: Empresa de CONTPAQi vinculada al cliente actual
        var pnlEmpresa = CrearPanelCard("Empresa de CONTPAQi vinculada", 470, 196);

        var lblEmpNombre = new Label
        {
            Location = new Point(22, 42),
            Size = new Size(426, 22),
            Font = Tema.FB(10F),
            ForeColor = Tema.Tinta,
            AutoEllipsis = true
        };
        var lblEmpCarpeta = new Label
        {
            Location = new Point(22, 66),
            Size = new Size(426, 40),
            ForeColor = Tema.Apagado,
            AutoEllipsis = true
        };
        var btnVincular = CrearBotonAccion("Vincular / cambiar…", Tema.Papel, Tema.Tinta);
        btnVincular.Location = new Point(22, 116);
        btnVincular.Click += (_, _) =>
        {
            if (SesionCliente.Actual == null) return;
            using var f = new EditarClienteForm(SesionCliente.Actual);
            if (f.ShowDialog(this) != DialogResult.OK) return;
            ActualizarDatosClienteSidebar();
            ActualizarResumenEmpresaCard();
            _lblStatusText.Text = string.IsNullOrWhiteSpace(SesionCliente.CarpetaContpaq)
                ? "El cliente quedó sin empresa de CONTPAQi vinculada."
                : $"Empresa de CONTPAQi vinculada: {SesionCliente.CarpetaContpaq}";
        };
        var btnAbrirEmpresa = CrearBotonAccion("Abrir carpeta", Tema.Papel, Tema.Tinta);
        btnAbrirEmpresa.Location = new Point(176, 116);
        btnAbrirEmpresa.Click += (_, _) => AbrirCarpetaContpaq();
        var btnDetectar = CrearBotonAccion("Detectar empresas…", Tema.Papel, Tema.Tinta);
        btnDetectar.Location = new Point(290, 116);
        btnDetectar.Click += (_, _) =>
        {
            using var f = new EmpresasContpaqForm();
            if (f.ShowDialog(this) != DialogResult.OK) return;
            ActualizarResumenEmpresaCard();
            _lblStatusText.Text = $"{f.ClientesCreados} empresa(s) de CONTPAQi importada(s). " +
                                  "Vincúlalas a un cliente desde «Vincular / cambiar…».";
        };

        pnlEmpresa.Controls.Add(lblEmpNombre);
        pnlEmpresa.Controls.Add(lblEmpCarpeta);
        pnlEmpresa.Controls.Add(btnVincular);
        pnlEmpresa.Controls.Add(btnAbrirEmpresa);
        pnlEmpresa.Controls.Add(btnDetectar);

        // Refresca las etiquetas de la tarjeta con el cliente actual.
        void RefrescarEmpresaContpaq()
        {
            var c = SesionCliente.Actual;
            if (c == null)
            {
                lblEmpNombre.Text = "Sin cliente activo";
                lblEmpCarpeta.Text = "";
                return;
            }

            if (string.IsNullOrWhiteSpace(c.CarpetaContpaq))
            {
                lblEmpNombre.Text = "Sin empresa vinculada";
                lblEmpCarpeta.Text = "El TXT se guardará en la carpeta de datos del cliente. " +
                                     "Vincula la empresa para abrir el diálogo directamente en su carpeta.";
                return;
            }

            bool existe = Directory.Exists(c.CarpetaContpaq);
            lblEmpNombre.Text = $"CONTPAQi · {ContpaqEmpresaService.NombreDesdeCarpeta(c.CarpetaContpaq)}";
            lblEmpCarpeta.Text = c.CarpetaContpaq + (existe ? "" : "\n(La carpeta no está disponible)");
        }
        _actualizarTarjetaEmpresa = RefrescarEmpresaContpaq;
        RefrescarEmpresaContpaq();

        colDer.Controls.Add(pnlEmpresa);
        colDer.Controls.Add(pnlOrigenVisor);
        colDer.Controls.Add(pnlModo);
        colDer.Controls.Add(pnlGuia);

        columnas.Controls.Add(colIzq, 0, 0);
        columnas.Controls.Add(colDer, 1, 0);

        page.Controls.Add(columnas);
        return page;
    }

    private static Panel CrearPanelCard(string titulo, int ancho, int alto)
    {
        var pnl = new Panel
        {
            Width = ancho,
            Height = alto,
            BackColor = Tema.Papel,
            Margin = new Padding(0, 0, 0, 16),
            Padding = new Padding(22)
        };
        Tema.EstilizarTarjeta(pnl);
        var lbl = new Label
        {
            Text = titulo.Trim().ToUpperInvariant(),
            Font = Tema.FB(8.5F),
            ForeColor = Tema.Apagado,
            AutoSize = true,
            Location = new Point(22, 16)
        };
        pnl.Controls.Add(lbl);
        return pnl;
    }

    // --- TABLAS Y GRIDS ---

    private void ConstruirTablasData()
    {
        _dtPolizas = new DataTable();
        _dtPolizas.Columns.Add("SerieFolio");
        _dtPolizas.Columns.Add("ConceptoIdx", typeof(int));
        _dtPolizas.Columns.Add("FechaOperacion");
        _dtPolizas.Columns.Add("FolioPol");
        _dtPolizas.Columns.Add("Diario");
        _dtPolizas.Columns.Add("ReglaId", typeof(int));
        foreach (string c in new[] { "ConceptoMov", "ConceptoPol", "Receptor", "Total", "SubTotal", "Iva", "CtaIngreso", "CtaBanco", "Estado" })
            _dtPolizas.Columns.Add(c);

        _dtXmls = new DataTable();
        foreach (string c in new[] { "SerieFolio", "Uuid", "Receptor", "RfcEmisor", "Total", "SubTotal", "Iva", "Descripcion" })
            _dtXmls.Columns.Add(c);

        _dtCuentas = new DataTable();
        foreach (string c in new[] { "RFC", "Banco", "Ingreso", "IVATrasladado", "Gasto", "IVAAcreditable", "Proveedor" })
            _dtCuentas.Columns.Add(c);

        _dtReglas = new DataTable();
        _dtReglas.Columns.Add("Id", typeof(int));
        foreach (string c in new[] { "PalabrasClave", "Cuenta", "Nombre", "Diario", "ConceptoPoliza", "Orden" })
            _dtReglas.Columns.Add(c);
    }

    private void ConstruirGrids()
    {
        _bsPolizas = new BindingSource();
        _bsXmls = new BindingSource();
        _bsCuentas = new BindingSource();
        _bsReglas = new BindingSource();

        _gridPolizas = CrearGridBase();
        AgregarColTexto(_gridPolizas, "SerieFolio", "Serie-Folio", 95);

        // Columna oculta para ConceptoIdx
        var colIdx = new DataGridViewTextBoxColumn
        {
            DataPropertyName = "ConceptoIdx",
            Name = "ConceptoIdx",
            Visible = false
        };
        _gridPolizas.Columns.Add(colIdx);

        // Columna oculta para ConceptoMov (descripción del concepto/movimiento individual)
        var colConcMov = new DataGridViewTextBoxColumn
        {
            DataPropertyName = "ConceptoMov",
            Name = "ConceptoMov",
            Visible = false
        };
        _gridPolizas.Columns.Add(colConcMov);

        AgregarColTexto(_gridPolizas, "FechaOperacion", "Fecha", 115);
        AgregarColTexto(_gridPolizas, "FolioPol", "Folio Póliza", 110);
        AgregarColTexto(_gridPolizas, "Diario", "Diario", 65);

        var colRegla = new DataGridViewComboBoxColumn
        {
            DataPropertyName = "ReglaId",
            Name = "ReglaId",
            HeaderText = "Regla",
            ValueType = typeof(int),
            Width = 210,
            DropDownWidth = 420,
            FlatStyle = FlatStyle.Flat,
            DisplayStyle = DataGridViewComboBoxDisplayStyle.ComboBox
        };
        _gridPolizas.Columns.Add(colRegla);

        AgregarColTexto(_gridPolizas, "Receptor", "Receptor (XML)", 200, soloLectura: true, fill: true);
        AgregarColTexto(_gridPolizas, "Total", "Total", 90, soloLectura: true, derecha: true);
        AgregarColTexto(_gridPolizas, "SubTotal", "SubTotal", 90, soloLectura: true, derecha: true);
        AgregarColTexto(_gridPolizas, "Iva", "IVA", 80, soloLectura: true, derecha: true);
        AgregarColTexto(_gridPolizas, "CtaIngreso", "Cta. Ingreso", 210);
        AgregarColTexto(_gridPolizas, "ConceptoPol", "Concepto Póliza", 230);
        AgregarColTexto(_gridPolizas, "CtaBanco", "Cta. Banco", 140, soloLectura: true);
        AgregarColTexto(_gridPolizas, "Estado", "Estado", 130, soloLectura: true);
        _bsPolizas.DataSource = _dtPolizas;
        _gridPolizas.DataSource = _bsPolizas;
        _gridPolizas.CellFormatting += ResaltarEstadoPoliza;
        _gridPolizas.CellEndEdit += OnGridPolizasCellEndEdit;
        _gridPolizas.SelectionChanged += (_, _) => SincronizarConceptoBanner();
        _gridPolizas.MultiSelect = true;
        _gridPolizas.SelectionMode = DataGridViewSelectionMode.CellSelect;

        // Borrar contenido de múltiples celdas seleccionadas con tecla Supr (Delete) como en Excel
        _gridPolizas.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Delete)
            {
                BorrarCeldasSeleccionadas();
                e.Handled = true;
            }
        };

        // Asegurar que el menú desplegable de la regla sea amplio y no corte nombres largos
        _gridPolizas.EditingControlShowing += (_, e) =>
        {
            if (e.Control is ComboBox cmb)
            {
                cmb.DropDownWidth = 420;
                cmb.MaxDropDownItems = 15;
            }
        };

        // Cambio instantáneo al elegir regla en el desplegable (sin esperar a salir de la celda)
        _gridPolizas.CurrentCellDirtyStateChanged += (_, _) =>
        {
            if (_gridPolizas.IsCurrentCellDirty && _gridPolizas.CurrentCell is DataGridViewComboBoxCell)
            {
                _gridPolizas.CommitEdit(DataGridViewDataErrorContexts.Commit);
            }
        };

        // Menú de opciones rápidas estilo Excel con click derecho
        ConstruirMenuContextualGridPolizas();

        _gridXmls = CrearGridBase();
        _gridXmls.ReadOnly = true;
        AgregarColTexto(_gridXmls, "SerieFolio", "Serie-Folio", 95);
        AgregarColTexto(_gridXmls, "Uuid", "UUID Fiscal", 270);
        AgregarColTexto(_gridXmls, "Receptor", "Nombre del Receptor", 200, fill: true);
        AgregarColTexto(_gridXmls, "RfcEmisor", "RFC Emisor", 125);
        AgregarColTexto(_gridXmls, "Total", "Total", 95, derecha: true);
        AgregarColTexto(_gridXmls, "SubTotal", "Subtotal", 95, derecha: true);
        AgregarColTexto(_gridXmls, "Iva", "IVA", 85, derecha: true);
        AgregarColTexto(_gridXmls, "Descripcion", "Concepto Principal", 250, fill: true);
        _bsXmls.DataSource = _dtXmls;
        _gridXmls.DataSource = _bsXmls;

        _gridCuentas = CrearGridBase();
        AgregarColTexto(_gridCuentas, "RFC", "RFC Emisor", 140);
        AgregarColTexto(_gridCuentas, "Banco", "Cta. Banco", 155);
        AgregarColTexto(_gridCuentas, "Ingreso", "Cta. Ingreso", 165);
        AgregarColTexto(_gridCuentas, "IVATrasladado", "Cta. IVA Trasladado", 145);
        AgregarColTexto(_gridCuentas, "Gasto", "Cta. Gasto", 130);
        AgregarColTexto(_gridCuentas, "IVAAcreditable", "Cta. IVA Acreditable", 140);
        AgregarColTexto(_gridCuentas, "Proveedor", "Cta. Proveedor", 135);
        _bsCuentas.DataSource = _dtCuentas;
        _gridCuentas.DataSource = _bsCuentas;
        _gridCuentas.CellEndEdit += (_, _) => GuardarTodoEnDb();

        _gridReglas = CrearGridBase();
        _gridReglas.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Id", Name = "Id", Visible = false, ReadOnly = true });
        _gridReglas.Columns["Id"].Visible = false;
        AgregarColTexto(_gridReglas, "Orden", "#", 50, derecha: true);
        AgregarColTexto(_gridReglas, "PalabrasClave", "Palabras Clave (separadas por coma)", 340, fill: true);
        AgregarColTexto(_gridReglas, "Cuenta", "Cuenta de Ingreso", 175);
        AgregarColTexto(_gridReglas, "Nombre", "Nombre de la Cuenta", 200);
        AgregarColTexto(_gridReglas, "Diario", "Diario", 70);
        AgregarColTexto(_gridReglas, "ConceptoPoliza", "Concepto Póliza", 230, fill: true);
        _bsReglas.DataSource = _dtReglas;
        _gridReglas.DataSource = _bsReglas;
        _gridReglas.CellEndEdit += (_, _) => GuardarTodoEnDb();

        foreach (var g in new[] { _gridPolizas, _gridXmls, _gridCuentas, _gridReglas })
            g.DataError += (_, _) => { };

        // Autocompletado del catálogo CONTPAQi en todas las columnas de cuenta.
        CuentasDisponibles.Habilitar(_gridPolizas, "CtaIngreso");
        CuentasDisponibles.Habilitar(_gridCuentas, "Banco", "Ingreso", "IVATrasladado", "Gasto", "IVAAcreditable", "Proveedor");
        CuentasDisponibles.Habilitar(_gridReglas, "Cuenta");
    }

    private static DataGridView CrearGridBase()
    {
        return new DataGridView
        {
            Dock = DockStyle.Fill,
            AutoGenerateColumns = false,
            RowHeadersVisible = false,
            SelectionMode = DataGridViewSelectionMode.CellSelect,
            MultiSelect = false,
            BackgroundColor = Tema.Papel,
            BorderStyle = BorderStyle.None,
            GridColor = Tema.Borde,
            CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
            EnableHeadersVisualStyles = false,
            ColumnHeadersDefaultCellStyle =
            {
                BackColor = Tema.Papel,
                ForeColor = Tema.Tinta,
                Font = Tema.FB(8F),
                Alignment = DataGridViewContentAlignment.MiddleLeft,
                Padding = new Padding(8, 6, 8, 6)
            },
            ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
            ColumnHeadersHeight = 34,
            DefaultCellStyle =
            {
                Font = Tema.F(8.5F),
                BackColor = Tema.Papel,
                ForeColor = Tema.Texto,
                SelectionBackColor = Tema.Seleccion,
                SelectionForeColor = Tema.Tinta,
                Padding = new Padding(8, 3, 8, 3),
                WrapMode = DataGridViewTriState.False
            },
            AlternatingRowsDefaultCellStyle = { BackColor = Tema.Superficie2, SelectionBackColor = Tema.Seleccion, SelectionForeColor = Tema.Tinta },
            RowTemplate = { Height = 28 }
        };
    }

    private static void AgregarColTexto(DataGridView g, string prop, string encabezado, int ancho,
        bool soloLectura = false, bool derecha = false, bool fill = false)
    {
        var col = new DataGridViewTextBoxColumn
        {
            DataPropertyName = prop,
            Name = prop,
            HeaderText = encabezado,
            Width = ancho,
            ReadOnly = soloLectura,
            SortMode = DataGridViewColumnSortMode.Automatic
        };
        if (fill) col.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
        if (derecha) col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
        if (soloLectura) col.DefaultCellStyle.BackColor = Tema.Superficie2;
        g.Columns.Add(col);
    }

    // --- CARGA Y SINCRONIZACIÓN ---

    private void CargarDatosYEscaneo()
    {
        Program.Diag("CargarDatosYEscaneo inicio");
        try
        {
            _suspendido = true;

            string carpetaGuardada = DbService.ObtenerConfig("CarpetaXml", "");
            if (!string.IsNullOrWhiteSpace(carpetaGuardada) && Directory.Exists(carpetaGuardada))
                AppPaths.EstablecerCarpeta(carpetaGuardada);
            else
                AppPaths.CarpetaPersonalizada = null;

            AppPaths.ResetCarpetaXml();
            string carpeta = AppPaths.CarpetaXml;
            var escaneo = AppService.EscanearXmls(carpeta, true);
            _xmlIndice = escaneo.Indice;
            _erroresEscaneo = escaneo.Errores;

            _reglas = DbService.ObtenerReglas();
            ActualizarComboReglas();
            var cuentasLista = DbService.ObtenerCuentas();
            _mapaCuentas = cuentasLista.GroupBy(c => c.Rfc, StringComparer.OrdinalIgnoreCase)
                                       .ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);
            _mapaHistorialExportaciones = DbService.ObtenerMapaUuidsExportados();

            PoblarGridXmls();

            _dtCuentas.Rows.Clear();
            foreach (var c in cuentasLista)
                _dtCuentas.Rows.Add(c.Rfc, c.Banco, c.Ingreso, c.IVATrasladado, c.Gasto, c.IVAAcreditable, c.Proveedor);

            _dtReglas.Rows.Clear();
            foreach (var r in _reglas)
                _dtReglas.Rows.Add(r.Id, r.PalabrasClave, r.Cuenta, r.Nombre, r.Diario, r.ConceptoPoliza, r.Orden);

            if (_txtDashboardXmlPath != null) _txtDashboardXmlPath.Text = carpeta;

            _polizas = DbService.ObtenerPolizas();
            if (_xmlIndice.Count > 0)
            {
                SincronizarPolizasDesdeXmls();
            }
            else
            {
                PoblarGridPolizas();
            }

            RefrescarCalculadosYMetricas();
            ActualizarSimuladorReglas();
            _lblStatusText.Text = $"Datos cargados correctamente desde SQLite. Carpeta XMLs: {carpeta}";
            Program.Diag("CargarDatosYEscaneo fin OK");
        }
        finally
        {
            _suspendido = false;
        }
    }

    private void PoblarGridXmls()
    {
        _dtXmls.Rows.Clear();
        foreach (var info in _xmlIndice.Values.OrderBy(i => i.SerieFolio, StringComparer.OrdinalIgnoreCase))
            _dtXmls.Rows.Add(info.SerieFolio, info.Uuid, info.Receptor, info.RfcEmisor,
                info.Total.ToString("N2"), info.SubTotal.ToString("N2"), info.Iva.ToString("N2"), info.Descripcion);
    }

    private void PoblarGridPolizas()
    {
        _dtPolizas.Rows.Clear();
        foreach (var p in _polizas)
        {
            string concMov = p.ConceptoMov;
            string subTotal = "";

            if (_xmlIndice.TryGetValue(p.SerieFolio, out var info))
            {
                if (string.IsNullOrWhiteSpace(concMov))
                {
                    if (info.Conceptos.Count > 1 && p.ConceptoIdx < info.Conceptos.Count)
                        concMov = info.Conceptos[p.ConceptoIdx].Descripcion;
                    else
                        concMov = info.Descripcion;
                }

                if (info.Conceptos.Count > 1 && p.ConceptoIdx < info.Conceptos.Count)
                    subTotal = info.Conceptos[p.ConceptoIdx].Importe.ToString("N2");
                else
                    subTotal = info.SubTotal.ToString("N2");
            }

            _dtPolizas.Rows.Add(p.SerieFolio, p.ConceptoIdx, p.FechaOperacion, p.FolioPol, p.Diario,
                p.ReglaId, concMov, p.ConceptoPol,
                "", "", subTotal, "", p.CuentaIngreso, "", "");
        }
    }

    private void SincronizarPolizasDesdeXmls()
    {
        _suspendido = true;
        try
        {
            var agrupadasPorSf = _polizas.GroupBy(p => p.SerieFolio, StringComparer.OrdinalIgnoreCase)
                                         .ToDictionary(g => g.Key, g => g.ToList(), StringComparer.OrdinalIgnoreCase);

            int folio = _polizas.Count > 0 ? _polizas.Max(p => int.TryParse(p.FolioPol, out var f) ? f : 0) + 1 : 1;
            string hoy = DateTime.Today.ToString("dd/MM/yyyy");

            foreach (string sf in _xmlIndice.Keys.OrderBy(k => k, StringComparer.OrdinalIgnoreCase))
            {
                if (!_xmlIndice.TryGetValue(sf, out var info) || info == null) continue;

                int numConceptos = info.Conceptos.Count > 1 ? info.Conceptos.Count : 1;

                if (!agrupadasPorSf.TryGetValue(sf, out var filasExistentes))
                {
                    // No existe ninguna fila para este XML: crear todas las filas de sus conceptos
                    string folioStr = (folio++).ToString();
                    for (int ci = 0; ci < numConceptos; ci++)
                    {
                        string descConcepto = numConceptos > 1 ? info.Conceptos[ci].Descripcion : info.Descripcion;
                        var rAuto = AppService.ResolverRegla(descConcepto, _reglas);

                        _polizas.Add(new PolizaRow
                        {
                            SerieFolio = sf,
                            ConceptoIdx = ci,
                            FechaOperacion = hoy,
                            FolioPol = folioStr,
                            Diario = rAuto?.Diario ?? "",
                            TipoPol = _tipoPolGlobal,
                            ReglaId = 0,
                            ConceptoPol = rAuto?.ConceptoPoliza ?? "",
                            ConceptoMov = descConcepto,
                            CuentaIngreso = rAuto?.Cuenta ?? ""
                        });
                    }
                }
                else if (numConceptos > 1 && filasExistentes.Count < numConceptos)
                {
                    // Ya existía (ej. se había cargado antes de soportar multi-concepto), expandir conceptos faltantes
                    var primera = filasExistentes[0];
                    string fecha = !string.IsNullOrEmpty(primera.FechaOperacion) ? primera.FechaOperacion : hoy;
                    string folioPol = !string.IsNullOrEmpty(primera.FolioPol) ? primera.FolioPol : (folio++).ToString();
                    string conceptoPol = primera.ConceptoPol;

                    var indicesExistentes = new HashSet<int>(filasExistentes.Select(f => f.ConceptoIdx));
                    for (int ci = 0; ci < numConceptos; ci++)
                    {
                        if (indicesExistentes.Contains(ci)) continue;

                        string descConcepto = info.Conceptos[ci].Descripcion;
                        var rAuto = AppService.ResolverRegla(descConcepto, _reglas);

                        _polizas.Add(new PolizaRow
                        {
                            SerieFolio = sf,
                            ConceptoIdx = ci,
                            FechaOperacion = fecha,
                            FolioPol = folioPol,
                            Diario = rAuto?.Diario ?? primera.Diario,
                            TipoPol = _tipoPolGlobal,
                            ReglaId = 0,
                            ConceptoPol = !string.IsNullOrWhiteSpace(conceptoPol) ? conceptoPol : (rAuto?.ConceptoPoliza ?? ""),
                            ConceptoMov = descConcepto,
                            CuentaIngreso = rAuto?.Cuenta ?? ""
                        });
                    }
                }
            }

            // Ordenar por FolioPol numérico, SerieFolio y ConceptoIdx
            _polizas = _polizas
                .OrderBy(p => int.TryParse(p.FolioPol, out var num) ? num : 999999)
                .ThenBy(p => p.SerieFolio, StringComparer.OrdinalIgnoreCase)
                .ThenBy(p => p.ConceptoIdx)
                .ToList();

            DbService.GuardarPolizasLote(_polizas);
            PoblarGridPolizas();
            RefrescarCalculadosYMetricas();
        }
        finally
        {
            _suspendido = false;
        }
    }

    private void RefrescarCalculadosYMetricas()
    {
        _suspendido = true;
        decimal totalFacturado = 0m;
        int polizasListas = 0;

        try
        {
            _foliosUnificados.Clear();
            var mapaConteoFolios = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (DataRow r in _dtPolizas.Rows)
            {
                if (r.RowState == DataRowState.Deleted) continue;
                string fol = (r["FolioPol"]?.ToString() ?? "").Trim();
                if (fol.Length > 0)
                {
                    mapaConteoFolios[fol] = mapaConteoFolios.TryGetValue(fol, out int cnt) ? cnt + 1 : 1;
                    if (mapaConteoFolios[fol] > 1) _foliosUnificados.Add(fol);
                }
            }

            foreach (DataRow r in _dtPolizas.Rows)
            {
                if (r.RowState == DataRowState.Deleted) continue;
                string sf = (r["SerieFolio"]?.ToString() ?? "").Trim();
                if (sf.Length > 0 && _xmlIndice.TryGetValue(sf, out var info))
                {
                    string textoConcepto = (r["ConceptoMov"]?.ToString() ?? "").Trim();
                    if (string.IsNullOrWhiteSpace(textoConcepto)) textoConcepto = info.Descripcion;

                    // Usa el algoritmo de scoring para resolver la regla sobre el concepto específico de la fila
                    var resultado = AppService.ResolverReglaPorScoring(textoConcepto, _reglas);
                    string cta = resultado?.Regla.Cuenta ?? "";
                    string nombre = resultado?.Regla.Nombre ?? "";
                    int rid = int.TryParse(r["ReglaId"]?.ToString(), out int parsedRid) ? parsedRid : 0;
                    if (rid > 0)
                    {
                        var rFila = _reglas.FirstOrDefault(x => x.Id == rid);
                        if (rFila != null)
                        {
                            cta = rFila.Cuenta;
                            nombre = rFila.Nombre;
                        }
                    }

                    bool tieneRfc = _mapaCuentas.ContainsKey(info.RfcEmisor);
                    r["Receptor"] = info.Receptor;
                    r["Total"] = info.Total.ToString("N2");

                    // SubTotal del concepto específico
                    int cIdx = int.TryParse(r["ConceptoIdx"]?.ToString(), out int ci) ? ci : 0;
                    if (info.Conceptos.Count > 1 && cIdx < info.Conceptos.Count)
                        r["SubTotal"] = info.Conceptos[cIdx].Importe.ToString("N2");
                    else
                        r["SubTotal"] = info.SubTotal.ToString("N2");

                    r["Iva"] = info.Iva.ToString("N2");

                    // Solo evaluar las reglas dinámicas si no hay una cuenta manual configurada por el usuario
                    string ctaActual = (r["CtaIngreso"]?.ToString() ?? "").Trim();
                    if (ctaActual == "" || ctaActual == "(sin cuenta)" || ctaActual == "(sin XML)")
                    {
                        r["CtaIngreso"] = cta.Length == 0 ? "(sin cuenta)" : cta;
                    }
                    r["CtaBanco"] = tieneRfc ? _mapaCuentas[info.RfcEmisor].Banco : "(sin cuenta)";

                    bool completa = (r["ConceptoPol"]?.ToString() ?? "").Trim().Length > 0 || (r["ConceptoMov"]?.ToString() ?? "").Trim().Length > 0;

                    // Estado con nombre de regla aplicada
                    if (rid > 0)
                    {
                        var rFila = _reglas.FirstOrDefault(x => x.Id == rid);
                        string nR = rFila != null ? (!string.IsNullOrWhiteSpace(rFila.Nombre) ? rFila.Nombre : rFila.Cuenta) : $"Regla #{rid}";
                        r["Estado"] = $"OK {nR}";
                        polizasListas++;
                    }
                    else if (completa && resultado != null)
                    {
                        r["Estado"] = resultado.ResumenCoincidencia;
                        polizasListas++;
                    }
                    else if (completa)
                    {
                        r["Estado"] = "Lista";
                        polizasListas++;
                    }
                    else if (resultado != null)
                    {
                        r["Estado"] = $"Regla: {resultado.Regla.Nombre}";
                    }
                    else
                    {
                        r["Estado"] = "Sin regla";
                    }
                }
                else
                {
                    r["Receptor"] = "";
                    r["Total"] = "";
                    r["Iva"] = "";
                    r["CtaIngreso"] = "(sin XML)";
                    r["CtaBanco"] = "";
                    r["Estado"] = sf.Length == 0 ? "" : "Sin XML";
                }
            }

            foreach (var info in _xmlIndice.Values) totalFacturado += info.Total;

            int totalPolizasUnificadas = _dtPolizas.Rows.Cast<DataRow>()
                .Where(r => r.RowState != DataRowState.Deleted && (r["FolioPol"]?.ToString() ?? "").Trim().Length > 0)
                .Select(r => (r["FolioPol"]?.ToString() ?? "").Trim())
                .Distinct()
                .Count();

            _lblKpiTotalXmls.Text = $"{_xmlIndice.Count} XMLs";
            _lblKpiMontoTotal.Text = $"$ {totalFacturado:N2} MXN";
            _lblKpiPolizasListas.Text = totalPolizasUnificadas > 0 && totalPolizasUnificadas < polizasListas
                ? $"{totalPolizasUnificadas} pólizas"
                : $"{polizasListas} Pólizas";
            _lblKpiRfcsCount.Text = $"{_mapaCuentas.Count} RFCs";

            SincronizarConceptoBanner();
        }
        finally
        {
            _suspendido = false;
        }
    }

    private void SincronizarConceptoBanner()
    {
        if (_gridPolizas == null || _txtPolizaConceptoMov == null) return;
        if (_gridPolizas.CurrentRow != null && !_gridPolizas.CurrentRow.IsNewRow)
        {
            var drv = _gridPolizas.CurrentRow.DataBoundItem as DataRowView;
            if (drv != null)
            {
                string sf = drv["SerieFolio"]?.ToString() ?? "";
                string conc = drv["ConceptoMov"]?.ToString() ?? "";

                if (_xmlIndice.TryGetValue(sf, out var info))
                {
                    int cIdx = int.TryParse(drv["ConceptoIdx"]?.ToString(), out int ci) ? ci : 0;
                    if (string.IsNullOrEmpty(conc))
                    {
                        if (info.Conceptos.Count > 1 && cIdx < info.Conceptos.Count)
                            conc = info.Conceptos[cIdx].Descripcion;
                        else
                            conc = info.Descripcion;
                    }

                    if (info.Conceptos.Count > 1)
                        _lblPolizaConceptoHeader.Text = $"CONCEPTO DEL MOVIMIENTO {cIdx + 1} DE {info.Conceptos.Count} · CFDI {sf}";
                    else
                        _lblPolizaConceptoHeader.Text = $"CONCEPTO DEL MOVIMIENTO · CFDI {sf}";
                }
                else
                {
                    _lblPolizaConceptoHeader.Text = $"CONCEPTO DEL MOVIMIENTO · CFDI {sf}";
                }

                if (_txtPolizaConceptoMov.Text != conc)
                {
                    bool prev = _suspendido;
                    _suspendido = true;
                    _txtPolizaConceptoMov.Text = conc;
                    _suspendido = prev;
                }
            }
        }
        else
        {
            _lblPolizaConceptoHeader.Text = "CONCEPTO DEL MOVIMIENTO (EXTRAÍDO DEL CFDI XML SELECCIONADO)";
            if (!string.IsNullOrEmpty(_txtPolizaConceptoMov.Text))
            {
                bool prev = _suspendido;
                _suspendido = true;
                _txtPolizaConceptoMov.Text = "";
                _suspendido = prev;
            }
        }
    }

    private void AutoCompletarConceptos()
    {
        _suspendido = true;
        int completados = 0;
        var resumenPorRegla = new Dictionary<string, int>();
        int sinRegla = 0;
        try
        {
            // Asegurar que las reglas en memoria estén al día
            _reglas = DbService.ObtenerReglas();

            foreach (DataRow r in _dtPolizas.Rows)
            {
                if (r.RowState == DataRowState.Deleted) continue;
                string sf = (r["SerieFolio"]?.ToString() ?? "").Trim();
                if (!_xmlIndice.TryGetValue(sf, out var info)) continue;

                // Buscar la regla con mayor scoring de coincidencia
                var resultado = AppService.ResolverReglaPorScoring(info, _reglas);
                if (resultado == null)
                {
                    sinRegla++;
                    continue;
                }

                var regla = resultado.Regla;

                // 1. Asignar / Actualizar Diario según la regla ganadora
                string nuevoDiario = (regla.Diario ?? "").Trim();
                if (!string.IsNullOrWhiteSpace(nuevoDiario))
                {
                    r["Diario"] = nuevoDiario;
                }

                // 2. Asignar / Actualizar ConceptoPol con el ConceptoPoliza de la regla
                string nuevoConceptoPol = (regla.ConceptoPoliza ?? "").Trim();
                if (!string.IsNullOrWhiteSpace(nuevoConceptoPol))
                {
                    r["ConceptoPol"] = nuevoConceptoPol.Length > 100 ? nuevoConceptoPol[..100] : nuevoConceptoPol;
                }

                // 3. Asignar / Actualizar ConceptoMov con la descripción del XML
                string descXml = (info.Descripcion ?? "").Trim();
                if (!string.IsNullOrWhiteSpace(descXml))
                {
                    r["ConceptoMov"] = descXml;
                }

                completados++;
                string nombreRegla = !string.IsNullOrWhiteSpace(regla.Nombre) ? regla.Nombre : regla.Cuenta;
                resumenPorRegla[nombreRegla] = resumenPorRegla.GetValueOrDefault(nombreRegla, 0) + 1;
            }
        }
        finally
        {
            _suspendido = false;
        }

        GuardarTodoEnDb();
        RefrescarCalculadosYMetricas();

        if (completados > 0)
        {
            var detalle = string.Join("\n",
                resumenPorRegla.OrderByDescending(kv => kv.Value)
                    .Select(kv => $"   {kv.Key}: {kv.Value} póliza(s)"));
            string msgSinRegla = sinRegla > 0 ? $"\n\n {sinRegla} póliza(s) no coincidieron con ninguna regla." : "";
            _lblStatusText.Text = $"Se reclasificaron y actualizaron {completados} póliza(s) según las reglas de clasificación.";
            MessageBox.Show(this,
                $"Se aplicaron las reglas actualizadas a {completados} póliza(s).\n\nDetalle por regla:\n{detalle}{msgSinRegla}",
                "Auto-Completar Conceptos", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        else
        {
            string msg = sinRegla > 0
                ? $"No se encontraron reglas coincidentes para las pólizas.\n\n {sinRegla} póliza(s) no coincidieron con ninguna regla."
                : "No hay pólizas en la tabla para auto-completar.";
            _lblStatusText.Text = msg;
            MessageBox.Show(this, msg, "Auto-Completar Conceptos", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }

    private void GuardarReglasDesdeGrid()
    {
        _bsReglas.EndEdit();

        foreach (DataRow r in _dtReglas.Rows)
        {
            if (r.RowState == DataRowState.Deleted) continue;
            string palabras = (r["PalabrasClave"]?.ToString() ?? "").Trim();
            if (palabras.Length == 0) continue;

            int idActual = int.TryParse(r["Id"]?.ToString(), out int i) ? i : 0;
            int idNuevo = DbService.GuardarRegla(new ReglaConfig
            {
                Id = idActual,
                PalabrasClave = palabras,
                Cuenta = (r["Cuenta"]?.ToString() ?? "").Trim(),
                Nombre = (r["Nombre"]?.ToString() ?? "").Trim(),
                Diario = (r["Diario"]?.ToString() ?? "").Trim(),
                ConceptoPoliza = (r["ConceptoPoliza"]?.ToString() ?? "").Trim(),
                Orden = int.TryParse(r["Orden"]?.ToString(), out int ord) ? ord : 0
            });
            r["Id"] = idNuevo;
        }

        _reglas = DbService.ObtenerReglas();
    }

    private void ActualizarSimuladorReglas()
    {
        if (_txtSimuladorConcepto == null || _cardSimuladorResultado == null) return;

        string texto = _txtSimuladorConcepto.Text.Trim();
        if (string.IsNullOrWhiteSpace(texto))
        {
            _cardSimuladorResultado.BackColor = Tema.Papel;
            _lblSimuladorGanador.Text = "Escribe un concepto a la izquierda para simular el matching.";
            _lblSimuladorGanador.ForeColor = Tema.Apagado;
            _lblSimuladorDetalle.Text = "El algoritmo de scoring evaluará todas las reglas y mostrará la ganadora y competidoras.";
            _pnlSimuladorKeywords.Controls.Clear();
            _lblSimuladorRunnerUps.Text = "";
            return;
        }

        // Obtener reglas actuales
        var reglasActuales = LeerReglas().ToList();
        if (reglasActuales.Count == 0)
        {
            _cardSimuladorResultado.BackColor = Tema.Papel;
            _lblSimuladorGanador.Text = "No hay reglas registradas para evaluar.";
            _lblSimuladorGanador.ForeColor = Tema.Tinta;
            _lblSimuladorDetalle.Text = "Agrega y guarda al menos una regla en la tabla inferior.";
            _pnlSimuladorKeywords.Controls.Clear();
            _lblSimuladorRunnerUps.Text = "";
            return;
        }

        var (evaluadas, excluidas) = AppService.EvaluarTodasLasReglasDetallado(texto, reglasActuales);

        if (evaluadas.Count > 0)
        {
            var ganador = evaluadas[0];
            _cardSimuladorResultado.BackColor = Tema.Papel;

            string nombreCta = string.IsNullOrWhiteSpace(ganador.Regla.Nombre) ? ganador.Regla.Cuenta : $"{ganador.Regla.Cuenta} · {ganador.Regla.Nombre}";
            _lblSimuladorGanador.Text = $"REGLA GANADORA: {nombreCta}";
            _lblSimuladorGanador.ForeColor = Tema.Tinta;

            string diarioTxt = string.IsNullOrWhiteSpace(ganador.Regla.Diario) ? "Sin diario (0)" : $"Diario {ganador.Regla.Diario}";
            string concPolTxt = string.IsNullOrWhiteSpace(ganador.Regla.ConceptoPoliza) ? "(Usa descripción)" : $"\"{ganador.Regla.ConceptoPoliza}\"";
            _lblSimuladorDetalle.Text = $"Puntaje: {ganador.Puntaje} coincidencia(s) | {diarioTxt} | Concepto Póliza: {concPolTxt}";

            _pnlSimuladorKeywords.Controls.Clear();
            foreach (var kw in ganador.PalabrasCoincidentes)
            {
                var chip = new Label
                {
                    Text = "✓ " + kw,
                    AutoSize = true,
                    BackColor = Tema.Papel,
                    ForeColor = Tema.Tinta,
                    Font = Tema.FB(8F),
                    Padding = new Padding(6, 2, 6, 2),
                    Margin = new Padding(0, 0, 4, 0)
                };
                chip.Paint += (_, e) =>
                {
                    if (e.Graphics == null) return;
                    using var pen = new Pen(Tema.Borde, 1);
                    e.Graphics.DrawRectangle(pen, 0, 0, chip.Width - 1, chip.Height - 1);
                };
                _pnlSimuladorKeywords.Controls.Add(chip);
            }

            var partesRunnerUps = new List<string>();
            if (evaluadas.Count > 1)
            {
                partesRunnerUps.AddRange(evaluadas.Skip(1).Select(r =>
                {
                    string nom = string.IsNullOrWhiteSpace(r.Regla.Nombre) ? r.Regla.Cuenta : r.Regla.Nombre;
                    return $"{nom} ({r.Puntaje} pts: {string.Join(", ", r.PalabrasCoincidentes)})";
                }));
            }
            if (excluidas.Count > 0)
            {
                partesRunnerUps.AddRange(excluidas.Select(e =>
                {
                    string nom = string.IsNullOrWhiteSpace(e.Regla.Nombre) ? e.Regla.Cuenta : e.Regla.Nombre;
                    return $"{nom} (Excluida por {e.MotivoExclusion})";
                }));
            }

            if (partesRunnerUps.Count > 0)
            {
                _lblSimuladorRunnerUps.Text = "Otras reglas: " + string.Join(" | ", partesRunnerUps);
                _lblSimuladorRunnerUps.ForeColor = Tema.Apagado;
            }
            else
            {
                _lblSimuladorRunnerUps.Text = "No hay otras reglas que coincidan con este texto.";
                _lblSimuladorRunnerUps.ForeColor = Tema.Tenue;
            }
        }
        else
        {
            _cardSimuladorResultado.BackColor = Tema.Papel;
            _lblSimuladorGanador.Text = "Ninguna regla coincide con este texto";
            _lblSimuladorGanador.ForeColor = Tema.Tinta;
            _lblSimuladorDetalle.Text = "Se aplicará la cuenta de Ingreso por defecto configurada en el Catálogo de Cuentas por RFC.";
            _pnlSimuladorKeywords.Controls.Clear();

            if (excluidas.Count > 0)
            {
                var excluidasTxt = string.Join(" | ", excluidas.Select(e =>
                {
                    string nom = string.IsNullOrWhiteSpace(e.Regla.Nombre) ? e.Regla.Cuenta : e.Regla.Nombre;
                    return $"{nom} (Excluida por {e.MotivoExclusion})";
                }));
                _lblSimuladorRunnerUps.Text = "Reglas descartadas por exclusión: " + excluidasTxt;
                _lblSimuladorRunnerUps.ForeColor = Tema.Grafito;
            }
            else
            {
                _lblSimuladorRunnerUps.Text = "Tip: Agrega palabras clave de este concepto a alguna regla existente o crea una nueva regla.";
                _lblSimuladorRunnerUps.ForeColor = Tema.Apagado;
            }
        }
    }

    private void GuardarTodoEnDb()
    {
        if (_suspendido) return;

        try
        {
            _bsPolizas.EndEdit();
            _bsCuentas.EndEdit();
            _bsReglas.EndEdit();

            _polizas = LeerPolizas();
            DbService.GuardarPolizasLote(_polizas);
            DbService.GuardarCuentasLote(LeerCuentas());
            GuardarReglasDesdeGrid();

            _mapaCuentas = LeerCuentas().GroupBy(c => c.Rfc, StringComparer.OrdinalIgnoreCase)
                                        .ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);

            RefrescarCalculadosYMetricas();
        }
        catch (Exception ex)
        {
            _lblStatusText.Text = $"Error al guardar en base de datos: {ex.Message}";
        }
    }

    private List<PolizaRow> LeerPolizas()
    {
        _gridPolizas.EndEdit();
        BindingContext![_dtPolizas].EndCurrentEdit();

        var filas = new List<PolizaRow>();
        foreach (DataRow r in _dtPolizas.Rows)
        {
            if (r.RowState == DataRowState.Deleted) continue;
            string sf = (r["SerieFolio"]?.ToString() ?? "").Trim();
            int conceptoIdx = int.TryParse(r["ConceptoIdx"]?.ToString(), out int ci) ? ci : 0;
            string fecha = (r["FechaOperacion"]?.ToString() ?? "").Trim();
            string folio = (r["FolioPol"]?.ToString() ?? "").Trim();
            string diario = (r["Diario"]?.ToString() ?? "").Trim();
            int reglaId = int.TryParse(r["ReglaId"]?.ToString(), out int rid) ? rid : 0;
            string conceptoMov = (r["ConceptoMov"]?.ToString() ?? "").Trim();
            string conceptoPol = (r["ConceptoPol"]?.ToString() ?? "").Trim();
            string ctaIngreso = (r["CtaIngreso"]?.ToString() ?? "").Trim();
            if (ctaIngreso == "(sin cuenta)" || ctaIngreso == "(sin XML)") ctaIngreso = "";

            if (sf.Length == 0 && fecha.Length == 0 && folio.Length == 0 && diario.Length == 0 &&
                reglaId == 0 && conceptoPol.Length == 0 && conceptoMov.Length == 0 && ctaIngreso.Length == 0)
                continue;

            filas.Add(new PolizaRow
            {
                SerieFolio = sf,
                ConceptoIdx = conceptoIdx,
                FechaOperacion = fecha,
                FolioPol = folio,
                Diario = diario,
                TipoPol = _tipoPolGlobal,
                ReglaId = reglaId,
                ConceptoPol = conceptoPol,
                ConceptoMov = conceptoMov,
                CuentaIngreso = ctaIngreso
            });
        }
        return filas;
    }

    private IEnumerable<CuentaConfig> LeerCuentas()
    {
        foreach (DataRow r in _dtCuentas.Rows)
        {
            if (r.RowState == DataRowState.Deleted) continue;
            string rfc = (r["RFC"]?.ToString() ?? "").Trim();
            if (rfc.Length == 0) continue;
            yield return new CuentaConfig
            {
                Rfc = rfc,
                Banco = (r["Banco"]?.ToString() ?? "").Trim(),
                Ingreso = (r["Ingreso"]?.ToString() ?? "").Trim(),
                IVATrasladado = (r["IVATrasladado"]?.ToString() ?? "").Trim(),
                Gasto = (r["Gasto"]?.ToString() ?? "").Trim(),
                IVAAcreditable = (r["IVAAcreditable"]?.ToString() ?? "").Trim(),
                Proveedor = (r["Proveedor"]?.ToString() ?? "").Trim()
            };
        }
    }

    private IEnumerable<ReglaConfig> LeerReglas()
    {
        foreach (DataRow r in _dtReglas.Rows)
        {
            if (r.RowState == DataRowState.Deleted) continue;
            string palabras = (r["PalabrasClave"]?.ToString() ?? "").Trim();
            if (palabras.Length == 0) continue;
            int id = int.TryParse(r["Id"]?.ToString(), out int i) ? i : 0;
            yield return new ReglaConfig
            {
                Id = id,
                PalabrasClave = palabras,
                Cuenta = (r["Cuenta"]?.ToString() ?? "").Trim(),
                Nombre = (r["Nombre"]?.ToString() ?? "").Trim(),
                Diario = (r["Diario"]?.ToString() ?? "").Trim(),
                ConceptoPoliza = (r["ConceptoPoliza"]?.ToString() ?? "").Trim()
            };
        }
    }

    private void ImportarCsvCuentas()
    {
        using var dlg = new OpenFileDialog { Filter = "Archivos CSV (*.csv)|*.csv", Title = "Importar Catálogo de Cuentas" };
        if (dlg.ShowDialog(this) == DialogResult.OK)
        {
            var cuentas = AppService.CargarCuentas(dlg.FileName);
            DbService.GuardarCuentasLote(cuentas);
            CargarDatosYEscaneo();
            MessageBox.Show(this, $"Se importaron {cuentas.Count} cuentas desde {Path.GetFileName(dlg.FileName)}.", "Importación completada", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }

    private void AbrirImportarCatalogo()
    {
        using var dlg = new ImportarCatalogoForm();
        if (dlg.ShowDialog(this) == DialogResult.OK)
        {
            CuentasDisponibles.Recargar();
            _lblStatusText.Text = $"Catálogo CONTPAQi: {DbService.ContarCatalogo()} cuentas disponibles en el autocompletado.";
        }
    }

    private void ImportarCsvReglas()
    {
        using var dlg = new OpenFileDialog { Filter = "Archivos CSV (*.csv)|*.csv", Title = "Importar Reglas de Clasificación" };
        if (dlg.ShowDialog(this) == DialogResult.OK)
        {
            var reglas = AppService.CargarReglas(dlg.FileName);
            DbService.GuardarReglasLote(reglas);
            CargarDatosYEscaneo();
            MessageBox.Show(this, $"Se importaron {reglas.Count} reglas desde {Path.GetFileName(dlg.FileName)}.", "Importación completada", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }

    /// <summary>
    /// Toma los UUID elegidos en el buscador de facturas y los precarga en la pestaña
    /// Metadatos ADD, reutilizando el mismo flujo que la vista previa de pólizas.
    /// </summary>
    private void EnviarUuidsAMetadatos(IReadOnlyList<AddTrabajo> trabajos)
    {
        if (trabajos == null || trabajos.Count == 0) return;

        IrAPestana(7);
        int cargados = _paginaAddMetadata.Precargar(trabajos, "el buscador de facturas");
        _lblStatusText.Text =
            $"Metadatos ADD: {cargados} UUID(s) enviados desde el buscador de facturas. " +
            "Elige la empresa del ADD y aplica Referencia/Observación.";
    }

    private void FiltrarGridActual()
    {
        string busqueda = _txtSearch.Text.Trim();

        DataTable dtActual = _tabMain.SelectedIndex switch
        {
            0 => _dtXmls,
            1 => _dtPolizas,
            2 => _dtCuentas,
            3 => _dtReglas,
            _ => null!
        };

        if (dtActual == null) return;

        if (string.IsNullOrEmpty(busqueda))
        {
            dtActual.DefaultView.RowFilter = "";
            return;
        }

        // LIKE trata estos caracteres como patrones; una búsqueda debe ser literal.
        string q = string.Concat(busqueda.Select(c => c switch
        {
            '\'' => "''", '[' => "[[]", ']' => "[]]", '%' => "[%]", '*' => "[*]",
            _ => c.ToString()
        }));
        List<string> conds = new();
        foreach (DataColumn c in dtActual.Columns)
        {
            if (c.DataType == typeof(string))
                conds.Add($"[{c.ColumnName}] LIKE '%{q}%'");
        }
        dtActual.DefaultView.RowFilter = string.Join(" OR ", conds);
    }

    private void ActualizarComboReglas()
    {
        var dtR = new DataTable();
        dtR.Columns.Add("Valor", typeof(int));
        dtR.Columns.Add("Nombre", typeof(string));
        dtR.Rows.Add(0, " Auto (Por Conceptos)");
        foreach (var r in _reglas.OrderBy(x => x.Orden))
        {
            string nom = !string.IsNullOrWhiteSpace(r.Nombre) ? r.Nombre : r.Cuenta;
            dtR.Rows.Add(r.Id, $"{r.Id} · {nom}");
        }

        if (_gridPolizas.Columns["ReglaId"] is DataGridViewComboBoxColumn colRegla)
        {
            colRegla.DataSource = dtR;
            colRegla.DisplayMember = "Nombre";
            colRegla.ValueMember = "Valor";
        }
    }

    private void OnGridPolizasCellEndEdit(object? sender, DataGridViewCellEventArgs e)
    {
        if (e.RowIndex < 0 || _suspendido) return;

        var row = _gridPolizas.Rows[e.RowIndex];
        string colName = _gridPolizas.Columns[e.ColumnIndex].Name;

        if (colName == "SerieFolio")
        {
            string sf = (row.Cells["SerieFolio"].Value?.ToString() ?? "").Trim();
            if (!string.IsNullOrEmpty(sf) && _xmlIndice.TryGetValue(sf, out var info) && info != null)
            {
                int numConceptos = info.Conceptos.Count > 1 ? info.Conceptos.Count : 1;

                string fecha = !string.IsNullOrWhiteSpace(row.Cells["FechaOperacion"].Value?.ToString())
                    ? row.Cells["FechaOperacion"].Value.ToString()!
                    : DateTime.Today.ToString("dd/MM/yyyy");

                string folioPol = !string.IsNullOrWhiteSpace(row.Cells["FolioPol"].Value?.ToString())
                    ? row.Cells["FolioPol"].Value.ToString()!
                    : (_polizas.Count > 0 ? (_polizas.Max(p => int.TryParse(p.FolioPol, out var f) ? f : 0) + 1).ToString() : "1");

                // Asignar datos a la fila actual (Movimiento 1)
                row.Cells["ConceptoIdx"].Value = 0;
                row.Cells["FechaOperacion"].Value = fecha;
                row.Cells["FolioPol"].Value = folioPol;
                string desc1 = numConceptos > 1 ? info.Conceptos[0].Descripcion : info.Descripcion;
                row.Cells["ConceptoMov"].Value = desc1;
                row.Cells["SubTotal"].Value = (numConceptos > 1 ? info.Conceptos[0].Importe : info.SubTotal).ToString("N2");

                var rAuto1 = AppService.ResolverRegla(desc1, _reglas);
                if (rAuto1 != null)
                {
                    row.Cells["CtaIngreso"].Value = rAuto1.Cuenta;
                    row.Cells["Diario"].Value = rAuto1.Diario;
                    if (!string.IsNullOrWhiteSpace(rAuto1.ConceptoPoliza))
                        row.Cells["ConceptoPol"].Value = rAuto1.ConceptoPoliza;
                }

                if (numConceptos > 1)
                {
                    // Si el XML tiene más de 1 movimiento, verificar cuántas filas ya existen para este SerieFolio
                    int filasExistentesParaEsteSf = 0;
                    foreach (DataGridViewRow r in _gridPolizas.Rows)
                    {
                        if (!r.IsNewRow && (r.Cells["SerieFolio"].Value?.ToString() ?? "").Equals(sf, StringComparison.OrdinalIgnoreCase))
                            filasExistentesParaEsteSf++;
                    }

                    if (filasExistentesParaEsteSf < numConceptos)
                    {
                        // Commit de la fila actual antes de leer
                        _gridPolizas.EndEdit();
                        _polizas = LeerPolizas();

                        // Agregar las filas restantes para los demás conceptos (Movimiento 2, 3...)
                        var indicesPresentes = new HashSet<int>(
                            _polizas.Where(p => p.SerieFolio.Equals(sf, StringComparison.OrdinalIgnoreCase))
                                    .Select(p => p.ConceptoIdx)
                        );
                        indicesPresentes.Add(0);

                        for (int ci = 1; ci < numConceptos; ci++)
                        {
                            if (!indicesPresentes.Contains(ci))
                            {
                                string desc = info.Conceptos[ci].Descripcion;
                                var rAuto = AppService.ResolverRegla(desc, _reglas);
                                _polizas.Add(new PolizaRow
                                {
                                    SerieFolio = sf,
                                    ConceptoIdx = ci,
                                    FechaOperacion = fecha,
                                    FolioPol = folioPol,
                                    Diario = rAuto?.Diario ?? (row.Cells["Diario"].Value?.ToString() ?? ""),
                                    TipoPol = _tipoPolGlobal,
                                    ReglaId = 0,
                                    ConceptoPol = rAuto?.ConceptoPoliza ?? (row.Cells["ConceptoPol"].Value?.ToString() ?? ""),
                                    ConceptoMov = desc,
                                    CuentaIngreso = rAuto?.Cuenta ?? ""
                                });
                            }
                        }

                        // Ordenar y persistir
                        _polizas = _polizas
                            .OrderBy(p => int.TryParse(p.FolioPol, out var num) ? num : 999999)
                            .ThenBy(p => p.SerieFolio, StringComparer.OrdinalIgnoreCase)
                            .ThenBy(p => p.ConceptoIdx)
                            .ToList();

                        DbService.GuardarPolizasLote(_polizas);
                        PoblarGridPolizas();
                        RefrescarCalculadosYMetricas();
                        return;
                    }
                }
            }
        }
        else if (colName == "ReglaId")
        {
            int reglaId = 0;
            if (row.Cells["ReglaId"].Value != null && int.TryParse(row.Cells["ReglaId"].Value.ToString(), out int rid))
                reglaId = rid;

            string sf = row.Cells["SerieFolio"].Value?.ToString() ?? "";
            _xmlIndice.TryGetValue(sf, out var info);

            if (reglaId > 0)
            {
                var rSel = _reglas.FirstOrDefault(r => r.Id == reglaId);
                if (rSel != null)
                {
                    row.Cells["CtaIngreso"].Value = rSel.Cuenta;
                    row.Cells["Diario"].Value = rSel.Diario;
                    if (!string.IsNullOrWhiteSpace(rSel.ConceptoPoliza))
                        row.Cells["ConceptoPol"].Value = rSel.ConceptoPoliza;
                }
            }
            else
            {
                string conceptoFila = row.Cells["ConceptoMov"].Value?.ToString() ?? "";
                if (string.IsNullOrWhiteSpace(conceptoFila) && info != null)
                    conceptoFila = info.Descripcion;

                if (!string.IsNullOrWhiteSpace(conceptoFila))
                {
                    var rAuto = AppService.ResolverRegla(conceptoFila, _reglas);
                    if (rAuto != null)
                    {
                        row.Cells["CtaIngreso"].Value = rAuto.Cuenta;
                        row.Cells["Diario"].Value = rAuto.Diario;
                        row.Cells["ConceptoPol"].Value = rAuto.ConceptoPoliza;
                    }
                }
            }
        }
        else if (colName is "ConceptoPol" or "FechaOperacion")
        {
            // Sincronizar automáticamente filas que compartan el mismo Folio de Póliza
            string folioActual = (row.Cells["FolioPol"].Value?.ToString() ?? "").Trim();
            if (!string.IsNullOrEmpty(folioActual))
            {
                string nuevoValor = row.Cells[colName].Value?.ToString() ?? "";
                foreach (DataGridViewRow r in _gridPolizas.Rows)
                {
                    if (r.Index != e.RowIndex && (r.Cells["FolioPol"].Value?.ToString() ?? "").Trim() == folioActual)
                    {
                        r.Cells[colName].Value = nuevoValor;
                    }
                }
            }
        }

        GuardarTodoEnDb();
    }

    private void ConstruirMenuContextualGridPolizas()
    {
        var cms = new ContextMenuStrip { Font = Tema.F(9.5F) };

        var mnuRellenarAbajo = new ToolStripMenuItem(" Rellenar celda hacia abajo (Ctrl+D estilo Excel)");
        mnuRellenarAbajo.Click += (_, _) => AutoCompletarHaciaAbajo();

        var mnuFechaHoy = new ToolStripMenuItem(" Asignar fecha de HOY a todas las filas");
        mnuFechaHoy.Click += (_, _) => AsignarFechaATodas(DateTime.Today.ToString("dd/MM/yyyy"));

        var mnuFechaCelda = new ToolStripMenuItem(" Copiar esta Fecha a toda la columna");
        mnuFechaCelda.Click += (_, _) =>
        {
            if (_gridPolizas.CurrentRow != null)
            {
                string fecha = _gridPolizas.CurrentRow.Cells["FechaOperacion"].Value?.ToString() ?? "";
                if (!string.IsNullOrEmpty(fecha)) AsignarFechaATodas(fecha);
            }
        };

        var mnuRenumerar = new ToolStripMenuItem(" Renumerar Folios de Póliza consecutivamente (1, 2, 3...)");
        mnuRenumerar.Click += (_, _) => RenumerarFoliosConsecutivos();

        var sep1 = new ToolStripSeparator();

        var mnuAplicarReglaSel = new ToolStripMenuItem(" Aplicar Regla de esta celda a todas las filas seleccionadas");
        mnuAplicarReglaSel.Click += (_, _) => AplicarReglaASeleccionadas();

        var mnuCopiarConceptoSel = new ToolStripMenuItem(" Copiar Concepto de Póliza a todas las filas seleccionadas");
        mnuCopiarConceptoSel.Click += (_, _) => CopiarConceptoPolizaASeleccionadas();

        var sep2 = new ToolStripSeparator();

        var mnuBorrarSel = new ToolStripMenuItem(" Borrar contenido de celdas seleccionadas (Supr / Delete)");
        mnuBorrarSel.Click += (_, _) => BorrarCeldasSeleccionadas();

        var mnuExpandirConceptos = new ToolStripMenuItem(" Re-expandir todos los XMLs con múltiples conceptos");
        mnuExpandirConceptos.Click += (_, _) => SincronizarPolizasDesdeXmls();

        cms.Items.Add(mnuRellenarAbajo);
        cms.Items.Add(mnuFechaHoy);
        cms.Items.Add(mnuFechaCelda);
        cms.Items.Add(mnuRenumerar);
        cms.Items.Add(sep1);
        cms.Items.Add(mnuAplicarReglaSel);
        cms.Items.Add(mnuCopiarConceptoSel);
        cms.Items.Add(sep2);
        cms.Items.Add(mnuBorrarSel);
        cms.Items.Add(mnuExpandirConceptos);

        _gridPolizas.ContextMenuStrip = cms;
    }

    private void AutoCompletarHaciaAbajo()
    {
        if (_gridPolizas.CurrentCell == null) return;
        int colIndex = _gridPolizas.CurrentCell.ColumnIndex;
        int rowIndex = _gridPolizas.CurrentCell.RowIndex;
        string colName = _gridPolizas.Columns[colIndex].Name;

        if (colName is "Total" or "SubTotal" or "Iva" or "Receptor" or "CtaBanco" or "Estado" or "ConceptoIdx")
            return;

        object? valOrigen = _gridPolizas.CurrentCell.Value;

        // Si hay celdas seleccionadas en la misma columna, rellenar esas seleccionadas
        var celdasMismaCol = _gridPolizas.SelectedCells.Cast<DataGridViewCell>()
            .Where(c => c.ColumnIndex == colIndex && c.RowIndex != rowIndex)
            .OrderBy(c => c.RowIndex)
            .ToList();

        if (celdasMismaCol.Count > 0)
        {
            foreach (var c in celdasMismaCol) c.Value = valOrigen;
        }
        else
        {
            // Rellenar desde la fila actual hasta el final
            for (int r = rowIndex + 1; r < _gridPolizas.Rows.Count; r++)
            {
                if (!_gridPolizas.Rows[r].IsNewRow)
                    _gridPolizas.Rows[r].Cells[colIndex].Value = valOrigen;
            }
        }

        GuardarTodoEnDb();
        RefrescarCalculadosYMetricas();
    }

    private void AsignarFechaATodas(string fecha)
    {
        _suspendido = true;
        try
        {
            foreach (DataRow r in _dtPolizas.Rows)
            {
                if (r.RowState != DataRowState.Deleted)
                    r["FechaOperacion"] = fecha;
            }
        }
        finally
        {
            _suspendido = false;
        }
        GuardarTodoEnDb();
        RefrescarCalculadosYMetricas();
    }

    private void RenumerarFoliosConsecutivos()
    {
        _suspendido = true;
        try
        {
            // Agrupar por SerieFolio para que los movimientos de una misma factura conserven el mismo folio
            int folio = 1;
            var mapaFolios = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            foreach (DataRow r in _dtPolizas.Rows)
            {
                if (r.RowState == DataRowState.Deleted) continue;
                string sf = (r["SerieFolio"]?.ToString() ?? "").Trim();
                if (string.IsNullOrEmpty(sf)) continue;

                if (!mapaFolios.TryGetValue(sf, out string? folAsignado))
                {
                    folAsignado = (folio++).ToString();
                    mapaFolios[sf] = folAsignado;
                }
                r["FolioPol"] = folAsignado;
            }
        }
        finally
        {
            _suspendido = false;
        }
        GuardarTodoEnDb();
        RefrescarCalculadosYMetricas();
    }

    private void AplicarReglaASeleccionadas()
    {
        if (_gridPolizas.CurrentRow == null) return;
        int rid = int.TryParse(_gridPolizas.CurrentRow.Cells["ReglaId"].Value?.ToString(), out int r) ? r : 0;
        var rSel = _reglas.FirstOrDefault(x => x.Id == rid);

        var filasAfectadas = _gridPolizas.SelectedCells.Cast<DataGridViewCell>()
            .Select(c => c.OwningRow)
            .Distinct()
            .ToList();

        if (filasAfectadas.Count == 0) filasAfectadas.Add(_gridPolizas.CurrentRow);

        foreach (var row in filasAfectadas)
        {
            if (row.IsNewRow) continue;
            row.Cells["ReglaId"].Value = rid;
            if (rSel != null)
            {
                row.Cells["CtaIngreso"].Value = rSel.Cuenta;
                row.Cells["Diario"].Value = rSel.Diario;
                if (!string.IsNullOrWhiteSpace(rSel.ConceptoPoliza))
                    row.Cells["ConceptoPol"].Value = rSel.ConceptoPoliza;
            }
        }

        GuardarTodoEnDb();
        RefrescarCalculadosYMetricas();
    }

    private void CopiarConceptoPolizaASeleccionadas()
    {
        if (_gridPolizas.CurrentRow == null) return;
        string concepto = _gridPolizas.CurrentRow.Cells["ConceptoPol"].Value?.ToString() ?? "";

        var filasAfectadas = _gridPolizas.SelectedCells.Cast<DataGridViewCell>()
            .Select(c => c.OwningRow)
            .Distinct()
            .ToList();

        foreach (var row in filasAfectadas)
        {
            if (!row.IsNewRow) row.Cells["ConceptoPol"].Value = concepto;
        }

        GuardarTodoEnDb();
    }

    private void BorrarCeldasSeleccionadas()
    {
        if (_gridPolizas.SelectedCells.Count == 0) return;

        var celdasEditables = _gridPolizas.SelectedCells.Cast<DataGridViewCell>()
            .Where(c => !c.ReadOnly && !_gridPolizas.Rows[c.RowIndex].IsNewRow)
            .ToList();

        if (celdasEditables.Count == 0) return;

        _suspendido = true;
        try
        {
            foreach (var c in celdasEditables)
            {
                string colName = _gridPolizas.Columns[c.ColumnIndex].Name;

                // Columnas protegidas/calculadas que no deben limpiarse manualmente
                if (colName is "Total" or "SubTotal" or "Iva" or "Receptor" or "CtaBanco" or "Estado" or "ConceptoIdx")
                    continue;

                if (colName == "ReglaId")
                    c.Value = 0;
                else
                    c.Value = "";
            }
        }
        finally
        {
            _suspendido = false;
        }

        GuardarTodoEnDb();
        RefrescarCalculadosYMetricas();
    }

    private void ResaltarEstadoPoliza(object? sender, DataGridViewCellFormattingEventArgs e)
    {
        if (e.RowIndex < 0) return;
        string colName = _gridPolizas.Columns[e.ColumnIndex].Name;

        // Resaltar pólizas unificadas en la columna FolioPol
        if (colName == "FolioPol")
        {
            string folio = (e.Value?.ToString() ?? "").Trim();
            if (!string.IsNullOrEmpty(folio) && _foliosUnificados.Contains(folio))
            {
                e.CellStyle!.BackColor = Tema.Superficie;
                e.CellStyle.ForeColor = Tema.Tinta;
                e.CellStyle.Font = _fontGridBold ??= new Font(_gridPolizas.Font, FontStyle.Bold);
            }
            return;
        }

        if (colName != "Estado" || e.Value == null) return;
        string s = e.Value.ToString() ?? "";
        e.CellStyle!.Font = _fontGridBold ??= new Font(_gridPolizas.Font, FontStyle.Bold);

        if (s.StartsWith("OK") || s == "Lista")
        {
            e.CellStyle.ForeColor = Tema.Tinta;
            e.CellStyle.BackColor = Tema.Papel;
        }
        else if (s.StartsWith("Regla:"))
        {
            e.CellStyle.ForeColor = Tema.Grafito;
            e.CellStyle.BackColor = Tema.Superficie2;
        }
        else if (s == "Sin regla")
        {
            e.CellStyle.ForeColor = Tema.Tinta;
            e.CellStyle.BackColor = Tema.Superficie;
        }
        else if (s.StartsWith("Sin") || s.StartsWith("Falta"))
        {
            e.CellStyle.ForeColor = Tema.Tinta;
            e.CellStyle.BackColor = Tema.Superficie;
        }
    }

    private void MostrarDialogoImportarSeries()
    {
        using var dlg = new Form
        {
            Text = "Importar lista de Series-Folio",
            Size = new Size(560, 500),
            StartPosition = FormStartPosition.CenterParent,
            FormBorderStyle = FormBorderStyle.FixedDialog,
            MaximizeBox = false,
            MinimizeBox = false,
            BackColor = Tema.Papel,
            Font = Tema.F(9.5F)
        };

        var pnlHeader = new Panel
        {
            Dock = DockStyle.Top,
            Height = 72,
            BackColor = Tema.Papel,
            Padding = new Padding(22, 14, 22, 12)
        };
        Tema.LineaInferior(pnlHeader, Tema.Borde);
        var lblTit = new Label
        {
            Text = "Carga o pega la lista de Series-Folio",
            Font = Tema.FB(13F),
            ForeColor = Tema.Tinta,
            AutoSize = true,
            Location = new Point(22, 14)
        };
        var lblSub = new Label
        {
            Text = "Puedes subir un archivo (.txt, .csv) o pegar los folios, uno por renglón.",
            Font = Tema.F(8.5F),
            ForeColor = Tema.Apagado,
            Location = new Point(23, 41),
            AutoSize = true
        };
        pnlHeader.Controls.Add(lblTit);
        pnlHeader.Controls.Add(lblSub);

        var pnlActions = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            Height = 48,
            Padding = new Padding(22, 8, 22, 6),
            BackColor = Tema.Papel
        };
        var btnSubir = CrearBotonAccion("Cargar archivo .txt / .csv", Tema.Papel, Tema.Tinta);
        pnlActions.Controls.Add(btnSubir);

        var txtArea = new TextBox
        {
            Multiline = true,
            ScrollBars = ScrollBars.Vertical,
            Dock = DockStyle.Fill,
            Font = Tema.FM(9.5F),
            BackColor = Tema.Papel,
            ForeColor = Tema.Texto,
            BorderStyle = BorderStyle.FixedSingle,
            PlaceholderText = "Pega aquí tus Series-Folio (ejemplo:\nA-4072\nB-9238\nB-9239\nC-1348)"
        };

        btnSubir.Click += (_, _) =>
        {
            using var ofd = new OpenFileDialog
            {
                Filter = "Archivos de texto (*.txt;*.csv)|*.txt;*.csv|Todos los archivos (*.*)|*.*",
                Title = "Seleccionar archivo de Series-Folio"
            };
            if (ofd.ShowDialog(dlg) == DialogResult.OK)
            {
                txtArea.Text = File.ReadAllText(ofd.FileName);
            }
        };

        var pnlFooter = new Panel
        {
            Dock = DockStyle.Bottom,
            Height = 64,
            BackColor = Tema.Papel,
            Padding = new Padding(22, 14, 22, 14)
        };
        Tema.LineaSuperior(pnlFooter, Tema.Borde);
        var btnImportar = CrearBotonAccion("Procesar e importar", Tema.Tinta, Tema.Papel);
        btnImportar.Location = new Point(238, 14);
        btnImportar.DialogResult = DialogResult.OK;

        var btnCancelar = CrearBotonAccion("Cancelar", Tema.Papel, Tema.Tinta);
        btnCancelar.Location = new Point(420, 14);
        btnCancelar.DialogResult = DialogResult.Cancel;

        pnlFooter.Controls.Add(btnImportar);
        pnlFooter.Controls.Add(btnCancelar);

        var pnlCenter = new Panel { Dock = DockStyle.Fill, Padding = new Padding(22, 12, 22, 10), BackColor = Tema.Papel };
        pnlCenter.Controls.Add(txtArea);

        dlg.Controls.Add(pnlCenter);
        dlg.Controls.Add(pnlActions);
        dlg.Controls.Add(pnlHeader);
        dlg.Controls.Add(pnlFooter);

        Tema.Aplicar(dlg);

        if (dlg.ShowDialog(this) == DialogResult.OK)
        {
            string texto = txtArea.Text;
            if (string.IsNullOrWhiteSpace(texto)) return;

            var lineas = texto.Split(new[] { '\r', '\n', ',', ';' }, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
            var seriesAImportar = new List<string>();
            foreach (var l in lineas)
            {
                string s = l.Trim().Trim('"', '\'');
                if (s.Length == 0 || s.Equals("SerieFolio", StringComparison.OrdinalIgnoreCase) || s.Equals("Folio", StringComparison.OrdinalIgnoreCase))
                    continue;
                if (!seriesAImportar.Contains(s, StringComparer.OrdinalIgnoreCase))
                    seriesAImportar.Add(s);
            }

            if (seriesAImportar.Count == 0)
            {
                MessageBox.Show(this, "No se detectaron series válidas en el texto o archivo proporcionado.", "Importar Series", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            _suspendido = true;
            int agregadas = 0;
            int conXml = 0;
            try
            {
                var existentes = new HashSet<string>(_polizas.Select(p => p.SerieFolio), StringComparer.OrdinalIgnoreCase);
                int folio = _polizas.Count > 0 ? _polizas.Max(p => int.TryParse(p.FolioPol, out var f) ? f : 0) + 1 : 1;
                string hoy = DateTime.Today.ToString("dd/MM/yyyy");

                foreach (string sf in seriesAImportar)
                {
                    if (existentes.Contains(sf)) continue;

                    _xmlIndice.TryGetValue(sf, out var info);
                    if (info != null) conXml++;

                    string folioStr = (folio++).ToString();
                    int numConceptos = (info != null && info.Conceptos.Count > 1) ? info.Conceptos.Count : 1;

                    for (int ci = 0; ci < numConceptos; ci++)
                    {
                        string descConcepto = (info != null && numConceptos > 1) ? info.Conceptos[ci].Descripcion : (info?.Descripcion ?? "");
                        var rAuto = AppService.ResolverRegla(descConcepto, _reglas);

                        _polizas.Add(new PolizaRow
                        {
                            SerieFolio = sf,
                            ConceptoIdx = ci,
                            FechaOperacion = hoy,
                            FolioPol = folioStr,
                            Diario = rAuto?.Diario ?? "",
                            TipoPol = _tipoPolGlobal,
                            ReglaId = 0,
                            ConceptoPol = rAuto?.ConceptoPoliza ?? "",
                            ConceptoMov = descConcepto,
                            CuentaIngreso = rAuto?.Cuenta ?? ""
                        });
                    }

                    agregadas++;
                }

                DbService.GuardarPolizasLote(_polizas);
                PoblarGridPolizas();
                RefrescarCalculadosYMetricas();
            }
            finally
            {
                _suspendido = false;
            }

            MessageBox.Show(this,
                $"Se importaron {agregadas} series-folio exitosamente ({conXml} con XML encontrado en la carpeta).\nFolios de póliza asignados consecutivamente.",
                "Importación de Series", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }

    private async void GenerarTxtContpaqi()
    {
        GuardarTodoEnDb();

        if (_polizas.Count == 0)
        {
            MessageBox.Show(this, "No hay pólizas capturadas para exportar.", "Generar TXT", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        var errores = AppService.Validar(_polizas, _xmlIndice, _tipoPolGlobal);
        if (errores.Count > 0)
        {
            MostrarErroresValidacion(errores);
            _lblStatusText.Text = $"Atención: Hay {errores.Count} detalle(s) por corregir antes de generar el TXT.";
            return;
        }

        string rutaInicial = SesionCliente.CarpetaSalidaSugerida;
        using var dlgGuardar = new SaveFileDialog
        {
            Title = "Guardar el TXT de pólizas para CONTPAQi",
            Filter = "TXT CONTPAQi (*.txt)|*.txt|Todos los archivos (*.*)|*.*",
            FileName = "polizas_importar.txt",
            InitialDirectory = Directory.Exists(rutaInicial) ? rutaInicial : SesionCliente.CarpetaDatos,
            OverwritePrompt = true,
            RestoreDirectory = true
        };
        if (dlgGuardar.ShowDialog(this) != DialogResult.OK)
        {
            _lblStatusText.Text = "Generación cancelada: no se eligió dónde guardar el TXT.";
            return;
        }

        string rutaFinal = dlgGuardar.FileName;
        string rutaTemporal = Path.Combine(AppPaths.BaseDir, "polizas_preview.tmp");

        try
        {
            AppService.GenerarTxt(_polizas, _xmlIndice, _mapaCuentas, _reglas, rutaTemporal, _tipoPolGlobal, _modoMultiConcepto);

            using var preview = new PreviewPolizasForm(_polizas, _xmlIndice, _reglas, rutaTemporal, rutaFinal, _mapaHistorialExportaciones, _tipoPolGlobal);
            var resultadoPreview = preview.ShowDialog(this);

            // El usuario prefirio capturar primero Referencia/Observacion en el ADD.
            if (preview.AbrirMetadatosAdd)
            {
                IrAPestana(7);
                int cargados = _paginaAddMetadata.Precargar(preview.UuidsMetadatos, "la vista previa de pólizas");
                _lblStatusText.Text =
                    $"Metadatos ADD: {cargados} UUID(s) de la vista previa. " +
                    "Elige la empresa, consulta o aplica PROVISION/TRANSFERENCIA; el TXT aún no se generó.";
                return;
            }

            if (resultadoPreview != DialogResult.OK)
            {
                _lblStatusText.Text = "Generación cancelada en la vista previa. No se creó ningún archivo.";
                return;
            }

            // Referencia/Observacion: se capturan al final, ya confirmados los XML a exportar.
            if (preview.UuidsMetadatos.Count > 0)
            {
                using var refDlg = new ReferenciaExportForm(preview.UuidsMetadatos);
                var refResultado = refDlg.ShowDialog(this);

                if (refResultado == DialogResult.Cancel)
                {
                    _lblStatusText.Text = "Exportación cancelada: no se escribió nada en el ADD.";
                    return;
                }

                if (refResultado == DialogResult.OK && refDlg.EscribirEnAdd)
                {
                    var trabajos = preview.UuidsMetadatos
                        .Select(t => new AddTrabajo
                        {
                            Uuid = t.Uuid,
                            SerieFolio = t.SerieFolio,
                            Referencia = refDlg.Referencia,
                            Observacion = refDlg.Observacion
                        })
                        .ToList();

                    try
                    {
                        Cursor = Cursors.WaitCursor;
                        _lblStatusText.Text = $"Escribiendo Referencia/Observación en {refDlg.EmpresaNombre}…";

                        var resultados = await AddMetadataService.ProcesarAsync(
                            trabajos, refDlg.EmpresaGuid, transferencia: false, soloLectura: false);

                        int actualizados = resultados.Count(r => r.Estado is "ACTUALIZADO" or "SIMULADO" or "SIN_CAMBIOS");
                        int conError = resultados.Count(r => r.Estado == "ERROR");
                        _lblStatusText.Text =
                            $"ADD: {actualizados} documento(s) con Referencia/Observación, {conError} con error.";
                    }
                    catch (Exception ex)
                    {
                        var continuar = MessageBox.Show(this,
                            "No se pudo escribir en el ADD:\n" + ex.Message +
                            "\n\n¿Deseas exportar el TXT de todos modos?",
                            "Referencia y observaciones", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                        if (continuar != DialogResult.Yes)
                        {
                            _lblStatusText.Text = "Exportación cancelada: falló la escritura en el ADD.";
                            return;
                        }
                    }
                    finally { Cursor = Cursors.Default; }
                }
            }

            File.Copy(rutaTemporal, rutaFinal, overwrite: true);

            // Registrar pólizas exportadas en el historial para detector de duplicados
            var registrosExportados = new List<RegistroExportacion>();
            string fechaHora = DateTime.Now.ToString("dd/MM/yyyy HH:mm");
            foreach (var p in _polizas)
            {
                if (_xmlIndice.TryGetValue(p.SerieFolio, out var info) && !string.IsNullOrWhiteSpace(info.Uuid))
                {
                    registrosExportados.Add(new RegistroExportacion
                    {
                        Uuid = info.Uuid,
                        SerieFolio = p.SerieFolio,
                        Receptor = info.Receptor,
                        Total = info.Total,
                        FechaExportacion = fechaHora,
                        ArchivoTxt = Path.GetFileName(rutaFinal)
                    });
                }
            }
            DbService.RegistrarExportacion(registrosExportados);
            _mapaHistorialExportaciones = DbService.ObtenerMapaUuidsExportados();

            int totalPolizasUnificadas = _polizas.Select(p => p.FolioPol.Trim()).Distinct().Count();
            _lblStatusText.Text = $"TXT generado: {totalPolizasUnificadas} pólizas ({_polizas.Count} facturas) en {rutaFinal}";

            var abrir = MessageBox.Show(this,
                $"¡Generación completada con éxito!\n\nSe crearon {totalPolizasUnificadas} pólizas contables (conteniendo {_polizas.Count} facturas XML) en formato CONTPAQi®:\n{rutaFinal}\n\nSe registraron {_polizas.Count} comprobante(s) en el historial de exportaciones para prevenir duplicados.\n\n¿Deseas abrir la carpeta del archivo?",
                "Pólizas Generadas", MessageBoxButtons.YesNo, MessageBoxIcon.Information);

            if (abrir == DialogResult.Yes)
            {
                Process.Start(new ProcessStartInfo("explorer.exe", $"/select,\"{rutaFinal}\"") { UseShellExecute = true });
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"Error al generar archivo TXT:\n{ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            try { if (File.Exists(rutaTemporal)) File.Delete(rutaTemporal); } catch { }
        }
    }

    private void MostrarErroresValidacion(List<ErrorValidacion> errores)
    {
        const int maxMostrar = 15;
        var lineas = errores.Take(maxMostrar).Select(e => "  " + e).ToList();
        if (errores.Count > maxMostrar)
            lineas.Add($"… y {errores.Count - maxMostrar} errores más.");

        using var dlg = new Form
        {
            Text = "Detalles requeridos para generar el TXT",
            Size = new Size(580, 400),
            StartPosition = FormStartPosition.CenterParent,
            FormBorderStyle = FormBorderStyle.FixedDialog,
            MaximizeBox = false,
            MinimizeBox = false
        };
        var lista = new ListBox { Dock = DockStyle.Fill, Font = Tema.FM(9.5F), Padding = new Padding(8) };
        lista.Items.AddRange(lineas.ToArray());
        var btnOk = new Button { Text = "Entendido", Dock = DockStyle.Bottom, Height = 36, DialogResult = DialogResult.OK };
        dlg.Controls.Add(lista);
        dlg.Controls.Add(btnOk);
        dlg.ShowDialog(this);
    }

    protected override void OnFormClosed(FormClosedEventArgs e)
    {
        _fontGridBold?.Dispose();
        _fontGridBold = null;
        base.OnFormClosed(e);
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _cerrando = true;
            _tmrAnim?.Dispose();
            _tmrHover?.Dispose();
            _tipBarra?.Dispose();
        }
        base.Dispose(disposing);
    }

    /// <summary>Opcion del combo «Origen de los XML del Visor» en Configuracion.</summary>
    private sealed class OrigenVisorItem
    {
        public string Guid { get; init; } = "";
        public string Texto { get; init; } = "";
        public override string ToString() => Guid.Length == 0 ? Texto : $"ADD · {Texto}";
    }
}
