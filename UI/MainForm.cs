using System.Data;
using System.Diagnostics;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;

namespace XmlToContpaqi;

public sealed partial class MainForm : Form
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

    protected override void OnFormClosed(FormClosedEventArgs e)
    {
        _fontGridBold?.Dispose();
        _fontGridBold = null;
        base.OnFormClosed(e);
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

    /// <summary>Opcion del combo «Origen de los XML del Visor» en Configuracion.</summary>
    private sealed class OrigenVisorItem
    {
        public string Guid { get; init; } = "";
        public string Texto { get; init; } = "";
        public override string ToString() => Guid.Length == 0 ? Texto : $"ADD · {Texto}";
    }
}
