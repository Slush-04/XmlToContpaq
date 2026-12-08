using System.Data;
using System.Diagnostics;
using System.Globalization;

namespace XmlToContpaqi;

/// <summary>
/// Visor de XML (ventana del Contabilizador): concentra los comprobantes de varias carpetas
/// y los ya cargados en el ADD, permite revisarlos y generar los movimientos de la póliza
/// usando la plantilla y el modo elegidos. Los movimientos sin cuenta se resuelven con la
/// cuenta de cuadre y quedan marcados para revisión.
///
/// La plantilla, el modo y la cuenta de cuadre se toman del Contabilizador; aquí solo se
/// muestran como referencia. El detalle del comprobante se abre en una ventana aparte con
/// doble clic sobre el XML.
/// </summary>
public sealed class VisorXmlForm : Form
{
    private const string ClaveCarpetas = "xml_visor_carpetas";

    private readonly Func<IReadOnlyList<CfdiInfo>>? _proveedorIndexados;
    private readonly List<string> _carpetas = new();
    private readonly List<CfdiInfo> _xmls = new();
    private readonly Dictionary<string, CfdiInfo> _porClave = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _cuentasManuales = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, TextBox> _filtros = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, Label> _titulosCol = new(StringComparer.OrdinalIgnoreCase);

    private readonly PlantillaAsiento? _plantilla;
    private readonly ModoGeneracion _modo;
    private readonly string _cuadre;

    private ListBox _lstCarpetas = null!;
    private TextBox _txtBuscar = null!;
    private CheckBox _chkRecursivo = null!;
    private CheckBox _chkIndexados = null!;
    private CheckBox _chkSoloRecibidas = null!;
    private ComboBox _cmbPeriodo = null!;
    private ComboBox _cmbOrigen = null!;
    private ComboBox _cmbFuente = null!;
    private Button _btnFavoritosFuente = null!;
    private Label _lblFuenteInfo = null!;
    private TextBox _txtBuscarRfc = null!, _txtBuscarNombre = null!, _txtBuscarMonto = null!, _txtBuscarTolerancia = null!;
    private ComboBox _cmbBuscarDireccion = null!, _cmbBuscarTipo = null!;
    private Button _btnBuscarFactura = null!, _btnLimpiarBusqueda = null!;
    private TextBox _filtroTotal = null!;
    private Label _lblBusqueda = null!;
    private DataTable _dt = null!;
    private DataGridView _grid = null!;
    private Panel _pnlFiltro = null!;
    private Label _lblResumenGen = null!;
    private Label _lblEstado = null!;
    private Button _btnAgregar = null!, _btnQuitar = null!, _btnRecargar = null!;
    private Button _btnGenerar = null!, _btnDetalle = null!, _btnMetadatos = null!, _btnAbrir = null!, _btnCopiar = null!;

    private bool _ocupado;
    private string _periodoFiltro = "";

    private bool _fuenteEsAdd;
    private string _empresaAddGuid = "";
    private string _empresaAddNombre = "";
    private string _empresaAddRfc = "";
    private readonly Dictionary<string, string> _guidsAdd = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _xmlAdd = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, int> _scoreBusqueda = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _motivoBusqueda = new(StringComparer.OrdinalIgnoreCase);
    private bool _busquedaActiva;

    /// <summary>Asientos generados al presionar «Generar movimientos».</summary>
    public List<AsientoManual> AsientosGenerados { get; } = new();

    /// <summary>Periodo de los asientos generados (para saltar a ese mes en el Contabilizador).</summary>
    public string PeriodoGenerado { get; private set; } = "";

    public VisorXmlForm(
        PlantillaAsiento? plantillaInicial,
        ModoGeneracion modo,
        string cuentaCuadre,
        string periodo,
        int folioInicial,
        Func<IReadOnlyList<CfdiInfo>>? proveedorIndexados = null)
    {
        _proveedorIndexados = proveedorIndexados;
        _plantilla = plantillaInicial;
        _modo = modo;
        _cuadre = cuentaCuadre ?? "";
        _periodoFiltro = PeriodoUtil.Normalizar(periodo);
        _folioInicial = Math.Max(1, folioInicial);

        Text = "Visor de XML · Generar movimientos";
        ClientSize = new Size(1360, 780);
        MinimumSize = new Size(1140, 680);
        StartPosition = FormStartPosition.CenterParent;
        BackColor = Tema.Superficie;
        Font = Tema.F(9F);

        CargarCarpetasGuardadas();

        _dt = new DataTable();
        foreach (string c in new[] { "Sel", "Origen", "Fecha", "Tipo", "SerieFolio", "Emisor", "Rfc", "Receptor", "Total", "Cuenta", "NombreCuenta", "Sim", "Estado", "Motivo", "PeriodoAux", "Ruta", "Uuid", "Score" })
            _dt.Columns.Add(c, c == "Sel" ? typeof(bool) : c == "Total" ? typeof(decimal) : c == "Score" ? typeof(int) : typeof(string));

        // ---------------------------------------------------------------
        // Barra superior: carpetas + filtros
        // ---------------------------------------------------------------
        var pnlTop = new Panel { Dock = DockStyle.Top, Height = 250, BackColor = Tema.Papel, Padding = new Padding(12, 8, 12, 8) };
        Tema.EstilizarTarjeta(pnlTop);

        pnlTop.Controls.Add(Etiqueta("CARPETAS DE XML", 14, 8));
        _lstCarpetas = new ListBox { Location = new Point(14, 28), Size = new Size(300, 104), IntegralHeight = false };
        _lstCarpetas.DoubleClick += (_, _) => AbrirCarpetaListada();
        Tema.EstilizarLista(_lstCarpetas);
        pnlTop.Controls.Add(_lstCarpetas);

        _btnAgregar = Boton("Agregar carpeta…", 322, 28, 130, 30);
        _btnAgregar.Click += (_, _) => AgregarCarpeta();
        _btnQuitar = Boton("Quitar", 322, 64, 130, 30);
        _btnQuitar.Click += (_, _) => QuitarCarpeta();
        _btnRecargar = Boton("Recargar", 322, 100, 130, 30);
        _btnRecargar.Click += (_, _) => Cargar();
        pnlTop.Controls.Add(_btnAgregar);
        pnlTop.Controls.Add(_btnQuitar);
        pnlTop.Controls.Add(_btnRecargar);

        _chkRecursivo = new CheckBox { Text = "Incluir subcarpetas", Checked = true, Location = new Point(470, 32), AutoSize = true, Font = Tema.F(8.5F), ForeColor = Tema.Texto };
        _chkIndexados = new CheckBox { Text = "XMLs ya cargados (índice / ADD)", Location = new Point(470, 58), AutoSize = true, Font = Tema.F(8.5F), ForeColor = Tema.Texto };
        _chkSoloRecibidas = new CheckBox { Text = "Solo recibidas (proveedores)", Checked = true, Location = new Point(470, 84), AutoSize = true, Font = Tema.F(8.5F), ForeColor = Tema.Texto };
        pnlTop.Controls.Add(_chkRecursivo);
        pnlTop.Controls.Add(_chkIndexados);
        pnlTop.Controls.Add(_chkSoloRecibidas);
        _chkRecursivo.CheckedChanged += (_, _) => Cargar();
        _chkIndexados.CheckedChanged += (_, _) => Cargar();
        _chkSoloRecibidas.CheckedChanged += (_, _) => AplicarSeleccionPorFiltros();

        // Resumen de lo que se usará al generar (se define en el Contabilizador).
        var cardResumen = new Panel
        {
            Location = new Point(800, 24), Size = new Size(540, 104),
            BackColor = Tema.Superficie2, Padding = new Padding(12, 8, 12, 8)
        };
        Tema.EstilizarTarjeta(cardResumen);
        _lblResumenGen = new Label { Dock = DockStyle.Fill, Font = Tema.F(8.8F), ForeColor = Tema.Texto };
        cardResumen.Controls.Add(_lblResumenGen);
        cardResumen.Controls.Add(new Label
        {
            Text = "SE GENERARÁ CON · definido en el Contabilizador", Dock = DockStyle.Top, Height = 20,
            Font = Tema.FB(8F), ForeColor = Tema.Apagado
        });
        pnlTop.Controls.Add(cardResumen);

        // Fila de origen de los XML: carpeta del proyecto o empresa favorita del ADD.
        pnlTop.Controls.Add(Etiqueta("FUENTE DE XML", 14, 140));
        _cmbFuente = new ComboBox { Location = new Point(14, 160), Width = 340, DropDownStyle = ComboBoxStyle.DropDownList, Font = Tema.F(8.5F) };
        pnlTop.Controls.Add(_cmbFuente);

        _btnFavoritosFuente = Boton("Favoritos…", 362, 158, 110, 30);
        _btnFavoritosFuente.Click += (_, _) => AdministrarFavoritos();
        pnlTop.Controls.Add(_btnFavoritosFuente);

        _lblFuenteInfo = new Label
        {
            Location = new Point(484, 164), AutoSize = true, Font = Tema.F(8.5F),
            ForeColor = Tema.Apagado, AutoEllipsis = true
        };
        pnlTop.Controls.Add(_lblFuenteInfo);

        // Fila de filtros
        pnlTop.Controls.Add(Etiqueta("PERIODO", 14, 194));
        _cmbPeriodo = new ComboBox { Location = new Point(14, 214), Width = 150, DropDownStyle = ComboBoxStyle.DropDownList, Font = Tema.F(8.5F) };
        _cmbPeriodo.SelectedIndexChanged += PeriodoCambiado;
        pnlTop.Controls.Add(_cmbPeriodo);

        pnlTop.Controls.Add(Etiqueta("ORIGEN", 180, 194));
        _cmbOrigen = new ComboBox { Location = new Point(180, 214), Width = 170, DropDownStyle = ComboBoxStyle.DropDownList, Font = Tema.F(8.5F) };
        _cmbOrigen.Items.Add("Todos");
        _cmbOrigen.SelectedIndex = 0;
        _cmbOrigen.SelectedIndexChanged += (_, _) => AplicarFiltroYCarga();
        pnlTop.Controls.Add(_cmbOrigen);

        pnlTop.Controls.Add(Etiqueta("BUSCAR", 366, 194));
        _txtBuscar = new TextBox
        {
            Location = new Point(366, 214), Width = 520, Font = Tema.F(9.5F),
            PlaceholderText = "Serie-folio, emisor, RFC, receptor…"
        };
        _txtBuscar.TextChanged += (_, _) => AplicarFiltroYCarga();
        pnlTop.Controls.Add(_txtBuscar);

        void AjustarBarra()
        {
            cardResumen.Left = 800;
            cardResumen.Width = Math.Max(260, pnlTop.ClientSize.Width - 812);
            _txtBuscar.Width = Math.Max(240, pnlTop.ClientSize.Width - 382);
        }
        pnlTop.Resize += (_, _) => AjustarBarra();
        AjustarBarra();

        // ---------------------------------------------------------------
        // Centro: solo la lista (el detalle va en ventana aparte)
        // ---------------------------------------------------------------
        var cardLista = new Panel { Dock = DockStyle.Fill, BackColor = Tema.Papel };
        Tema.EstilizarTarjeta(cardLista);
        _pnlFiltro = new Panel { Dock = DockStyle.Top, Height = 48, BackColor = Tema.Papel };

        // Barra de busqueda tipo "Buscar Factura" (RFC, nombre, monto, tolerancia y direccion).
        var pnlBusqueda = new Panel { Dock = DockStyle.Top, Height = 66, BackColor = Tema.Superficie2, Padding = new Padding(10, 6, 10, 4) };
        pnlBusqueda.Controls.Add(new Label
        {
            Text = "BUSCAR FACTURA", Location = new Point(12, 8), AutoSize = true,
            Font = Tema.FB(8F), ForeColor = Tema.Apagado
        });

        pnlBusqueda.Controls.Add(Etiqueta("RFC", 12, 32));
        _txtBuscarRfc = new TextBox { Location = new Point(48, 29), Width = 90, Font = Tema.F(8.7F), PlaceholderText = "RFC" };
        pnlBusqueda.Controls.Add(_txtBuscarRfc);

        pnlBusqueda.Controls.Add(Etiqueta("NOMBRE", 148, 32));
        _txtBuscarNombre = new TextBox { Location = new Point(204, 29), Width = 200, Font = Tema.F(8.7F), PlaceholderText = "Razón social" };
        pnlBusqueda.Controls.Add(_txtBuscarNombre);

        pnlBusqueda.Controls.Add(Etiqueta("MONTO", 414, 32));
        _txtBuscarMonto = new TextBox { Location = new Point(464, 29), Width = 90, Font = Tema.F(8.7F), PlaceholderText = "0.00" };
        pnlBusqueda.Controls.Add(_txtBuscarMonto);

        pnlBusqueda.Controls.Add(Etiqueta("TOL.", 564, 32));
        _txtBuscarTolerancia = new TextBox { Location = new Point(600, 29), Width = 58, Font = Tema.F(8.7F), Text = "1.00" };
        pnlBusqueda.Controls.Add(_txtBuscarTolerancia);

        _cmbBuscarDireccion = new ComboBox { Location = new Point(668, 28), Width = 140, DropDownStyle = ComboBoxStyle.DropDownList, Font = Tema.F(8.5F) };
        _cmbBuscarDireccion.Items.AddRange(new object[] { "Ambas partes", "Me pagaron", "Yo pagué" });
        _cmbBuscarDireccion.SelectedIndex = 0;
        pnlBusqueda.Controls.Add(_cmbBuscarDireccion);

        _cmbBuscarTipo = new ComboBox { Location = new Point(818, 28), Width = 100, DropDownStyle = ComboBoxStyle.DropDownList, Font = Tema.F(8.5F) };
        _cmbBuscarTipo.Items.AddRange(new object[] { "Todos", "Ingreso (I)", "Egreso (E)", "Pago (P)" });
        _cmbBuscarTipo.SelectedIndex = 0;
        pnlBusqueda.Controls.Add(_cmbBuscarTipo);

        _btnBuscarFactura = Boton("Buscar", 928, 26, 88, 30);
        Tema.EstilizarBoton(_btnBuscarFactura, primario: true);
        _btnBuscarFactura.Click += (_, _) => BuscarFactura();
        pnlBusqueda.Controls.Add(_btnBuscarFactura);

        _btnLimpiarBusqueda = Boton("Limpiar", 1022, 26, 80, 30);
        _btnLimpiarBusqueda.Click += (_, _) => LimpiarBusqueda();
        pnlBusqueda.Controls.Add(_btnLimpiarBusqueda);

        _lblBusqueda = new Label
        {
            Location = new Point(1112, 32), AutoSize = true, Font = Tema.F(8.3F),
            ForeColor = Tema.Apagado, AutoEllipsis = true
        };
        pnlBusqueda.Controls.Add(_lblBusqueda);

        ConstruirGridXml();
        cardLista.Controls.Add(_grid);
        cardLista.Controls.Add(_pnlFiltro);
        cardLista.Controls.Add(pnlBusqueda);
        cardLista.Controls.Add(Titulo("XML DISPONIBLES · marca los que quieras provisionar · doble clic para ver el detalle"));

        // ---------------------------------------------------------------
        // Acciones
        // ---------------------------------------------------------------
        var pnlAcciones = new TableLayoutPanel
        {
            Dock = DockStyle.Bottom, Height = 58, ColumnCount = 2, RowCount = 1,
            BackColor = Tema.Superficie, Padding = new Padding(0, 12, 0, 0)
        };
        pnlAcciones.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
        pnlAcciones.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

        _lblEstado = new Label
        {
            Dock = DockStyle.Fill, Text = "Agrega carpetas de XML o carga los ya indexados.",
            TextAlign = ContentAlignment.MiddleLeft, Font = Tema.F(8.5F), ForeColor = Tema.Apagado, AutoEllipsis = true
        };

        var flujo = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, FlowDirection = FlowDirection.LeftToRight, WrapContents = false, BackColor = Tema.Superficie };
        _btnGenerar = Boton("Generar movimientos", 0, 0, 190, 32);
        Tema.EstilizarBoton(_btnGenerar, primario: true);
        _btnGenerar.Click += (_, _) => Generar();
        _btnDetalle = Boton("Ver detalle", 0, 0, 110, 32);
        _btnDetalle.Click += (_, _) => AbrirDetalleSeleccionado();
        _btnMetadatos = Boton("Enviar UUID a Metadatos ADD", 0, 0, 205, 32);
        _btnMetadatos.Click += (_, _) => EnviarAMetadatos();
        _btnAbrir = Boton("Abrir XML", 0, 0, 96, 32);
        _btnAbrir.Click += (_, _) => AbrirXmlSeleccionado();
        _btnCopiar = Boton("Copiar UUID", 0, 0, 108, 32);
        _btnCopiar.Click += (_, _) => CopiarUuid();
        flujo.Controls.Add(_btnGenerar);
        flujo.Controls.Add(_btnDetalle);
        flujo.Controls.Add(_btnMetadatos);
        flujo.Controls.Add(_btnAbrir);
        flujo.Controls.Add(_btnCopiar);

        pnlAcciones.Controls.Add(_lblEstado, 0, 0);
        pnlAcciones.Controls.Add(flujo, 1, 0);

        Controls.Add(cardLista);
        Controls.Add(pnlAcciones);
        Controls.Add(pnlTop);

        Tema.Aplicar(this);
        CargarFuentes();
        RefrescarListaCarpetas();
        InicializarResumen();
        ActualizarHabilitados();
        Shown += (_, _) => { if (_dt.Rows.Count == 0) Cargar(); };
    }

    private readonly int _folioInicial;

    // -----------------------------------------------------------------------
    // Construcción
    // -----------------------------------------------------------------------

    private DataGridView ConstruirGridXml()
    {
        _grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            AutoGenerateColumns = false,
            BackgroundColor = Tema.Papel,
            RowHeadersVisible = false,
            ColumnHeadersVisible = false,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            MultiSelect = true,
            EditMode = DataGridViewEditMode.EditOnKeystrokeOrF2
        };

        _grid.Columns.Add(new DataGridViewCheckBoxColumn { DataPropertyName = "Sel", Name = "Sel", HeaderText = "", Width = 32 });
        AgregarCol("Origen", "Origen", 100, true);
        AgregarCol("Fecha", "Fecha", 78, true);
        AgregarCol("Tipo", "Tipo", 42, true);
        AgregarCol("SerieFolio", "Serie-Folio", 98, true);
        AgregarCol("Emisor", "Emisor", 190, true);
        AgregarCol("Rfc", "RFC emisor", 100, true);
        AgregarCol("Receptor", "Receptor", 160, true);
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            DataPropertyName = "Total", Name = "Total", HeaderText = "Total", Width = 90, ReadOnly = true,
            DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleRight, Format = "N2" }
        });
        AgregarCol("Cuenta", "Cuenta abono", 118, false);
        AgregarCol("NombreCuenta", "Nombre de la cuenta", 170, true);
        AgregarCol("Sim", "Sim.", 46, true);
        AgregarCol("Estado", "Estado", 110, true);
        AgregarCol("Motivo", "Coincidencia", 190, true);
        AgregarCol("Ruta", "Ruta", 100, true, visible: false);
        AgregarCol("Uuid", "Uuid", 100, true, visible: false);
        AgregarCol("Score", "Score", 50, true, visible: false);
        _grid.Columns["Uuid"]!.Name = "Uuid";

        _grid.DataSource = _dt;
        CuentasDisponibles.Habilitar(_grid, "Cuenta");
        _grid.SelectionChanged += (_, _) => ActualizarHabilitados();
        _grid.CellDoubleClick += (_, e) =>
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0) return;
            string col = _grid.Columns[e.ColumnIndex].Name;
            if (col is "Cuenta" or "Sel") return; // deja editar la cuenta / marcar el XML
            AbrirDetalle(e.RowIndex);
        };
        _grid.CellEndEdit += (_, e) =>
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0) return;
            if (_grid.Columns[e.ColumnIndex].Name != "Cuenta") return;
            var row = _grid.Rows[e.RowIndex];
            string uuid = row.Cells["Uuid"].Value?.ToString() ?? "";
            string cuenta = CuentasDisponibles.SoloCodigo(row.Cells["Cuenta"].Value?.ToString());
            row.Cells["Cuenta"].Value = cuenta;
            row.Cells["NombreCuenta"].Value = NombreCuenta(cuenta);
            row.Cells["Sim"].Value = "-";
            row.Cells["Estado"].Value = cuenta.Length > 0 ? "Manual" : "Cuadre";
            if (uuid.Length > 0 && cuenta.Length > 0) _cuentasManuales.Add(uuid);
        };
        _grid.ColumnWidthChanged += (_, _) => SincronizarFiltroColumnas();
        _grid.Resize += (_, _) => SincronizarFiltroColumnas();
        _grid.Scroll += (_, _) => SincronizarFiltroColumnas();
        return _grid;
    }

    private void AgregarCol(string prop, string header, int ancho, bool soloLectura, bool visible = true)
    {
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            DataPropertyName = prop, Name = prop, HeaderText = header, Width = ancho,
            ReadOnly = soloLectura, Visible = visible
        });
    }

    /// <summary>Crea los títulos y las cajas de filtro por columna (debajo de los títulos).</summary>
    private void CrearFiltroColumnas()
    {
        if (_pnlFiltro.Controls.Count > 0) return;
        foreach (DataGridViewColumn col in _grid.Columns)
        {
            if (!col.Visible) continue;

            var lbl = new Label { Text = col.HeaderText, AutoSize = false, Height = 18, Font = Tema.FB(7.8F), ForeColor = Tema.Apagado, TextAlign = ContentAlignment.MiddleLeft };
            _pnlFiltro.Controls.Add(lbl);
            _titulosCol[col.Name] = lbl;

            // Filtro especial para el importe Total (admite =, >, < y rangos).
            if (col.Name == "Total")
            {
                var tbTotal = new TextBox
                {
                    Height = 22, Font = Tema.F(8.3F), BorderStyle = BorderStyle.FixedSingle,
                    PlaceholderText = "=, >100, 100-500"
                };
                tbTotal.TextChanged += (_, _) => AplicarFiltroYCarga();
                _pnlFiltro.Controls.Add(tbTotal);
                _filtroTotal = tbTotal;
                continue;
            }

            // Solo las columnas de texto tienen caja de filtro.
            if (_dt.Columns[col.Name]?.DataType == typeof(string))
            {
                var tb = new TextBox { Height = 22, Font = Tema.F(8.3F), BorderStyle = BorderStyle.FixedSingle };
                tb.TextChanged += (_, _) => AplicarFiltroYCarga();
                _pnlFiltro.Controls.Add(tb);
                _filtros[col.Name] = tb;
            }
        }
        SincronizarFiltroColumnas();
    }

    private void SincronizarFiltroColumnas()
    {
        if (_grid == null || _pnlFiltro == null) return;
        foreach (DataGridViewColumn col in _grid.Columns)
        {
            if (!col.Visible) continue;
            var rect = _grid.GetColumnDisplayRectangle(col.Index, false);
            int x = _grid.Left + rect.X;
            int ancho = Math.Max(24, rect.Width - 2);

            if (_titulosCol.TryGetValue(col.Name, out var lbl))
            {
                if (col.Name == "Sel") lbl.Text = "";
                lbl.SetBounds(x, 1, ancho, 18);
            }
            if (_filtros.TryGetValue(col.Name, out var tb))
            {
                if (col.Name == "Sel") { tb.Visible = false; continue; }
                tb.SetBounds(x, 20, ancho, 22);
            }
            if (col.Name == "Total" && _filtroTotal != null)
                _filtroTotal.SetBounds(x, 20, ancho, 22);
        }
    }

    // -----------------------------------------------------------------------
    // Encabezado / resumen de generación
    // -----------------------------------------------------------------------

    private void InicializarResumen()
    {
        string plantilla = _plantilla?.Nombre ?? "(sin plantilla)";
        string modo = _modo switch
        {
            ModoGeneracion.UnaSola => "Un solo asiento (todo)",
            ModoGeneracion.PorProveedor => "Una póliza por proveedor",
            _ => "Un asiento por factura"
        };
        string cuadre = _cuadre.Length > 0
            ? $"{_cuadre}{(NombreCuenta(_cuadre) is { Length: > 0 } n ? " · " + n : "")}"
            : "(no configurada: los XML sin proveedor se omitirán)";

        _lblResumenGen.Text = $"Plantilla: {plantilla}\r\nModo: {modo}\r\nCuenta de cuadre: {cuadre}";
        _lblResumenGen.ForeColor = _plantilla != null && _plantilla.EsPlantillaXml ? Tema.Texto : Tema.Tinta;
    }

    // -----------------------------------------------------------------------
    // Carpetas
    // -----------------------------------------------------------------------

    private void CargarCarpetasGuardadas()
    {
        string guardadas = DbService.ObtenerConfig(ClaveCarpetas, "");
        foreach (string linea in (guardadas ?? "").Replace("\r", "").Split('\n'))
        {
            string ruta = linea.Trim();
            if (ruta.Length > 0 && !_carpetas.Contains(ruta, StringComparer.OrdinalIgnoreCase))
                _carpetas.Add(ruta);
        }
        string porDefecto = SesionCliente.CarpetaXmlDefecto;
        if (Directory.Exists(porDefecto) && !_carpetas.Contains(porDefecto, StringComparer.OrdinalIgnoreCase))
            _carpetas.Insert(0, porDefecto);
    }

    private void GuardarCarpetas() { try { DbService.GuardarConfig(ClaveCarpetas, string.Join("\n", _carpetas)); } catch { } }

    private void RefrescarListaCarpetas()
    {
        _lstCarpetas.BeginUpdate();
        _lstCarpetas.Items.Clear();
        foreach (string c in _carpetas) _lstCarpetas.Items.Add(c);
        _lstCarpetas.EndUpdate();
        if (_lstCarpetas.Items.Count > 0 && _lstCarpetas.SelectedIndex < 0) _lstCarpetas.SelectedIndex = 0;
    }

    private void AgregarCarpeta()
    {
        using var dlg = new FolderBrowserDialog
        {
            Description = "Carpeta con XML (puedes agregar varias)",
            UseDescriptionForTitle = true,
            SelectedPath = Directory.Exists(SesionCliente.CarpetaXmlDefecto) ? SesionCliente.CarpetaXmlDefecto : ""
        };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        if (!_carpetas.Contains(dlg.SelectedPath, StringComparer.OrdinalIgnoreCase))
        {
            _carpetas.Add(dlg.SelectedPath);
            GuardarCarpetas();
            RefrescarListaCarpetas();
            _lstCarpetas.SelectedItem = dlg.SelectedPath;
        }
        Cargar();
    }

    private void QuitarCarpeta()
    {
        if (_lstCarpetas.SelectedItem is not string ruta) return;
        _carpetas.RemoveAll(c => c.Equals(ruta, StringComparison.OrdinalIgnoreCase));
        GuardarCarpetas();
        RefrescarListaCarpetas();
        Cargar();
    }

    private void AbrirCarpetaListada()
    {
        if (_lstCarpetas.SelectedItem is not string ruta || !Directory.Exists(ruta)) return;
        try { Process.Start(new ProcessStartInfo(ruta) { UseShellExecute = true }); } catch { }
    }

    // -----------------------------------------------------------------------
    // Carga y filtros
    // -----------------------------------------------------------------------

    private async void Cargar()
    {
        if (_ocupado || IsDisposed) return;
        if (_fuenteEsAdd) { await CargarAddAsync(); return; }
        CargarCarpetas();
    }

    private void CargarCarpetas()
    {
        if (_ocupado || IsDisposed) return;
        SetOcupado(true, "Leyendo XML…");
        try
        {
            var encontrados = new List<(CfdiInfo Info, string Origen)>();
            var uuids = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            bool recursivo = _chkRecursivo.Checked;

            foreach (string carpeta in _carpetas)
            {
                if (!Directory.Exists(carpeta)) continue;
                string origen = NombreCorto(carpeta);
                foreach (var info in CopiadoraXmlService.CargarXmls(carpeta, recursivo))
                {
                    if (!string.IsNullOrWhiteSpace(info.Uuid) && !uuids.Add(info.Uuid)) continue;
                    encontrados.Add((info, origen));
                }
            }

            if (_chkIndexados.Checked && _proveedorIndexados != null)
                foreach (var info in _proveedorIndexados())
                {
                    if (!string.IsNullOrWhiteSpace(info.Uuid) && !uuids.Add(info.Uuid)) continue;
                    encontrados.Add((info, "Indexados"));
                }

            encontrados = encontrados.OrderBy(x => x.Info.Fecha ?? DateTime.MinValue)
                                     .ThenBy(x => x.Info.SerieFolio, StringComparer.OrdinalIgnoreCase)
                                     .ToList();

            _xmls.Clear();
            _porClave.Clear();
            _guidsAdd.Clear();
            _xmlAdd.Clear();
            _dt.Rows.Clear();
            _busquedaActiva = false;
            _scoreBusqueda.Clear();
            _motivoBusqueda.Clear();
            _lblBusqueda.Text = "";
            foreach (var (info, origen) in encontrados)
                AgregarFila(info, origen);

            RefrescarPeriodos();
            RefrescarOrigenes();
            if (_filtros.Count == 0) CrearFiltroColumnas();
            RefrescarMatches();
            AplicarFiltroYCarga();

            Estado(_dt.Rows.Count == 0
                ? "No se encontraron XML. Agrega una carpeta o revisa la ruta."
                : $"{_dt.Rows.Count} XML disponibles.", _dt.Rows.Count == 0);
        }
        catch (Exception ex) { Estado("No se pudieron leer los XML: " + ex.Message, true); }
        finally { SetOcupado(false); }
        ActualizarHabilitados();
    }

    private void AgregarFila(CfdiInfo info, string origen)
    {
        _xmls.Add(info);
        _porClave[ClaveDe(info)] = info;

        var row = _dt.NewRow();
        row["Sel"] = false;
        row["Origen"] = origen;
        row["Fecha"] = info.Fecha?.ToString("dd/MM/yyyy") ?? "";
        row["Tipo"] = info.TipoComprobante;
        row["SerieFolio"] = info.SerieFolio;
        row["Emisor"] = info.NombreEmisor;
        row["Rfc"] = info.RfcEmisor;
        row["Receptor"] = info.ReceptorMostrado;
        row["Total"] = info.Total;
        row["Cuenta"] = "";
        row["NombreCuenta"] = "";
        row["Sim"] = "";
        row["Estado"] = "";
        row["Motivo"] = "";
        row["PeriodoAux"] = PeriodoUtil.Etiqueta(PeriodoUtil.DeFecha(info.Fecha));
        row["Ruta"] = info.RutaXml;
        row["Uuid"] = info.Uuid;
        row["Score"] = 0;
        _dt.Rows.Add(row);
    }

    /// <summary>Convierte un documento del ADD en la informacion que usa el visor.</summary>
    private static CfdiInfo AInfoAdd(AddDocumento d) => new()
    {
        Uuid = d.Uuid,
        SerieFolio = d.SerieFolio,
        Fecha = d.Fecha,
        TotalTexto = string.IsNullOrWhiteSpace(d.Total) ? "0" : d.Total,
        SubTotalTexto = string.IsNullOrWhiteSpace(d.Total) ? "0" : d.Total,
        TipoComprobante = MapearTipoComprobante(d.TipoComprobante),
        RfcEmisor = d.RfcEmisor,
        NombreEmisor = d.NombreEmisor,
        RfcReceptor = d.RfcReceptor,
        NombreReceptor = d.NombreReceptor,
        Receptor = d.NombreReceptor,
        RutaXml = "",
        Descripcion = d.NombreEmisor
    };

    private static string MapearTipoComprobante(string tipo)
    {
        string t = (tipo ?? "").Trim();
        if (t.Length == 0) return "";
        return t.ToLowerInvariant() switch
        {
            "ingreso" => "I",
            "egreso" => "E",
            "traslado" => "T",
            "pago" => "P",
            "nomina" => "N",
            "nómina" => "N",
            _ => t.Length == 1 ? t.ToUpperInvariant() : t
        };
    }

    private async Task CargarAddAsync()
    {
        if (string.IsNullOrWhiteSpace(_empresaAddGuid))
        {
            Estado("Elige una empresa favorita del ADD (botón Favoritos…).", true);
            return;
        }

        SetOcupado(true, "Consultando documentos del ADD…");
        try
        {
            DateTime? desde = null, hasta = null;
            if (PeriodoUtil.Rango(_periodoFiltro, out var d, out var h))
            {
                desde = d;
                hasta = h;
            }

            var listado = await AddMetadataService.ListarDocumentosAsync(
                _empresaAddGuid, desde, hasta, maxDocumentos: 2000);
            var docs = listado.Documentos;
            if (IsDisposed) return;

            _xmls.Clear();
            _porClave.Clear();
            _guidsAdd.Clear();
            _xmlAdd.Clear();
            _dt.Rows.Clear();
            _busquedaActiva = false;
            _scoreBusqueda.Clear();
            _motivoBusqueda.Clear();
            _lblBusqueda.Text = "";

            foreach (var doc in docs.OrderByDescending(x => x.Fecha ?? DateTime.MinValue)
                                    .ThenBy(x => x.SerieFolio, StringComparer.OrdinalIgnoreCase))
            {
                var info = AInfoAdd(doc);
                if (info.Uuid.Length > 0 && doc.GuidDocument.Length > 0)
                    _guidsAdd[info.Uuid] = doc.GuidDocument;
                AgregarFila(info, $"ADD · {_empresaAddNombre}");
            }

            RefrescarOrigenes();
            if (_filtros.Count == 0) CrearFiltroColumnas();
            RefrescarMatches();
            AplicarFiltroYCarga();

            string aviso = listado.Mensaje;
            if (aviso.Length == 0 && listado.Truncado)
                aviso = "Hay más XML de los que se listan; se muestran los más recientes.";

            Estado(_dt.Rows.Count == 0
                ? (listado.Incompleto && aviso.Length > 0
                    ? aviso
                    : $"No hay XML en {(_periodoFiltro.Length > 0 ? PeriodoUtil.Etiqueta(_periodoFiltro) : "el ADD")} para {_empresaAddNombre}.")
                : $"{_dt.Rows.Count} XML del ADD · {_empresaAddNombre}." +
                  (aviso.Length > 0 ? " " + aviso : ""),
                _dt.Rows.Count == 0);
        }
        catch (Exception ex)
        {
            Estado("No se pudo consultar el ADD: " + ex.Message, true);
        }
        finally
        {
            SetOcupado(false);
            ActualizarHabilitados();
        }
    }

    /// <summary>
    /// Descarga del ADD el XML de los comprobantes marcados y lo lee para tener
    /// subtotal, IVA y conceptos reales. Si un XML falla, se conserva el metadato.
    /// </summary>
    private async Task<List<CfdiInfo>> ResolverXmlsAddAsync(List<CfdiInfo> seleccionados)
    {
        var guids = seleccionados
            .Where(x => _guidsAdd.ContainsKey(x.Uuid))
            .Select(x => _guidsAdd[x.Uuid])
            .Where(g => g.Length > 0)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToList();
        if (guids.Count == 0) return seleccionados;

        SetOcupado(true, $"Descargando {guids.Count} XML del ADD…");
        try
        {
            var xmls = await AddMetadataService.ObtenerXmlsAsync(_empresaAddGuid, guids);
            if (xmls.Count == 0) return seleccionados;

            foreach (var kv in xmls) _xmlAdd[kv.Key] = kv.Value;

            var resultado = new List<CfdiInfo>(seleccionados.Count);
            foreach (var info in seleccionados)
            {
                if (_guidsAdd.TryGetValue(info.Uuid, out var guidDoc) &&
                    xmls.TryGetValue(guidDoc, out var xml) && xml.Length > 0)
                {
                    try
                    {
                        var real = AppService.LeerCfdiTexto(xml, info.RutaXml);
                        if (real != null)
                        {
                            resultado.Add(real);
                            continue;
                        }
                    }
                    catch { /* si el XML no se puede leer, se usa el metadato */ }
                }
                resultado.Add(info);
            }
            return resultado;
        }
        catch (Exception ex)
        {
            Estado("No se pudieron descargar los XML del ADD: " + ex.Message + " Se usará el total del índice.", true);
            return seleccionados;
        }
        finally { SetOcupado(false); }
    }

    private void RefrescarPeriodos()
    {
        var valores = _xmls.Select(x => PeriodoUtil.DeFecha(x.Fecha)).Where(p => p.Length > 0)
            .Distinct(StringComparer.OrdinalIgnoreCase).OrderByDescending(p => p, StringComparer.OrdinalIgnoreCase).ToList();
        if (_periodoFiltro.Length > 0 && !valores.Contains(_periodoFiltro, StringComparer.OrdinalIgnoreCase))
            valores.Insert(0, _periodoFiltro);

        _cmbPeriodo.SelectedIndexChanged -= PeriodoCambiado;
        _cmbPeriodo.BeginUpdate();
        _cmbPeriodo.Items.Clear();
        _cmbPeriodo.Items.Add(new PeriodoItem { Valor = "" });
        foreach (string p in valores) _cmbPeriodo.Items.Add(new PeriodoItem { Valor = p });
        int idx = 0;
        for (int i = 1; i < _cmbPeriodo.Items.Count; i++)
            if (_cmbPeriodo.Items[i] is PeriodoItem it && it.Valor.Equals(_periodoFiltro, StringComparison.OrdinalIgnoreCase)) { idx = i; break; }
        _cmbPeriodo.SelectedIndex = idx;
        _periodoFiltro = (_cmbPeriodo.SelectedItem as PeriodoItem)?.Valor ?? "";
        _cmbPeriodo.SelectedIndexChanged += PeriodoCambiado;
        _cmbPeriodo.EndUpdate();
    }

    private void PeriodoCambiado(object? sender, EventArgs e)
    {
        _periodoFiltro = (_cmbPeriodo.SelectedItem as PeriodoItem)?.Valor ?? "";
        if (_fuenteEsAdd) Cargar();
        else AplicarFiltroYCarga();
    }

    /// <summary>Periodos disponibles para el ADD (ultimos 60 meses + todos).</summary>
    private void PrepararPeriodosAdd()
    {
        _cmbPeriodo.SelectedIndexChanged -= PeriodoCambiado;
        _cmbPeriodo.BeginUpdate();
        try
        {
            _cmbPeriodo.Items.Clear();
            _cmbPeriodo.Items.Add(new PeriodoItem { Valor = "" });

            string actual = PeriodoUtil.Normalizar(_periodoFiltro);

            string p = PeriodoUtil.Actual();
            for (int i = 0; i < 60; i++)
            {
                _cmbPeriodo.Items.Add(new PeriodoItem { Valor = p });
                p = PeriodoUtil.Desplazar(p, -1);
            }

            int idx = 0;
            if (actual.Length > 0)
                for (int i = 1; i < _cmbPeriodo.Items.Count; i++)
                    if (_cmbPeriodo.Items[i] is PeriodoItem it &&
                        it.Valor.Equals(actual, StringComparison.OrdinalIgnoreCase))
                    { idx = i; break; }

            _cmbPeriodo.SelectedIndex = idx;
            _periodoFiltro = (_cmbPeriodo.SelectedItem as PeriodoItem)?.Valor ?? "";
        }
        finally
        {
            _cmbPeriodo.EndUpdate();
            _cmbPeriodo.SelectedIndexChanged += PeriodoCambiado;
        }
    }

    // -----------------------------------------------------------------------
    // Fuente de los XML: carpeta del proyecto o empresa del ADD
    // -----------------------------------------------------------------------

    /// <summary>
    /// Llena el combo de fuentes. Con favoritas guardadas no consulta el ADD; si no hay
    /// ninguna marcada, lista todas las empresas del ADD para que la opción siempre esté
    /// disponible (la consulta se hace en segundo plano y se reutiliza durante la sesión).
    /// </summary>
    private void CargarFuentes()
    {
        string origen = VisorOrigenConfig.Origen;
        var favoritas = VisorOrigenConfig.Favoritas;

        bool encontrada = LlenarFuentes(favoritas, origen, false);

        if (favoritas.Count == 0)
        {
            _lblFuenteInfo.Text = "Sin favoritas · buscando empresas del ADD…";
            _ = CargarFuentesDesdeAddAsync(origen);
            return;
        }

        // La empresa guardada dejo de estar disponible: se vuelve a la carpeta del proyecto.
        if (!encontrada && !origen.Equals(VisorOrigenConfig.OrigenCarpeta, StringComparison.OrdinalIgnoreCase))
            VisorOrigenConfig.GuardarOrigen(VisorOrigenConfig.OrigenCarpeta);
    }

    private bool LlenarFuentes(IReadOnlyList<AddEmpresa> empresas, string origen, bool sinFavoritas)
    {
        _cmbFuente.SelectedIndexChanged -= FuenteCambiada;
        _cmbFuente.BeginUpdate();
        bool encontrada = false;
        try
        {
            _cmbFuente.Items.Clear();
            _cmbFuente.Items.Add(new FuenteItem
            {
                Guid = "",
                Nombre = "Carpeta del proyecto",
                EsCarpeta = true
            });

            FuenteItem? seleccionada = null;
            foreach (var emp in empresas.OrderBy(e => e.Nombre, StringComparer.OrdinalIgnoreCase))
            {
                var item = new FuenteItem
                {
                    Guid = emp.Guid,
                    Nombre = string.IsNullOrWhiteSpace(emp.Rfc) ? emp.Nombre : $"{emp.Nombre} · {emp.Rfc}",
                    Rfc = emp.Rfc
                };
                _cmbFuente.Items.Add(item);
                if (origen.Equals(emp.Guid, StringComparison.OrdinalIgnoreCase))
                    seleccionada = item;
            }

            encontrada = seleccionada != null;
            _cmbFuente.SelectedItem = seleccionada ?? _cmbFuente.Items[0];
        }
        finally
        {
            _cmbFuente.EndUpdate();
            _cmbFuente.SelectedIndexChanged += FuenteCambiada;
        }

        AplicarFuente();

        if (sinFavoritas)
            _lblFuenteInfo.Text += " · sin favoritas: se listan todas las del ADD";

        return encontrada;
    }

    private async Task CargarFuentesDesdeAddAsync(string origen)
    {
        try
        {
            var empresas = await VisorOrigenConfig.CatalogoAddAsync();
            if (IsDisposed) return;

            // Si mientras tanto se marcaron favoritas, esa lista manda.
            if (VisorOrigenConfig.Favoritas.Count > 0) return;

            if (empresas.Count == 0)
            {
                _lblFuenteInfo.Text = "Carpeta del proyecto · el ADD no devolvió empresas.";
                return;
            }

            bool encontrada = LlenarFuentes(empresas, origen, true);

            // La empresa guardada no existe en el ADD: se vuelve a la carpeta del proyecto.
            if (!encontrada && !origen.Equals(VisorOrigenConfig.OrigenCarpeta, StringComparison.OrdinalIgnoreCase))
                VisorOrigenConfig.GuardarOrigen(VisorOrigenConfig.OrigenCarpeta);

            // Si la empresa guardada quedó seleccionada, se cargan sus XML ahora que el
            // combo ya tiene la lista completa.
            if (_fuenteEsAdd) Cargar();
        }
        catch (Exception ex)
        {
            if (!IsDisposed)
                _lblFuenteInfo.Text = "Carpeta del proyecto · no se pudieron leer las empresas del ADD: " + ex.Message;
        }
    }

    private void FuenteCambiada(object? sender, EventArgs e)
    {
        if (_cmbFuente.SelectedItem is not FuenteItem item) return;

        if (item.EsCarpeta && !VisorOrigenConfig.EsCarpeta)
            VisorOrigenConfig.GuardarOrigen(VisorOrigenConfig.OrigenCarpeta);
        else if (!item.EsCarpeta && !item.Guid.Equals(_empresaAddGuid, StringComparison.OrdinalIgnoreCase))
            VisorOrigenConfig.GuardarOrigen(item.Guid);

        AplicarFuente();
        Cargar();
    }

    /// <summary>Activa las carpetas o la empresa del ADD según la fuente elegida.</summary>
    private void AplicarFuente()
    {
        var item = _cmbFuente.SelectedItem as FuenteItem;
        bool esAdd = item != null && !item.EsCarpeta;

        _fuenteEsAdd = esAdd;
        _empresaAddGuid = esAdd ? item!.Guid : "";
        _empresaAddNombre = esAdd ? item!.Nombre : "";
        _empresaAddRfc = esAdd ? item!.Rfc : "";

        bool carpetas = !esAdd;
        _lstCarpetas.Enabled = carpetas;
        _btnAgregar.Enabled = carpetas;
        _btnQuitar.Enabled = carpetas;
        _chkRecursivo.Enabled = carpetas;
        _chkIndexados.Enabled = carpetas;

        if (esAdd)
        {
            _lblFuenteInfo.Text = $"XML ya cargados en el ADD · {item!.Nombre}";
            PrepararPeriodosAdd();
        }
        else
        {
            _lblFuenteInfo.Text = _carpetas.Count == 0
                ? "Sin carpetas: agrega una carpeta con XML."
                : $"{_carpetas.Count} carpeta(s) de XML.";
        }
    }

    private void AdministrarFavoritos()
    {
        using var dlg = new EmpresasFavoritasForm();
        dlg.ShowDialog(this);

        string anterior = _empresaAddGuid;
        CargarFuentes();

        // Si la empresa seleccionada dejó de ser favorita (y aún quedan favoritas),
        // vuelve a carpetas. Sin favoritas, la carga completa del ADD decide si existe.
        if (!_fuenteEsAdd && anterior.Length > 0 && VisorOrigenConfig.Favoritas.Count > 0)
            VisorOrigenConfig.GuardarOrigen(VisorOrigenConfig.OrigenCarpeta);

        Cargar();
    }

    // -----------------------------------------------------------------------
    // Buscar factura (RFC, nombre, monto y direccion)
    // -----------------------------------------------------------------------

    private void BuscarFactura()
    {
        if (_xmls.Count == 0)
        {
            Aviso("Primero carga los XML (carpeta o empresa del ADD) para poder buscarlos.");
            return;
        }

        var criterios = new CriteriosBusqueda
        {
            Rfc = _txtBuscarRfc.Text.Trim(),
            Nombre = _txtBuscarNombre.Text.Trim(),
            Monto = BusquedaFacturaService.TryParseMonto(_txtBuscarMonto.Text, out var monto) ? monto : null,
            Tolerancia = BusquedaFacturaService.TryParseMonto(_txtBuscarTolerancia.Text, out var tol) ? tol : 1m,
            Direccion = _cmbBuscarDireccion.SelectedIndex switch
            {
                1 => DireccionBusqueda.MePagaron,
                2 => DireccionBusqueda.YoPague,
                _ => DireccionBusqueda.Ambas
            },
            TipoComprobante = _cmbBuscarTipo.SelectedIndex switch
            {
                1 => "I",
                2 => "E",
                3 => "P",
                _ => ""
            }
        };

        if (PeriodoUtil.Rango(_periodoFiltro, out var desde, out var hasta))
        {
            criterios = new CriteriosBusqueda
            {
                Rfc = criterios.Rfc,
                Nombre = criterios.Nombre,
                Monto = criterios.Monto,
                Tolerancia = criterios.Tolerancia,
                Direccion = criterios.Direccion,
                TipoComprobante = criterios.TipoComprobante,
                Desde = desde,
                Hasta = hasta
            };
        }

        if (!criterios.TieneCriterios)
        {
            Aviso("Captura al menos un RFC, una razón social o un monto para buscar.");
            return;
        }

        var candidatos = BusquedaFacturaService.Buscar(_xmls, criterios);

        _scoreBusqueda.Clear();
        _motivoBusqueda.Clear();
        foreach (var c in candidatos)
        {
            string clave = ClaveDe(c.Xml);
            _scoreBusqueda[clave] = c.Score;
            _motivoBusqueda[clave] = c.Motivos;
        }

        _busquedaActiva = true;
        AplicarScoresBusqueda();
        AplicarFiltroYCarga();

        int visibles = _grid.Rows.Cast<DataGridViewRow>().Count(r => !r.IsNewRow && r.Visible);
        _lblBusqueda.Text = visibles == 0
            ? "Sin coincidencias"
            : $"{visibles} coincidencia(s) · mejor {candidatos.FirstOrDefault()?.Score ?? 0}%";
        _lblBusqueda.ForeColor = visibles == 0 ? Tema.Tinta : Tema.Apagado;
    }

    private void LimpiarBusqueda()
    {
        _txtBuscarRfc.Clear();
        _txtBuscarNombre.Clear();
        _txtBuscarMonto.Clear();
        _txtBuscarTolerancia.Text = "1.00";
        _cmbBuscarDireccion.SelectedIndex = 0;
        _cmbBuscarTipo.SelectedIndex = 0;

        _busquedaActiva = false;
        _scoreBusqueda.Clear();
        _motivoBusqueda.Clear();
        _lblBusqueda.Text = "";
        _lblBusqueda.ForeColor = Tema.Apagado;

        AplicarScoresBusqueda();
        AplicarFiltroYCarga();
    }

    /// <summary>Pasa el score/motivo de la búsqueda a las columnas ocultas del grid.</summary>
    private void AplicarScoresBusqueda()
    {
        if (_dt.Rows.Count == 0) return;
        _grid.EndEdit();
        foreach (DataRow row in _dt.Rows)
        {
            string clave = row["Uuid"]?.ToString() ?? "";
            if (clave.Length == 0) clave = row["Ruta"]?.ToString() ?? "";

            row["Score"] = _busquedaActiva && _scoreBusqueda.TryGetValue(clave, out var score) ? score : 0;
            row["Motivo"] = _busquedaActiva && _motivoBusqueda.TryGetValue(clave, out var motivo) ? motivo : "";
        }
    }

    private void RefrescarOrigenes()
    {
        var origenes = _dt.Rows.Cast<DataRow>().Select(r => r["Origen"]?.ToString() ?? "")
            .Where(o => o.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase)
            .OrderBy(o => o, StringComparer.OrdinalIgnoreCase).ToList();
        string actual = _cmbOrigen.SelectedItem as string ?? "Todos";
        _cmbOrigen.SelectedIndexChanged -= OrigenCambiado;
        _cmbOrigen.Items.Clear();
        _cmbOrigen.Items.Add("Todos");
        foreach (string o in origenes) _cmbOrigen.Items.Add(o);
        _cmbOrigen.SelectedItem = _cmbOrigen.Items.Contains(actual) ? actual : "Todos";
        _cmbOrigen.SelectedIndexChanged += OrigenCambiado;
    }

    private void OrigenCambiado(object? sender, EventArgs e) => AplicarFiltroYCarga();

    /// <summary>Aplica los filtros (generales y por columna) y recalcula la selección.</summary>
    private void AplicarFiltroYCarga()
    {
        var condiciones = new List<string>();

        if (_periodoFiltro.Length > 0)
            condiciones.Add($"[PeriodoAux] = '{EscaparSql(PeriodoUtil.Etiqueta(_periodoFiltro))}'");

        if (_chkSoloRecibidas.Checked)
        {
            string rfc = !_fuenteEsAdd
                ? (SesionCliente.Actual?.Rfc ?? "").Trim()
                : _empresaAddRfc.Trim();
            if (rfc.Length > 0) condiciones.Add($"[Rfc] <> '{EscaparSql(rfc)}'");
        }

        string busqueda = _txtBuscar.Text.Trim();
        if (busqueda.Length > 0)
        {
            string q = EscaparSql(busqueda);
            condiciones.Add($"([SerieFolio] LIKE '%{q}%' OR [Emisor] LIKE '%{q}%' OR [Rfc] LIKE '%{q}%' OR [Receptor] LIKE '%{q}%')");
        }

        if (_cmbOrigen.SelectedItem is string origen && origen != "Todos")
            condiciones.Add($"[Origen] = '{EscaparSql(origen)}'");

        foreach (var (nombre, tb) in _filtros)
        {
            string v = tb.Text.Trim();
            if (v.Length == 0) continue;
            condiciones.Add($"[{nombre}] LIKE '%{EscaparSql(v)}%'");
        }

        if (_filtroTotal != null && _filtroTotal.Text.Trim().Length > 0)
        {
            string condicionTotal = CondicionTotal(_filtroTotal.Text.Trim());
            if (condicionTotal.Length > 0) condiciones.Add(condicionTotal);
        }

        if (_busquedaActiva) condiciones.Add("[Score] > 0");

        try
        {
            _dt.DefaultView.RowFilter = string.Join(" AND ", condiciones);
            _dt.DefaultView.Sort = _busquedaActiva ? "Score DESC" : "";
        }
        catch
        {
            _dt.DefaultView.RowFilter = "";
            _dt.DefaultView.Sort = "";
        }

        AplicarSeleccionPorFiltros();
        ActualizarHabilitados();
    }

    /// <summary>Convierte "=100", ">100", "100-500" en una condicion para la columna Total.</summary>
    private static string CondicionTotal(string texto)
    {
        string t = (texto ?? "").Replace(" ", "").Replace(",", ".");
        if (t.Length == 0) return "";

        string op = "";
        foreach (string candidato in new[] { ">=", "<=", ">", "<", "=" })
        {
            if (t.StartsWith(candidato, StringComparison.Ordinal))
            {
                op = candidato;
                t = t[candidato.Length..];
                break;
            }
        }

        if (op.Length == 0)
        {
            int guion = t.IndexOf('-', 1);
            if (guion > 0 &&
                decimal.TryParse(t[..guion], NumberStyles.Any, CultureInfo.InvariantCulture, out var min) &&
                decimal.TryParse(t[(guion + 1)..], NumberStyles.Any, CultureInfo.InvariantCulture, out var max))
            {
                return $"[Total] >= {min.ToString(CultureInfo.InvariantCulture)} AND [Total] <= {max.ToString(CultureInfo.InvariantCulture)}";
            }
        }

        if (!decimal.TryParse(t, NumberStyles.Any, CultureInfo.InvariantCulture, out var n)) return "";

        string v = n.ToString(CultureInfo.InvariantCulture);
        return op switch
        {
            ">=" => $"[Total] >= {v}",
            "<=" => $"[Total] <= {v}",
            ">" => $"[Total] > {v}",
            "<" => $"[Total] < {v}",
            "=" => $"[Total] = {v}",
            _ => $"[Total] = {v}"
        };
    }

    private void AplicarSeleccionPorFiltros()
    {
        // Marca automáticamente lo visible (facturas I/E); el usuario puede desmarcar a mano.
        // Con una búsqueda activa no se marca todo: varias facturas pueden coincidir y
        // el usuario debe elegir la correcta antes de generar movimientos. Si solo hay
        // una coincidencia visible, se marca para agilizar.
        if (_dt.Rows.Count == 0) return;

        if (_busquedaActiva)
        {
            var visibles = _grid.Rows.Cast<DataGridViewRow>()
                .Where(r => !r.IsNewRow && r.Visible).ToList();
            if (visibles.Count == 1 && visibles[0].Cells["Sel"].Value is not true)
            {
                visibles[0].Cells["Sel"].Value = true;
                ActualizarHabilitados();
            }
            return;
        }

        _grid.EndEdit();
        _grid.EndEdit();
        foreach (DataGridViewRow row in _grid.Rows)
        {
            if (row.IsNewRow) continue;
            if (!row.Visible) continue;
            string tipo = row.Cells["Tipo"].Value?.ToString() ?? "";
            row.Cells["Sel"].Value = tipo is "I" or "E";
        }
        ActualizarHabilitados();
    }

    private void RefrescarMatches()
    {
        if (_dt.Rows.Count == 0) return;
        var plantilla = _plantilla;
        var catalogo = CuentasDisponibles.Todas;
        _grid.EndEdit();

        foreach (DataRow row in _dt.Rows)
        {
            string uuid = row["Uuid"]?.ToString() ?? "";
            if (!_porClave.TryGetValue(uuid.Length > 0 ? uuid : row["Ruta"]?.ToString() ?? "", out var info)) continue;

            if (plantilla == null || !plantilla.EsPlantillaXml)
            {
                row["Cuenta"] = "";
                row["NombreCuenta"] = "";
                row["Sim"] = "";
                row["Estado"] = _cuadre.Length > 0 ? "Cuadre" : "";
                continue;
            }

            string cuenta = "";
            string nombre = "";
            double score = 0;
            string estado;

            if (plantilla.DetectarProveedor)
            {
                var match = CopiadoraXmlService.BuscarCuentaProveedor(info.NombreEmisor, catalogo);
                if (match != null) { cuenta = match.Cuenta; nombre = match.NombreCuenta; score = match.Score; estado = "✓ Detectado"; }
                else { estado = "→ Cuadre"; }
            }
            else
            {
                cuenta = plantilla.CuentaAbono;
                nombre = NombreCuenta(cuenta);
                score = cuenta.Length > 0 ? 1 : 0;
                estado = cuenta.Length > 0 ? "Fija" : "→ Cuadre";
            }

            row["Cuenta"] = cuenta;
            row["NombreCuenta"] = nombre;
            row["Sim"] = score > 0 ? score.ToString("P0") : "-";
            row["Estado"] = estado;
        }

        AplicarScoresBusqueda();
    }

    private static string EscaparSql(string s) => s.Replace("'", "''");

    // -----------------------------------------------------------------------
    // Detalle
    // -----------------------------------------------------------------------

    private async void AbrirDetalleSeleccionado()
    {
        var sel = FilasSeleccionadas();
        if (sel.Count == 0) { Aviso("Selecciona un XML para ver su detalle."); return; }
        await AbrirDetalleAsync(sel[0]);
    }

    private async void AbrirDetalle(int rowIndex)
    {
        if (rowIndex < 0 || rowIndex >= _grid.Rows.Count) return;
        var row = _grid.Rows[rowIndex];
        if (row.IsNewRow) return;
        string clave = row.Cells["Uuid"].Value?.ToString() ?? "";
        if (clave.Length == 0) clave = row.Cells["Ruta"].Value?.ToString() ?? "";
        if (!_porClave.TryGetValue(clave, out var info)) return;
        await AbrirDetalleAsync(info);
    }

    /// <summary>
    /// Abre el detalle. Si el comprobante viene del ADD y aun no está en disco,
    /// descarga su XML para mostrar conceptos e impuestos reales.
    /// </summary>
    private async Task AbrirDetalleAsync(CfdiInfo info)
    {
        if (_ocupado || IsDisposed) return;
        string? xml = null;

        if (info.Uuid.Length > 0 && _guidsAdd.TryGetValue(info.Uuid, out var guidDoc))
        {
            if (!_xmlAdd.TryGetValue(guidDoc, out xml))
            {
                SetOcupado(true, "Descargando XML del ADD…");
                try
                {
                    var xmls = await AddMetadataService.ObtenerXmlsAsync(_empresaAddGuid, new[] { guidDoc });
                    if (xmls.TryGetValue(guidDoc, out var descargado))
                    {
                        xml = descargado;
                        _xmlAdd[guidDoc] = descargado;
                    }
                }
                catch (Exception ex)
                {
                    Estado("No se pudo descargar el XML del ADD: " + ex.Message, true);
                }
                finally
                {
                    SetOcupado(false);
                    ActualizarHabilitados();
                }
            }

            if (!string.IsNullOrWhiteSpace(xml))
            {
                try
                {
                    var real = AppService.LeerCfdiTexto(xml, "");
                    if (real != null) info = real;
                }
                catch { /* se conserva el resumen del índice */ }
            }
        }

        using var dlg = new DetalleXmlForm(info, xml);
        dlg.ShowDialog(this);
    }

    private void ActualizarHabilitados()
    {
        bool hay = _grid.SelectedRows.Count > 0;
        _btnDetalle.Enabled = hay;
        _btnAbrir.Enabled = hay;
        _btnCopiar.Enabled = hay;
        _btnGenerar.Enabled = _dt.Rows.Count > 0 && _plantilla != null && _plantilla.EsPlantillaXml;
    }

    private List<CfdiInfo> FilasSeleccionadas()
    {
        var lista = new List<CfdiInfo>();
        foreach (DataGridViewRow row in _grid.SelectedRows)
        {
            if (row.IsNewRow) continue;
            string clave = row.Cells["Uuid"].Value?.ToString() ?? "";
            if (clave.Length == 0) clave = row.Cells["Ruta"].Value?.ToString() ?? "";
            if (_porClave.TryGetValue(clave, out var info)) lista.Add(info);
        }
        return lista;
    }

    private List<CfdiInfo> FilasMarcadas()
    {
        var lista = new List<CfdiInfo>();
        // Solo se generan las filas visibles con el filtro/búsqueda actual; así una
        // búsqueda no arrastra comprobantes ocultos que quedaron marcados.
        foreach (DataGridViewRow row in _grid.Rows)
        {
            if (row.IsNewRow || !row.Visible) continue;
            if (row.Cells["Sel"].Value is not bool b || !b) continue;
            string clave = row.Cells["Uuid"].Value?.ToString() ?? "";
            if (clave.Length == 0) clave = row.Cells["Ruta"].Value?.ToString() ?? "";
            if (_porClave.TryGetValue(clave, out var info)) lista.Add(info);
        }
        return lista;
    }

    private static string ClaveDe(CfdiInfo info) => !string.IsNullOrWhiteSpace(info.Uuid) ? info.Uuid : info.RutaXml;

    // -----------------------------------------------------------------------
    // Generar movimientos
    // -----------------------------------------------------------------------

    private async void Generar()
    {
        var plantilla = _plantilla;
        if (plantilla == null) { Aviso("No hay plantilla seleccionada en el Contabilizador."); return; }
        if (!plantilla.EsPlantillaXml) { Aviso("La plantilla elegida es manual. Para facturas usa una plantilla de provisión (XML)."); return; }

        _grid.EndEdit();
        var seleccionados = FilasMarcadas();
        if (seleccionados.Count == 0) { Aviso("Marca al menos un XML para generar los movimientos."); return; }

        // Del ADD solo tenemos los metadatos: se descargan los XML elegidos para leer
        // importes e impuestos reales antes de contabilizar.
        if (_fuenteEsAdd && _guidsAdd.Count > 0)
            seleccionados = await ResolverXmlsAddAsync(seleccionados);
        if (IsDisposed) return;

        var overrides = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (DataGridViewRow row in _grid.Rows)
        {
            if (row.IsNewRow) continue;
            string uuid = row.Cells["Uuid"].Value?.ToString() ?? "";
            string cuenta = CuentasDisponibles.SoloCodigo(row.Cells["Cuenta"].Value?.ToString());
            if (uuid.Length > 0 && cuenta.Length > 0 && _cuentasManuales.Contains(uuid)) overrides[uuid] = cuenta;
        }

        var resultado = CopiadoraXmlService.GenerarAsientos(
            plantilla, seleccionados, CuentasDisponibles.Todas, _folioInicial,
            _modo, _cuadre, CopiadoraXmlService.UmbralConfianza, false, false, overrides);

        AsientosGenerados.Clear();
        AsientosGenerados.AddRange(resultado.Asientos);
        PeriodoGenerado = resultado.Asientos.Select(a => a.Periodo).FirstOrDefault(p => p.Length > 0) ?? _periodoFiltro;

        if (resultado.Asientos.Count == 0)
        {
            Aviso("No se generó ningún movimiento.\n\n" + string.Join("\n", resultado.Advertencias.Take(10)));
            return;
        }

        string resumen = $"{resultado.Asientos.Count} asiento(s) generado(s)";
        if (resultado.ConCuadre > 0) resumen += $", {resultado.ConCuadre} con cuenta de cuadre (marcados)";
        if (resultado.Omitidos > 0) resumen += $", {resultado.Omitidos} omitido(s)";

        if (resultado.ConCuadre > 0 || resultado.SinCuenta > 0)
        {
            string detalle = string.Join("\n", resultado.Advertencias.Take(10));
            if (MessageBox.Show(this, resumen + ".\n\nRevisa:\n" + detalle + "\n\n¿Continuar y agregarlos al Contabilizador?",
                    "Generar movimientos", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
                return;
        }

        DialogResult = DialogResult.OK;
        Close();
    }

    private void EnviarAMetadatos()
    {
        var trabajos = FilasSeleccionadas().Where(x => x.Uuid.Length > 0)
            .Select(x => new AddTrabajo { Uuid = x.Uuid, SerieFolio = x.SerieFolio }).ToList();
        EnviarAMetadatosHandler?.Invoke(trabajos);
    }

    /// <summary>Callback para enviar UUIDs a la pestaña de Metadatos ADD (lo asigna el Contabilizador).</summary>
    public Action<IReadOnlyList<AddTrabajo>>? EnviarAMetadatosHandler { get; set; }

    private async void AbrirXmlSeleccionado()
    {
        if (_ocupado || IsDisposed) return;
        var sel = FilasSeleccionadas();
        if (sel.Count == 0) return;
        var info = sel[0];
        string ruta = info.RutaXml;

        if (string.IsNullOrWhiteSpace(ruta) || !File.Exists(ruta))
        {
            if (info.Uuid.Length == 0 || !_guidsAdd.TryGetValue(info.Uuid, out var guidDoc))
            {
                Aviso("No se encontró el archivo XML en disco.");
                return;
            }

            SetOcupado(true, "Descargando XML del ADD…");
            try
            {
                if (!_xmlAdd.TryGetValue(guidDoc, out var xml))
                {
                    var xmls = await AddMetadataService.ObtenerXmlsAsync(_empresaAddGuid, new[] { guidDoc });
                    xmls.TryGetValue(guidDoc, out xml);
                    if (!string.IsNullOrWhiteSpace(xml)) _xmlAdd[guidDoc] = xml;
                }
                if (string.IsNullOrWhiteSpace(xml))
                {
                    Aviso("El ADD no devolvió el XML del comprobante.");
                    return;
                }

                string carpeta = Path.Combine(Path.GetTempPath(), "XmlToContpaqi");
                Directory.CreateDirectory(carpeta);
                string nombre = (string.IsNullOrWhiteSpace(info.SerieFolio) ? info.Uuid : info.SerieFolio)
                    .Replace('/', '-').Replace('\\', '-');
                ruta = Path.Combine(carpeta, nombre + ".xml");
                File.WriteAllText(ruta, xml, new System.Text.UTF8Encoding(false));
            }
            catch (Exception ex)
            {
                Aviso("No se pudo descargar el XML del ADD:\n" + ex.Message);
                return;
            }
            finally
            {
                SetOcupado(false);
                ActualizarHabilitados();
            }
        }

        try { Process.Start(new ProcessStartInfo(ruta) { UseShellExecute = true }); }
        catch (Exception ex) { Aviso("No se pudo abrir el XML:\n" + ex.Message); }
    }

    private void CopiarUuid()
    {
        var uuids = FilasSeleccionadas().Select(x => x.Uuid).Where(u => u.Length > 0).ToList();
        if (uuids.Count == 0) { Aviso("Los XML seleccionados no tienen UUID."); return; }
        try { Clipboard.SetText(string.Join(Environment.NewLine, uuids)); Estado($"{uuids.Count} UUID copiados.", false); } catch { }
    }

    // -----------------------------------------------------------------------
    // Utilidades
    // -----------------------------------------------------------------------

    private static string NombreCorto(string ruta)
    {
        try { return new DirectoryInfo(ruta).Name is { Length: > 0 } n ? n : ruta; } catch { return ruta; }
    }

    private string NombreCuenta(string? codigo)
    {
        string cta = CuentasDisponibles.SoloCodigo(codigo);
        if (cta.Length == 0) return "";
        return CuentasDisponibles.Todas.FirstOrDefault(c => c.Codigo.Equals(cta, StringComparison.OrdinalIgnoreCase))?.Nombre ?? "";
    }

    private void SetOcupado(bool ocupado, string? mensaje = null)
    {
        _ocupado = ocupado;
        Cursor = ocupado ? Cursors.WaitCursor : Cursors.Default;
        foreach (var b in new[] { _btnAgregar, _btnQuitar, _btnRecargar, _btnFavoritosFuente })
            b.Enabled = !ocupado;
        _cmbFuente.Enabled = !ocupado;
        _cmbPeriodo.Enabled = !ocupado;
        if (mensaje != null) Estado(mensaje, false);
    }

    private void Estado(string texto, bool problema)
    {
        _lblEstado.Text = texto;
        _lblEstado.ForeColor = problema ? Tema.Tinta : Tema.Apagado;
        _lblEstado.Font = problema ? Tema.FB(8.5F) : Tema.F(8.5F);
    }

    private void Aviso(string mensaje) =>
        MessageBox.Show(this, mensaje, "Visor de XML", MessageBoxButtons.OK, MessageBoxIcon.Information);

    private static Label Titulo(string texto) => new()
    {
        Text = texto, Dock = DockStyle.Top, Height = 28, Padding = new Padding(10, 8, 0, 0),
        Font = Tema.FB(8F), ForeColor = Tema.Apagado
    };

    private static Label Etiqueta(string texto, int x, int y) => new()
    {
        Text = texto, Location = new Point(x, y), AutoSize = true,
        Font = Tema.FB(8F), ForeColor = Tema.Apagado
    };

    private static Button Boton(string texto, int x, int y, int ancho, int alto)
    {
        var b = new Button { Text = texto, Width = ancho, Height = alto, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand, Margin = new Padding(0, 0, 6, 0) };
        if (x > 0 || y > 0) b.Location = new Point(x, y);
        Tema.EstilizarBoton(b, primario: false);
        return b;
    }

    private sealed class FuenteItem
    {
        public string Guid { get; init; } = "";
        public string Nombre { get; init; } = "";
        public string Rfc { get; init; } = "";
        public bool EsCarpeta { get; init; }
        public override string ToString() => EsCarpeta ? Nombre : $"ADD · {Nombre}";
    }

    private sealed class PeriodoItem
    {
        public string Valor { get; init; } = "";
        public override string ToString() => Valor.Length == 0 ? "Todos los periodos" : PeriodoUtil.Etiqueta(Valor);
    }
}
