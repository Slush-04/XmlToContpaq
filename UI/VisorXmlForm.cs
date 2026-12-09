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
    private readonly List<string> _carpetas = new();
    private readonly List<CfdiInfo> _xmls = new();
    private readonly Dictionary<string, CfdiInfo> _porClave = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _cuentasManuales = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, TextBox> _filtros = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, Label> _titulosCol = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<int> _anchosManuales = new();
    private bool _ajustandoColumnas;

    private readonly PlantillaAsiento? _plantilla;
    private readonly ModoGeneracion _modo;
    private readonly string _cuadre;

    private CheckBox _chkRecursivo = null!;
    private DateTimePicker _dtpDesde = null!, _dtpHasta = null!;
    private GroupBox _grupoEmitidas = null!, _grupoRecibidas = null!;
    private bool _emitidasSeleccionadas, _pagosSeleccionados;
    private ComboBox _cmbFuente = null!;
    private Label _lblFuenteInfo = null!;
    private TextBox _filtroTotal = null!;
    private DataTable _dt = null!;
    private DataGridView _grid = null!;
    private Panel _pnlFiltro = null!;
    private Label _lblResumenGen = null!;
    private Label _lblEstado = null!;
    private Button _btnRecargar = null!;
    private Button _btnGenerar = null!, _btnDetalle = null!, _btnAbrir = null!, _btnCopiar = null!;

    private bool _ocupado;

    private bool _fuenteEsAdd;
    private string _empresaAddGuid = "";
    private string _empresaAddNombre = "";
    private string _empresaAddRfc = "";
    private readonly Dictionary<string, string> _guidsAdd = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _xmlAdd = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Asientos generados al presionar «Generar movimientos».</summary>
    public List<AsientoManual> AsientosGenerados { get; } = new();

    /// <summary>Periodo de los asientos generados (para saltar a ese mes en el Contabilizador).</summary>
    public string PeriodoGenerado { get; private set; } = "";

    public VisorXmlForm(
        PlantillaAsiento? plantillaInicial,
        ModoGeneracion modo,
        string cuentaCuadre,
        string periodo,
        int folioInicial)
    {
        _plantilla = plantillaInicial;
        _modo = modo;
        _cuadre = cuentaCuadre ?? "";
        if (!PeriodoUtil.Rango(periodo, out var fechaInicio, out var fechaFin))
        {
            fechaInicio = new DateTime(DateTime.Today.Year, DateTime.Today.Month, 1);
            fechaFin = fechaInicio.AddMonths(1).AddDays(-1);
        }
        _folioInicial = Math.Max(1, folioInicial);

        Text = "Visor de XML · Generar movimientos";
        ClientSize = new Size(1360, 780);
        MinimumSize = new Size(1140, 680);
        StartPosition = FormStartPosition.CenterParent;
        BackColor = Tema.Superficie;
        Font = Tema.F(9F);

        CargarCarpetasGuardadas();

        _dt = new DataTable();
        foreach (string c in new[] { "Sel", "Fecha", "FechaValor", "FechaPago", "Tipo", "Serie", "Folio", "FormaPago", "Emisor", "Rfc", "Receptor", "RfcReceptor", "Total", "Cuenta", "NombreCuenta", "Sim", "Estado", "Ruta", "Uuid" })
            _dt.Columns.Add(c, c == "Sel" ? typeof(bool) : c == "Total" ? typeof(decimal) : c == "FechaValor" ? typeof(DateTime) : typeof(string));

        // ---------------------------------------------------------------
        // Barra superior: carpetas + filtros
        // ---------------------------------------------------------------
        var pnlTop = new Panel { Dock = DockStyle.Top, Height = 185, BackColor = Tema.Papel, Padding = new Padding(12, 8, 12, 8) };
        Tema.EstilizarTarjeta(pnlTop);

        _btnRecargar = Boton("Recargar XML", 14, 36, 130, 30);
        _btnRecargar.Click += (_, _) => Cargar();
        pnlTop.Controls.Add(_btnRecargar);

        _chkRecursivo = new CheckBox { Text = "Incluir subcarpetas", Checked = true, Location = new Point(162, 41), AutoSize = true, Font = Tema.F(8.5F), ForeColor = Tema.Texto };
        pnlTop.Controls.Add(_chkRecursivo);
        _chkRecursivo.CheckedChanged += (_, _) => Cargar();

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

        pnlTop.Controls.Add(Etiqueta("FUENTE DE XML", 14, 8));
        _cmbFuente = new ComboBox { Location = new Point(14, 28), Width = 580, DropDownStyle = ComboBoxStyle.DropDownList, Font = Tema.F(8.5F) };
        pnlTop.Controls.Add(_cmbFuente);
        _btnRecargar.Location = new Point(610, 28);
        _chkRecursivo.Location = new Point(14, 59);

        _lblFuenteInfo = new Label
        {
            Location = new Point(14, 80), Size = new Size(760, 20), Font = Tema.F(8.5F),
            ForeColor = Tema.Apagado, AutoEllipsis = true
        };
        pnlTop.Controls.Add(_lblFuenteInfo);

        // Fila de filtros
        pnlTop.Controls.Add(Etiqueta("DESDE", 14, 112));
        _dtpDesde = new DateTimePicker { Location = new Point(14, 132), Width = 150, Format = DateTimePickerFormat.Custom, CustomFormat = "dd/MM/yyyy", Value = fechaInicio };
        pnlTop.Controls.Add(_dtpDesde);
        pnlTop.Controls.Add(Etiqueta("HASTA", 180, 112));
        _dtpHasta = new DateTimePicker { Location = new Point(180, 132), Width = 150, Format = DateTimePickerFormat.Custom, CustomFormat = "dd/MM/yyyy", Value = fechaFin };
        pnlTop.Controls.Add(_dtpHasta);
        _dtpDesde.ValueChanged += (_, _) => FechaDesdeCambiada();
        _dtpHasta.ValueChanged += (_, _) => FechaHastaCambiada();

        _grupoEmitidas = new GroupBox { Text = "EMITIDAS", Location = new Point(350, 106), Size = new Size(188, 68), Font = Tema.FB(8F), ForeColor = Tema.Apagado };
        _grupoRecibidas = new GroupBox { Text = "RECIBIDAS", Location = new Point(548, 106), Size = new Size(188, 68), Font = Tema.FB(8F), ForeColor = Tema.Apagado };
        var emitidasFacturas = new RadioButton { Text = "Facturas", Location = new Point(10, 28), Width = 85, Font = Tema.F(8.5F) };
        var emitidasPagos = new RadioButton { Text = "Pagos", Location = new Point(98, 28), Width = 75, Font = Tema.F(8.5F) };
        var recibidasFacturas = new RadioButton { Text = "Facturas", Location = new Point(10, 28), Width = 85, Font = Tema.F(8.5F), Checked = true };
        var recibidasPagos = new RadioButton { Text = "Pagos", Location = new Point(98, 28), Width = 75, Font = Tema.F(8.5F) };
        _grupoEmitidas.Controls.AddRange(new Control[] { emitidasFacturas, emitidasPagos });
        _grupoRecibidas.Controls.AddRange(new Control[] { recibidasFacturas, recibidasPagos });
        pnlTop.Controls.Add(_grupoEmitidas);
        pnlTop.Controls.Add(_grupoRecibidas);
        var opciones = new[] { emitidasFacturas, emitidasPagos, recibidasFacturas, recibidasPagos };
        void Elegir(RadioButton opcion, bool emitidas, bool pagos)
        {
            if (!opcion.Checked) return;
            foreach (var otra in opciones)
                if (!ReferenceEquals(otra, opcion)) otra.Checked = false;
            SeleccionarVista(emitidas, pagos);
        }
        emitidasFacturas.CheckedChanged += (_, _) => Elegir(emitidasFacturas, true, false);
        emitidasPagos.CheckedChanged += (_, _) => Elegir(emitidasPagos, true, true);
        recibidasFacturas.CheckedChanged += (_, _) => Elegir(recibidasFacturas, false, false);
        recibidasPagos.CheckedChanged += (_, _) => Elegir(recibidasPagos, false, true);

        void AjustarBarra()
        {
            cardResumen.Left = 800;
            cardResumen.Width = Math.Max(260, pnlTop.ClientSize.Width - 812);
        }
        pnlTop.Resize += (_, _) => AjustarBarra();
        AjustarBarra();

        // ---------------------------------------------------------------
        // Centro: solo la lista (el detalle va en ventana aparte)
        // ---------------------------------------------------------------
        var cardLista = new Panel { Dock = DockStyle.Fill, BackColor = Tema.Papel };
        Tema.EstilizarTarjeta(cardLista);
        _pnlFiltro = new Panel { Dock = DockStyle.Top, Height = 48, BackColor = Tema.Papel };

        ConstruirGridXml();
        ActualizarColumnasDireccion();
        cardLista.Controls.Add(_grid);
        cardLista.Controls.Add(_pnlFiltro);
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
            Dock = DockStyle.Fill, Text = "Las carpetas y la fuente se administran en Configuración y Base de datos.",
            TextAlign = ContentAlignment.MiddleLeft, Font = Tema.F(8.5F), ForeColor = Tema.Apagado, AutoEllipsis = true
        };

        var flujo = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, FlowDirection = FlowDirection.LeftToRight, WrapContents = false, BackColor = Tema.Superficie };
        _btnGenerar = Boton("Generar movimientos", 0, 0, 190, 32);
        Tema.EstilizarBoton(_btnGenerar, primario: true);
        _btnGenerar.Click += (_, _) => Generar();
        _btnDetalle = Boton("Ver detalle", 0, 0, 110, 32);
        _btnDetalle.Click += (_, _) => AbrirDetalleSeleccionado();
        _btnAbrir = Boton("Abrir XML", 0, 0, 96, 32);
        _btnAbrir.Click += (_, _) => AbrirXmlSeleccionado();
        _btnCopiar = Boton("Copiar UUID", 0, 0, 108, 32);
        _btnCopiar.Click += (_, _) => CopiarUuid();
        flujo.Controls.Add(_btnGenerar);
        flujo.Controls.Add(_btnDetalle);
        flujo.Controls.Add(_btnAbrir);
        flujo.Controls.Add(_btnCopiar);

        pnlAcciones.Controls.Add(_lblEstado, 0, 0);
        pnlAcciones.Controls.Add(flujo, 1, 0);

        Controls.Add(cardLista);
        Controls.Add(pnlAcciones);
        Controls.Add(pnlTop);

        Tema.Aplicar(this);
        CargarFuentes();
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
        AgregarCol("Fecha", "Fecha", 78, true);
        AgregarCol("FechaPago", "Fecha de pago", 105, true, visible: false);
        AgregarCol("Serie", "Serie", 65, true);
        AgregarCol("Folio", "Folio", 85, true);
        AgregarCol("FormaPago", "Forma de pago", 105, true);
        AgregarCol("Emisor", "Emisor", 190, true);
        AgregarCol("Rfc", "RFC emisor", 100, true);
        AgregarCol("Receptor", "Receptor", 160, true);
        AgregarCol("RfcReceptor", "RFC receptor", 100, true);
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            DataPropertyName = "Total", Name = "Total", HeaderText = "Total", Width = 90, ReadOnly = true,
            DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleRight, Format = "N2" }
        });
        AgregarCol("Cuenta", "Cuenta abono", 118, false);
        AgregarCol("NombreCuenta", "Nombre de la cuenta", 170, true);
        AgregarCol("Sim", "Sim.", 46, true);
        AgregarCol("Estado", "Estado", 110, true);
        AgregarCol("Ruta", "Ruta", 100, true, visible: false);
        AgregarCol("Uuid", "Uuid", 100, true, visible: false);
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
        _grid.ColumnWidthChanged += (_, e) => { if (!_ajustandoColumnas) _anchosManuales.Add(e.Column.Index); };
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

    private string TipoSeleccionado => _pagosSeleccionados ? "P" : "I";
    private string VistaSeleccionada => _pagosSeleccionados
        ? (_emitidasSeleccionadas ? "pagos emitidos" : "pagos recibidos")
        : (_emitidasSeleccionadas ? "facturas emitidas" : "facturas recibidas");

    private void SeleccionarVista(bool emitidas, bool pagos)
    {
        bool cambiarTipo = _pagosSeleccionados != pagos;
        _emitidasSeleccionadas = emitidas;
        _pagosSeleccionados = pagos;
        ActualizarColumnasDireccion();
        _grid.Columns["FechaPago"]!.Visible = pagos;
        ReconstruirFiltrosColumnas();
        if (_fuenteEsAdd && cambiarTipo) Cargar();
        else { AplicarFiltroYCarga(); AjustarAnchosAlContenido(); }
    }

    private void ActualizarColumnasDireccion()
    {
        bool emitidas = _emitidasSeleccionadas;
        _grid.Columns["Emisor"]!.Visible = !emitidas;
        _grid.Columns["Rfc"]!.Visible = !emitidas;
        _grid.Columns["Receptor"]!.Visible = emitidas;
        _grid.Columns["RfcReceptor"]!.Visible = emitidas;
    }

    private void ReconstruirFiltrosColumnas()
    {
        _pnlFiltro.Controls.Clear();
        _filtros.Clear();
        _titulosCol.Clear();
        _filtroTotal = null!;
        CrearFiltroColumnas();
    }

    private void AjustarAnchosAlContenido()
    {
        _ajustandoColumnas = true;
        try
        {
            foreach (DataGridViewColumn col in _grid.Columns)
            {
                if (!col.Visible || _anchosManuales.Contains(col.Index) || col.Name == "Sel") continue;
                int preferido = Math.Max(col.GetPreferredWidth(DataGridViewAutoSizeColumnMode.AllCells, true),
                    TextRenderer.MeasureText(col.HeaderText, Tema.FB(7.8F)).Width + 10);
                col.Width = Math.Clamp(preferido + 8, 55, col.Name is "Emisor" or "Receptor" or "NombreCuenta" ? 230 : 145);
            }
        }
        finally { _ajustandoColumnas = false; }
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
        _carpetas.AddRange(ConfiguracionRutas.CarpetasVisor);
        string configurada = DbService.ObtenerConfig("CarpetaXml", "");
        if (Directory.Exists(configurada) && !_carpetas.Contains(configurada, StringComparer.OrdinalIgnoreCase))
            _carpetas.Insert(0, configurada);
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
            var encontrados = new List<CfdiInfo>();
            var uuids = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            bool recursivo = _chkRecursivo.Checked;

            IEnumerable<string> carpetas = (_cmbFuente.SelectedItem as FuenteItem)?.EsProyecto == true
                ? new[] { SesionCliente.CarpetaXmlDefecto }
                : _carpetas;
            if ((_cmbFuente.SelectedItem as FuenteItem)?.EsProyecto == true)
                Directory.CreateDirectory(SesionCliente.CarpetaXmlDefecto);
            foreach (string carpeta in carpetas)
            {
                if (!Directory.Exists(carpeta)) continue;
                foreach (var info in CopiadoraXmlService.CargarXmls(carpeta, recursivo))
                {
                    if (!string.IsNullOrWhiteSpace(info.Uuid) && !uuids.Add(info.Uuid)) continue;
                    encontrados.Add(info);
                }
            }

            encontrados = encontrados.OrderBy(x => x.Fecha ?? DateTime.MinValue)
                                     .ThenBy(x => x.SerieFolio, StringComparer.OrdinalIgnoreCase)
                                     .ToList();

            _xmls.Clear();
            _porClave.Clear();
            _guidsAdd.Clear();
            _xmlAdd.Clear();
            _dt.Rows.Clear();
            foreach (var info in encontrados)
                AgregarFila(info);

            if (_filtros.Count == 0) CrearFiltroColumnas();
            RefrescarMatches();
            AplicarFiltroYCarga();
            AjustarAnchosAlContenido();

            if (_dt.Rows.Count == 0)
                Estado("No se encontraron XML. Revisa la carpeta seleccionada.", true);
        }
        catch (Exception ex) { Estado("No se pudieron leer los XML: " + ex.Message, true); }
        finally { SetOcupado(false); }
        ActualizarHabilitados();
    }

    private void AgregarFila(CfdiInfo info)
    {
        _xmls.Add(info);
        _porClave[ClaveDe(info)] = info;

        var row = _dt.NewRow();
        row["Sel"] = false;
        row["Fecha"] = info.Fecha?.ToString("dd/MM/yyyy") ?? "";
        row["FechaPago"] = info.FechaPago?.ToString("dd/MM/yyyy") ?? "";
        row["FechaValor"] = info.Fecha.HasValue ? info.Fecha.Value.Date : DBNull.Value;
        row["Tipo"] = info.TipoComprobante;
        row["Serie"] = info.Serie;
        row["Folio"] = info.Folio;
        row["FormaPago"] = info.FormaPago;
        row["Emisor"] = info.NombreEmisor;
        row["Rfc"] = info.RfcEmisor;
        row["Receptor"] = info.ReceptorMostrado;
        row["RfcReceptor"] = info.RfcReceptor;
        row["Total"] = info.Total;
        row["Cuenta"] = "";
        row["NombreCuenta"] = "";
        row["Sim"] = "";
        row["Estado"] = "";
        row["Ruta"] = info.RutaXml;
        row["Uuid"] = info.Uuid;
        _dt.Rows.Add(row);
    }

    /// <summary>Convierte un documento del ADD en la informacion que usa el visor.</summary>
    private static CfdiInfo AInfoAdd(AddDocumento d) => new()
    {
        Uuid = d.Uuid,
        SerieFolio = d.SerieFolio,
        Serie = d.Serie,
        Folio = d.Folio,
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
            var listado = await AddMetadataService.ListarDocumentosAsync(
                _empresaAddGuid, _dtpDesde.Value.Date, _dtpHasta.Value.Date.AddDays(1).AddTicks(-1), maxDocumentos: 2000);
            var docs = listado.Documentos;
            if (IsDisposed) return;

            _xmls.Clear();
            _porClave.Clear();
            _guidsAdd.Clear();
            _xmlAdd.Clear();
            _dt.Rows.Clear();
            foreach (var doc in docs.OrderByDescending(x => x.Fecha ?? DateTime.MinValue)
                                    .ThenBy(x => x.SerieFolio, StringComparer.OrdinalIgnoreCase))
            {
                var info = AInfoAdd(doc);
                if (info.Uuid.Length > 0 && doc.GuidDocument.Length > 0)
                    _guidsAdd[info.Uuid] = doc.GuidDocument;
                AgregarFila(info);
            }

            int sinDetalle = await CargarDatosComplementariosAddAsync(docs);

            if (_filtros.Count == 0) CrearFiltroColumnas();
            RefrescarMatches();
            AplicarFiltroYCarga();
            AjustarAnchosAlContenido();

            string aviso = listado.Mensaje;
            if (sinDetalle > 0)
                aviso += $" {sinDetalle} XML sin detalle de forma de pago o fecha de pago.";
            if (aviso.Length == 0 && listado.Truncado)
                aviso = "Hay más XML de los que se listan; se muestran los más recientes.";

            if (RfcClasificacion.Length == 0)
                Estado("Configura el RFC del cliente o de la empresa del ADD para separar emitidas y recibidas.", true);
            else Estado(_dt.DefaultView.Count == 0
                ? (listado.Incompleto && aviso.Length > 0
                    ? aviso
                    : $"No hay XML de {VistaSeleccionada} del {_dtpDesde.Value:dd/MM/yyyy} al {_dtpHasta.Value:dd/MM/yyyy} para {_empresaAddNombre}.")
                : $"{_dt.DefaultView.Count} XML de {VistaSeleccionada} del ADD · {_empresaAddNombre}." +
                  (aviso.Length > 0 ? " " + aviso : ""),
                _dt.DefaultView.Count == 0);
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

    private async Task<int> CargarDatosComplementariosAddAsync(IReadOnlyList<AddDocumento> docs)
    {
        var documentos = docs.Where(d => MapearTipoComprobante(d.TipoComprobante) == TipoSeleccionado &&
                            d.GuidDocument.Length > 0).ToList();
        var filas = _dt.Rows.Cast<DataRow>().Where(r => (r["Uuid"]?.ToString() ?? "").Length > 0)
            .GroupBy(r => r["Uuid"].ToString()!, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);
        int completados = 0;
        foreach (var lote in documentos.Chunk(20))
        {
            try
            {
                var xmls = await AddMetadataService.ObtenerXmlsAsync(_empresaAddGuid,
                    lote.Select(d => d.GuidDocument).ToList());
                if (IsDisposed) return documentos.Count - completados;
                foreach (var doc in lote)
                {
                    if (!xmls.TryGetValue(doc.GuidDocument, out var xml)) continue;
                    _xmlAdd[doc.GuidDocument] = xml;
                    try
                    {
                        var info = AppService.LeerCfdiTexto(xml, "");
                        if (info == null || !filas.TryGetValue(doc.Uuid, out var fila)) continue;
                        fila["FechaPago"] = info.FechaPago?.ToString("dd/MM/yyyy") ?? "";
                        fila["FormaPago"] = info.FormaPago;
                        completados++;
                    }
                    catch { /* Un XML dañado no detiene la consulta. */ }
                }
            }
            catch { /* El metadato sigue disponible aunque falle un lote de XML. */ }
        }
        return documentos.Count - completados;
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

    private void FechaDesdeCambiada()
    {
        if (_dtpDesde.Value.Date > _dtpHasta.Value.Date) _dtpHasta.Value = _dtpDesde.Value.Date;
        if (_fuenteEsAdd) Cargar(); else AplicarFiltroYCarga();
    }

    private void FechaHastaCambiada()
    {
        if (_dtpHasta.Value.Date < _dtpDesde.Value.Date) _dtpDesde.Value = _dtpHasta.Value.Date;
        if (_fuenteEsAdd) Cargar(); else AplicarFiltroYCarga();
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
                Guid = VisorOrigenConfig.OrigenCarpeta,
                Nombre = "Carpeta del proyecto",
                EsCarpeta = true,
                EsProyecto = true
            });

            var carpetasConfiguradas = new FuenteItem
            {
                Guid = VisorOrigenConfig.OrigenCarpetasConfiguradas,
                Nombre = "Carpetas configuradas",
                EsCarpeta = true
            };
            _cmbFuente.Items.Add(carpetasConfiguradas);

            FuenteItem? seleccionada = origen.Equals(VisorOrigenConfig.OrigenCarpetasConfiguradas, StringComparison.OrdinalIgnoreCase)
                ? carpetasConfiguradas : null;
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
                _lblFuenteInfo.Text += " · el ADD no devolvió empresas.";
                return;
            }

            bool encontrada = LlenarFuentes(empresas, VisorOrigenConfig.Origen, true);

            // La empresa guardada no existe en el ADD: se vuelve a la carpeta del proyecto.
            if (!encontrada && !VisorOrigenConfig.EsCarpeta)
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

        if (item.EsCarpeta && !item.Guid.Equals(VisorOrigenConfig.Origen, StringComparison.OrdinalIgnoreCase))
            VisorOrigenConfig.GuardarOrigen(item.Guid);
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
        _chkRecursivo.Enabled = carpetas;

        if (esAdd)
        {
            _lblFuenteInfo.Text = $"XML ya cargados en el ADD · {item!.Nombre}";
        }
        else
        {
            _lblFuenteInfo.Text = item?.EsProyecto == true
                ? $"Carpeta del proyecto: {SesionCliente.CarpetaXmlDefecto}"
                : _carpetas.Count == 0
                    ? "Sin carpetas: agrégalas en Configuración y Base de datos."
                    : $"{_carpetas.Count} carpeta(s) configurada(s) de XML.";
        }
    }

    private string RfcClasificacion => (_fuenteEsAdd
        ? _empresaAddRfc : SesionCliente.Actual?.Rfc ?? "").Trim();

    /// <summary>Aplica el rango de fechas y los filtros disponibles.</summary>
    private void AplicarFiltroYCarga()
    {
        var condiciones = new List<string>();

        condiciones.Add($"[FechaValor] >= #{_dtpDesde.Value.ToString("MM/dd/yyyy", CultureInfo.InvariantCulture)}#");
        condiciones.Add($"[FechaValor] < #{_dtpHasta.Value.Date.AddDays(1).ToString("MM/dd/yyyy", CultureInfo.InvariantCulture)}#");

        string rfc = RfcClasificacion;
        if (rfc.Length > 0)
            condiciones.Add($"[{(_emitidasSeleccionadas ? "Rfc" : "RfcReceptor")}] = '{EscaparSql(rfc)}'");
        else
            condiciones.Add("[Tipo] = '__RFC_NO_CONFIGURADO__'");

        condiciones.Add($"[Tipo] = '{TipoSeleccionado}'");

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

        try
        {
            _dt.DefaultView.RowFilter = string.Join(" AND ", condiciones);
            _dt.DefaultView.Sort = "";
        }
        catch
        {
            _dt.DefaultView.RowFilter = string.Join(" AND ", condiciones.Take(4));
            _dt.DefaultView.Sort = "";
        }

        AplicarSeleccionPorFiltros();
        ActualizarHabilitados();
        if (rfc.Length == 0)
            Estado("Configura el RFC del cliente o de la empresa del ADD para separar emitidas y recibidas.", true);
        else
            Estado($"{_dt.DefaultView.Count} XML de {VistaSeleccionada}.",
                _dt.DefaultView.Count == 0);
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
        // Marca automáticamente las facturas visibles; el usuario puede desmarcarlas.
        if (_dt.Rows.Count == 0) return;

        _grid.EndEdit();
        _grid.EndEdit();
        foreach (DataGridViewRow row in _grid.Rows)
        {
            if (row.IsNewRow) continue;
            if (!row.Visible) continue;
            row.Cells["Sel"].Value = !_pagosSeleccionados;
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
        // Solo se generan las filas visibles con los filtros actuales.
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
            _modo, _cuadre, CopiadoraXmlService.UmbralConfianza, false, false, overrides,
            PreferenciasContabilizador.ModoReferencia, PreferenciasContabilizador.PrefijoReferencia,
            PreferenciasContabilizador.ModoConcepto, PreferenciasContabilizador.PrefijoConcepto);

        AsientosGenerados.Clear();
        AsientosGenerados.AddRange(resultado.Asientos);
        PeriodoGenerado = resultado.Asientos.Select(a => a.Periodo).FirstOrDefault(p => p.Length > 0)
            ?? PeriodoUtil.De(_dtpDesde.Value.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture));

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
        _btnRecargar.Enabled = !ocupado;
        _cmbFuente.Enabled = !ocupado;
        _grupoEmitidas.Enabled = !ocupado;
        _grupoRecibidas.Enabled = !ocupado;
        _dtpDesde.Enabled = !ocupado;
        _dtpHasta.Enabled = !ocupado;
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
        public bool EsProyecto { get; init; }
        public override string ToString() => EsCarpeta ? Nombre : $"ADD · {Nombre}";
    }

}
