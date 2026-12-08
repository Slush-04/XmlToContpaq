using System.Data;
using System.Drawing.Printing;

namespace XmlToContpaqi;

/// <summary>FASE 2: Contabilizador de asientos manuales + plantillas, exporta TXT CONTPAQi.</summary>
public sealed class PaginaContabilizador : TabPage
{
    private DataTable _dtLineas = null!;
    private DataGridView _grid = null!;
    private ComboBox _cmbPlantillas = null!;
    private DateTimePicker _dtpFecha = null!;
    private TextBox _txtFolio = null!, _txtConcepto = null!;
    private TextBox _txtBuscarCuenta = null!;
    private ListBox _lstCuentas = null!;
    private Panel _cardGrid = null!;
    private TableLayoutPanel _tlTotales = null!;
    private Label _lblTotales = null!, _lblTotalCargo = null!, _lblTotalAbono = null!, _lblDiferencia = null!;
    private ComboBox _cmbTipo = null!;
    private ComboBox _cmbModo = null!;
    private TextBox _txtCuadre = null!;
    private Label _lblCuadre = null!;
    private ListBox _lstAsientos = null!;
    private ComboBox _cmbPeriodo = null!;
    private Label _lblPeriodoInfo = null!;
    private Panel _pnlAsientos = null!;
    private TableLayoutPanel _tlCuerpo = null!;
    private BotonHerramienta _btnAsientos = null!;
    private string _periodoSel = "";
    private string _cuadreActual = "";
    private List<AsientoManual> _asientos = new();
    private List<PlantillaAsiento> _plantillas = new();
    private int _editandoId = 0;
    private IReadOnlyList<CuentaCatalogo>? _catalogoCache;
    private Dictionary<string, string> _nombresCuenta = new(StringComparer.OrdinalIgnoreCase);

    public PaginaContabilizador()
    {
        Text = "Contabilizador";
        BackColor = Tema.Superficie;
        Padding = new Padding(18, 10, 18, 10);

        _dtLineas = new DataTable();
        _dtLineas.Columns.Add("No");
        _dtLineas.Columns.Add("Cuenta");
        _dtLineas.Columns.Add("Nombre");
        _dtLineas.Columns.Add("Cargo");
        _dtLineas.Columns.Add("Abono");
        _dtLineas.Columns.Add("Referencia");
        _dtLineas.Columns.Add("Concepto");

        // ===== 1. Barra de herramientas: iconos compactos con las acciones del contabilizador =====
        var pnlToolbar = new Panel { Dock = DockStyle.Top, Height = 66, BackColor = Tema.Papel };
        Tema.LineaInferior(pnlToolbar, Tema.Borde);

        var tlHerramientas = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 7,
            RowCount = 1,
            Padding = new Padding(8, 2, 8, 2),
            BackColor = Tema.Papel
        };
        tlHerramientas.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 34F));
        tlHerramientas.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 1F));
        tlHerramientas.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 22F));
        tlHerramientas.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 1F));
        tlHerramientas.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 22F));
        tlHerramientas.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 1F));
        tlHerramientas.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 22F));
        var bGuardar = CrearHerramienta("Guardar", "\uE74E", true);
        var bBorrar = CrearHerramienta("Borrar", "\uE74D");
        var bCopiar = CrearHerramienta("Copiar", "\uE8C8");
        var bImprimir = CrearHerramienta("Imprimir", "\uE749");
        var bGuardarPlantilla = CrearHerramienta("Guardar plantilla", "\uE8A5");
        var bPlantillas = CrearHerramienta("Plantillas", "\uE8F1");
        var bAdd = CrearHerramienta("ADD", "\uE8EC");
        var bFacturas = CrearHerramienta("Facturas XML", "\uE7C3");
        _btnAsientos = CrearHerramienta("Asientos", "\uE81C");
        var bExportar = CrearHerramienta("Exportar TXT", "\uE896");

        bGuardar.Click += (_, _) => GuardarAsiento();
        bBorrar.Click += (_, _) => BorrarLineaActual();
        bCopiar.Click += (_, _) => CopiarLineaActual();
        bImprimir.Click += (_, _) => ImprimirAsiento();
        bGuardarPlantilla.Click += (_, _) => GuardarPlantilla();
        bPlantillas.Click += (_, _) => MostrarMenuPlantillas(bPlantillas);
        bAdd.Click += (_, _) => IrAMetadatosAdd();
        bFacturas.Click += (_, _) => GenerarDesdeFacturas();
        _btnAsientos.Click += (_, _) => AlternarAsientos();
        bExportar.Click += (_, _) => Exportar();

        FlowLayoutPanel CrearGrupoHerramientas(params Control[] controles)
        {
            var grupo = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                AutoScroll = true,
                Padding = new Padding(4, 0, 4, 0),
                Margin = new Padding(0),
                BackColor = Tema.Papel
            };
            grupo.Controls.AddRange(controles);
            return grupo;
        }

        // Los cuatro grupos se distribuyen por toda la barra para equilibrar el espacio.
        tlHerramientas.Controls.Add(CrearGrupoHerramientas(bGuardar, bBorrar, bCopiar, bImprimir), 0, 0);
        tlHerramientas.Controls.Add(new Panel { Dock = DockStyle.Fill, BackColor = Tema.Borde, Margin = new Padding(0, 12, 0, 12) }, 1, 0);
        tlHerramientas.Controls.Add(CrearGrupoHerramientas(bGuardarPlantilla, bPlantillas), 2, 0);
        tlHerramientas.Controls.Add(new Panel { Dock = DockStyle.Fill, BackColor = Tema.Borde, Margin = new Padding(0, 12, 0, 12) }, 3, 0);
        tlHerramientas.Controls.Add(CrearGrupoHerramientas(bFacturas, bAdd), 4, 0);
        tlHerramientas.Controls.Add(new Panel { Dock = DockStyle.Fill, BackColor = Tema.Borde, Margin = new Padding(0, 12, 0, 12) }, 5, 0);
        tlHerramientas.Controls.Add(CrearGrupoHerramientas(_btnAsientos, bExportar), 6, 0);
        pnlToolbar.Controls.Add(tlHerramientas);

        var tipHerramientas = new ToolTip();
        tipHerramientas.SetToolTip(bGuardar, "Guardar el asiento contable");
        tipHerramientas.SetToolTip(bBorrar, "Eliminar el movimiento seleccionado");
        tipHerramientas.SetToolTip(bCopiar, "Duplicar el movimiento seleccionado");
        tipHerramientas.SetToolTip(bImprimir, "Vista previa e impresión del asiento");
        tipHerramientas.SetToolTip(bGuardarPlantilla, "Guardar las líneas actuales como plantilla");
        tipHerramientas.SetToolTip(bPlantillas, "Nueva, editar o cargar plantillas");
        tipHerramientas.SetToolTip(bAdd, "Ir a Metadatos ADD");
        tipHerramientas.SetToolTip(bFacturas, "Cargar facturas desde el visor de XML");
        tipHerramientas.SetToolTip(_btnAsientos, "Mostrar u ocultar los asientos guardados del periodo");
        tipHerramientas.SetToolTip(bExportar, "Exportar los asientos al TXT de CONTPAQi");

        // ===== 2. Encabezado del asiento =====
        var pnlEncabezado = new Panel
        {
            Dock = DockStyle.Top,
            Height = 54,
            BackColor = Tema.Papel,
            Padding = new Padding(14, 3, 14, 4)
        };
        Tema.LineaInferior(pnlEncabezado, Tema.Borde);
        var tlEncabezado = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 4,
            RowCount = 2,
            BackColor = Tema.Papel
        };
        tlEncabezado.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 160F));
        tlEncabezado.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 190F));
        tlEncabezado.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 130F));
        tlEncabezado.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
        tlEncabezado.RowStyles.Add(new RowStyle(SizeType.Absolute, 17F));
        tlEncabezado.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

        _dtpFecha = new DateTimePicker
        {
            Format = DateTimePickerFormat.Custom,
            CustomFormat = "dd/MM/yyyy",
            Value = DateTime.Today,
            Dock = DockStyle.Fill,
            Margin = new Padding(0, 0, 12, 0)
        };
        _cmbTipo = new ComboBox
        {
            DropDownStyle = ComboBoxStyle.DropDownList,
            Dock = DockStyle.Fill,
            Margin = new Padding(0, 0, 12, 0)
        };
        _cmbTipo.Items.AddRange(new object[] { "1 · Ingreso", "2 · Egreso", "3 · Diario" });
        _cmbTipo.SelectedIndex = 2;
        _txtFolio = new TextBox { Text = "1", Dock = DockStyle.Fill, Margin = new Padding(0, 0, 12, 0) };
        _txtConcepto = new TextBox { Dock = DockStyle.Fill, PlaceholderText = "Concepto del asiento" };

        string[] titulosEnc = { "FECHA *", "TIPO *", "NÚMERO *", "CONCEPTO *" };
        Control[] controlesEnc = { _dtpFecha, _cmbTipo, _txtFolio, _txtConcepto };
        for (int i = 0; i < 4; i++)
        {
            tlEncabezado.Controls.Add(new Label
            {
                Text = titulosEnc[i],
                Dock = DockStyle.Fill,
                Font = Tema.FB(7.5F),
                ForeColor = Tema.Apagado,
                TextAlign = ContentAlignment.BottomLeft,
                Margin = new Padding(0)
            }, i, 0);
            tlEncabezado.Controls.Add(controlesEnc[i], i, 1);
        }
        pnlEncabezado.Controls.Add(tlEncabezado);

        // ===== 3. Parámetros de generación =====
        var pnlParams = new Panel
        {
            Dock = DockStyle.Top,
            Height = 50,
            BackColor = Tema.Papel,
            Padding = new Padding(14, 3, 14, 3)
        };
        Tema.LineaInferior(pnlParams, Tema.Borde);

        var tlParams = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 4,
            RowCount = 2,
            BackColor = Tema.Papel
        };
        tlParams.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 380F));
        tlParams.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 230F));
        tlParams.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 290F));
        tlParams.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
        tlParams.RowStyles.Add(new RowStyle(SizeType.Absolute, 16F));
        tlParams.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

        tlParams.Controls.Add(CrearEtiquetaCampo("PLANTILLA DE ASIENTO"), 0, 0);
        tlParams.Controls.Add(CrearEtiquetaCampo("MODO AL GENERAR"), 1, 0);
        tlParams.Controls.Add(CrearEtiquetaCampo("CUENTA DE CUADRE"), 2, 0);
        tlParams.Controls.Add(CrearEtiquetaCampo("FLUJO RÁPIDO"), 3, 0);

        var flujoPlantilla = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            Margin = new Padding(0),
            BackColor = Tema.Papel
        };
        _cmbPlantillas = new ComboBox
        {
            DropDownStyle = ComboBoxStyle.DropDownList,
            Width = 236,
            DropDownWidth = 460,
            Margin = new Padding(0, 2, 4, 0)
        };
        var btnNuevaPlantilla = CrearBotonPequeno("Nueva…", 62);
        btnNuevaPlantilla.Click += (_, _) => NuevaPlantilla();
        var btnEditarPlantilla = CrearBotonPequeno("Editar…", 62);
        btnEditarPlantilla.Click += (_, _) => EditarPlantilla();
        flujoPlantilla.Controls.Add(_cmbPlantillas);
        flujoPlantilla.Controls.Add(btnNuevaPlantilla);
        flujoPlantilla.Controls.Add(btnEditarPlantilla);
        tlParams.Controls.Add(flujoPlantilla, 0, 1);

        _cmbModo = new ComboBox
        {
            DropDownStyle = ComboBoxStyle.DropDownList,
            Dock = DockStyle.Fill,
            Margin = new Padding(0, 2, 10, 0)
        };
        _cmbModo.Items.AddRange(new object[] { "Un asiento por factura", "Un solo asiento (todo)", "Una póliza por proveedor" });
        _cmbModo.SelectedIndex = 0;
        tlParams.Controls.Add(_cmbModo, 1, 1);

        var flujoCuadre = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            Margin = new Padding(0),
            BackColor = Tema.Papel
        };
        _txtCuadre = new TextBox { Width = 118, Margin = new Padding(0, 2, 0, 0) };
        ConfigurarAutocompletadoCuadre(_txtCuadre);
        _txtCuadre.Leave += (_, _) =>
        {
            _txtCuadre.Text = CuentasDisponibles.SoloCodigo(_txtCuadre.Text);
            _lblCuadre.Text = NombreCuenta(_txtCuadre.Text);
        };
        _lblCuadre = new Label
        {
            AutoSize = false,
            Width = 156,
            Height = 22,
            Font = Tema.F(8F),
            ForeColor = Tema.Tenue,
            AutoEllipsis = true,
            TextAlign = ContentAlignment.MiddleLeft,
            Margin = new Padding(6, 4, 0, 0)
        };
        flujoCuadre.Controls.Add(_txtCuadre);
        flujoCuadre.Controls.Add(_lblCuadre);
        tlParams.Controls.Add(flujoCuadre, 2, 1);

        var lblAyudaFlujo = new Label
        {
            Text = "Las plantillas XML arman las líneas desde el visor de facturas.",
            Dock = DockStyle.Fill,
            Font = Tema.F(8F),
            ForeColor = Tema.Tenue,
            TextAlign = ContentAlignment.MiddleLeft,
            AutoEllipsis = true,
            Margin = new Padding(0)
        };
        tlParams.Controls.Add(lblAyudaFlujo, 3, 1);
        pnlParams.Controls.Add(tlParams);

        // ===== 4. Tabla principal de movimientos =====
        _grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            AutoGenerateColumns = false,
            BackgroundColor = Tema.Papel,
            AllowUserToAddRows = true,
            AllowUserToDeleteRows = false,
            RowHeadersVisible = false
        };
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            DataPropertyName = "No",
            HeaderText = "No.",
            Name = "No",
            Width = 48,
            ReadOnly = true,
            DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleCenter }
        });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Cuenta", HeaderText = "Cuenta", Name = "Cuenta", Width = 130 });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Nombre", HeaderText = "Nombre", Name = "Nombre", Width = 235, ReadOnly = true });
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            DataPropertyName = "Cargo",
            HeaderText = "Cargo",
            Name = "Cargo",
            Width = 110,
            DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleRight }
        });
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            DataPropertyName = "Abono",
            HeaderText = "Abono",
            Name = "Abono",
            Width = 110,
            DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleRight }
        });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Referencia", HeaderText = "Referencia", Name = "Referencia", Width = 120 });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Concepto", HeaderText = "Concepto", Name = "Concepto", Width = 220 });
        _grid.Columns["Concepto"].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
        _grid.DataSource = _dtLineas;
        _grid.CellEndEdit += (_, e) =>
        {
            if (e.RowIndex >= 0 && e.ColumnIndex >= 0 && _grid.Columns[e.ColumnIndex].Name == "Cuenta")
                RellenarNombre(e.RowIndex);
            Renumerar();
            ActualizarTotales();
        };
        _grid.UserDeletedRow += (_, _) => { Renumerar(); ActualizarTotales(); };
        _grid.Scroll += (_, _) => OcultarListaCuentas();
        _grid.KeyDown += GridKeyDown;
        _grid.CellDoubleClick += GridCellDoubleClick;
        _grid.CellMouseClick += GridCellMouseClick;
        CuentasDisponibles.Habilitar(_grid, "Cuenta");

        _cardGrid = new Panel { Dock = DockStyle.Fill, BackColor = Tema.Papel, Margin = new Padding(0) };
        Tema.EstilizarTarjeta(_cardGrid);

        // Buscador de cuentas: escribe código o nombre y elige de la lista.
        var pnlBuscar = new Panel { Dock = DockStyle.Top, Height = 38, BackColor = Tema.Papel, Padding = new Padding(10, 2, 10, 2) };
        Tema.LineaInferior(pnlBuscar);
        var tlBuscar = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 3,
            RowCount = 1,
            Margin = new Padding(0),
            BackColor = Tema.Papel
        };
        tlBuscar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 120F));
        tlBuscar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 40F));
        tlBuscar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 60F));
        var lblBuscarCuenta = new Label
        {
            Text = "BUSCAR CUENTA",
            Dock = DockStyle.Fill,
            Font = Tema.FB(8F),
            ForeColor = Tema.Apagado,
            TextAlign = ContentAlignment.MiddleLeft,
            Margin = new Padding(0)
        };
        _txtBuscarCuenta = new TextBox
        {
            Dock = DockStyle.Fill,
            Margin = new Padding(0, 1, 12, 1),
            PlaceholderText = "Código o nombre de la cuenta..."
        };
        var lblAyudaBuscar = new Label
        {
            Text = "Escribe y elige de la lista · Enter inserta abajo",
            Dock = DockStyle.Fill,
            Font = Tema.F(8.5F),
            ForeColor = Tema.Tenue,
            TextAlign = ContentAlignment.MiddleLeft,
            AutoEllipsis = true,
            Margin = new Padding(0)
        };
        tlBuscar.Controls.Add(lblBuscarCuenta, 0, 0);
        tlBuscar.Controls.Add(_txtBuscarCuenta, 1, 0);
        tlBuscar.Controls.Add(lblAyudaBuscar, 2, 0);
        pnlBuscar.Controls.Add(tlBuscar);

        // Pie de totales: resumen del asiento y sumas alineadas con la tabla.
        var pnlSumas = new Panel { Dock = DockStyle.Bottom, Height = 46, BackColor = Tema.Superficie2 };
        Tema.LineaSuperior(pnlSumas, Tema.BordeFuerte);
        _tlTotales = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 7,
            RowCount = 2,
            Margin = new Padding(0),
            Padding = new Padding(10, 0, 10, 0)
        };
        _tlTotales.RowStyles.Add(new RowStyle(SizeType.Percent, 50F));
        _tlTotales.RowStyles.Add(new RowStyle(SizeType.Percent, 50F));
        _tlTotales.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 48F));
        _tlTotales.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 130F));
        _tlTotales.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 235F));
        _tlTotales.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 110F));
        _tlTotales.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 110F));
        _tlTotales.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 120F));
        _tlTotales.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

        _lblTotales = new Label
        {
            Text = "",
            Dock = DockStyle.Fill,
            Font = Tema.FB(9F),
            ForeColor = Tema.Tinta,
            TextAlign = ContentAlignment.MiddleLeft
        };
        _tlTotales.Controls.Add(_lblTotales, 0, 0);
        _tlTotales.SetColumnSpan(_lblTotales, 3);
        _tlTotales.SetRowSpan(_lblTotales, 2);

        var lblCargosCap = new Label
        {
            Text = "CARGOS",
            Dock = DockStyle.Fill,
            Font = Tema.FB(7.5F),
            ForeColor = Tema.Apagado,
            TextAlign = ContentAlignment.BottomRight,
            Padding = new Padding(0, 0, 8, 0)
        };
        var lblAbonosCap = new Label
        {
            Text = "ABONOS",
            Dock = DockStyle.Fill,
            Font = Tema.FB(7.5F),
            ForeColor = Tema.Apagado,
            TextAlign = ContentAlignment.BottomRight,
            Padding = new Padding(0, 0, 8, 0)
        };
        var lblDiferenciaCap = new Label
        {
            Text = "DIFERENCIA",
            Dock = DockStyle.Fill,
            Font = Tema.FB(7.5F),
            ForeColor = Tema.Apagado,
            TextAlign = ContentAlignment.BottomRight,
            Padding = new Padding(0, 0, 8, 0)
        };
        _lblTotalCargo = new Label
        {
            Text = "0.00",
            Dock = DockStyle.Fill,
            Font = Tema.FB(9F),
            ForeColor = Tema.Tinta,
            TextAlign = ContentAlignment.TopRight,
            Padding = new Padding(0, 0, 8, 0)
        };
        _lblTotalAbono = new Label
        {
            Text = "0.00",
            Dock = DockStyle.Fill,
            Font = Tema.FB(9F),
            ForeColor = Tema.Tinta,
            TextAlign = ContentAlignment.TopRight,
            Padding = new Padding(0, 0, 8, 0)
        };
        _lblDiferencia = new Label
        {
            Text = "0.00",
            Dock = DockStyle.Fill,
            Font = Tema.FB(9F),
            ForeColor = Tema.Tinta,
            TextAlign = ContentAlignment.TopRight,
            Padding = new Padding(0, 0, 8, 0)
        };

        _tlTotales.Controls.Add(lblCargosCap, 3, 0);
        _tlTotales.Controls.Add(lblAbonosCap, 4, 0);
        _tlTotales.Controls.Add(lblDiferenciaCap, 5, 0);
        _tlTotales.Controls.Add(_lblTotalCargo, 3, 1);
        _tlTotales.Controls.Add(_lblTotalAbono, 4, 1);
        _tlTotales.Controls.Add(_lblDiferencia, 5, 1);
        pnlSumas.Controls.Add(_tlTotales);

        _lstCuentas = new ListBox
        {
            Visible = false,
            BorderStyle = BorderStyle.FixedSingle,
            IntegralHeight = false,
            Width = 420,
            Height = 180
        };
        _lstCuentas.MouseDown += (_, e) =>
        {
            int i = _lstCuentas.IndexFromPoint(e.Location);
            if (i < 0) return;
            _lstCuentas.SelectedIndex = i;
            InsertarCuentaSeleccionada();
        };

        _txtBuscarCuenta.TextChanged += (_, _) => FiltrarCuentas();
        _txtBuscarCuenta.KeyDown += BuscarCuentaKeyDown;
        _txtBuscarCuenta.Leave += (_, _) =>
        {
            // Al hacer clic en la lista, el foco se va del cuadro: no cerrarla antes del clic.
            if (_lstCuentas.Visible &&
                _lstCuentas.Bounds.Contains(_cardGrid.PointToClient(Cursor.Position))) return;
            OcultarListaCuentas();
        };

        _cardGrid.Controls.Add(_grid);
        _cardGrid.Controls.Add(pnlSumas);
        _cardGrid.Controls.Add(pnlBuscar);
        _cardGrid.Controls.Add(_lstCuentas);
        _cardGrid.Resize += (_, _) => OcultarListaCuentas();

        // ===== 5. Panel lateral: asientos guardados del periodo (oculto por defecto) =====
        var pnlDer = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Tema.Superficie,
            Padding = new Padding(12, 0, 0, 0),
            Margin = new Padding(0),
            Visible = false
        };
        _pnlAsientos = pnlDer;
        var cardDer = new Panel { Dock = DockStyle.Fill, BackColor = Tema.Papel };
        Tema.EstilizarTarjeta(cardDer);

        var tlDer = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 5,
            Padding = new Padding(10, 8, 10, 8),
            BackColor = Tema.Papel,
            Margin = new Padding(0)
        };
        tlDer.RowStyles.Add(new RowStyle(SizeType.Absolute, 22F));
        tlDer.RowStyles.Add(new RowStyle(SizeType.Absolute, 16F));
        tlDer.RowStyles.Add(new RowStyle(SizeType.Absolute, 28F));
        tlDer.RowStyles.Add(new RowStyle(SizeType.Absolute, 40F));
        tlDer.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

        var cabeceraAsientos = new Panel { Dock = DockStyle.Fill, BackColor = Tema.Papel };
        var lblTituloAsientos = new Label
        {
            Text = "ASIENTOS GUARDADOS",
            Dock = DockStyle.Fill,
            Font = Tema.FB(8F),
            ForeColor = Tema.Tinta,
            TextAlign = ContentAlignment.MiddleLeft
        };
        var lblCerrarAsientos = new Label
        {
            Text = "\u2715",
            Dock = DockStyle.Right,
            Width = 22,
            TextAlign = ContentAlignment.MiddleCenter,
            Font = Tema.F(9F),
            ForeColor = Tema.Apagado,
            Cursor = Cursors.Hand
        };
        lblCerrarAsientos.Click += (_, _) => AlternarAsientos(false);
        cabeceraAsientos.Controls.Add(lblTituloAsientos);
        cabeceraAsientos.Controls.Add(lblCerrarAsientos);

        var lblPeriodo = new Label
        {
            Text = "PERIODO CONTABLE",
            Dock = DockStyle.Fill,
            Font = Tema.FB(7.5F),
            ForeColor = Tema.Apagado,
            TextAlign = ContentAlignment.BottomLeft
        };
        _cmbPeriodo = new ComboBox
        {
            DropDownStyle = ComboBoxStyle.DropDownList,
            Dock = DockStyle.Fill,
            Margin = new Padding(0, 2, 0, 2)
        };
        _lblPeriodoInfo = new Label
        {
            Dock = DockStyle.Fill,
            Font = Tema.F(8F),
            ForeColor = Tema.Tenue,
            TextAlign = ContentAlignment.TopLeft
        };
        _lstAsientos = new ListBox
        {
            Dock = DockStyle.Fill,
            BorderStyle = BorderStyle.None,
            IntegralHeight = false
        };
        _lstAsientos.DoubleClick += (_, _) => CargarAsiento();

        var lblHintAsientos = new Label
        {
            Text = "Doble clic para abrir un asiento.",
            Dock = DockStyle.Bottom,
            Height = 20,
            Font = Tema.F(7.5F),
            ForeColor = Tema.Tenue,
            TextAlign = ContentAlignment.MiddleLeft
        };

        tlDer.Controls.Add(cabeceraAsientos, 0, 0);
        tlDer.Controls.Add(lblPeriodo, 0, 1);
        tlDer.Controls.Add(_cmbPeriodo, 0, 2);
        tlDer.Controls.Add(_lblPeriodoInfo, 0, 3);
        tlDer.Controls.Add(_lstAsientos, 0, 4);
        cardDer.Controls.Add(tlDer);
        cardDer.Controls.Add(lblHintAsientos);
        pnlDer.Controls.Add(cardDer);

        // ===== 6. Cuerpo: tabla de movimientos a todo lo ancho; el panel se abre desde la barra =====
        _tlCuerpo = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            BackColor = Tema.Superficie,
            Margin = new Padding(0)
        };
        _tlCuerpo.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
        _tlCuerpo.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 0F));
        _tlCuerpo.Controls.Add(_cardGrid, 0, 0);
        _tlCuerpo.Controls.Add(pnlDer, 1, 0);

        Controls.Add(_tlCuerpo);
        Controls.Add(pnlParams);
        Controls.Add(pnlEncabezado);
        Controls.Add(pnlToolbar);

        Tema.Aplicar(this);
        Recargar();
        _txtBuscarCuenta.Focus();
    }

    private void Recargar()
    {
        _asientos = DbService.ObtenerAsientos();
        _plantillas = DbService.ObtenerPlantillas();
        _cmbPlantillas.Items.Clear();
        foreach (var p in _plantillas) _cmbPlantillas.Items.Add(p.Nombre);
        if (_cmbPlantillas.Items.Count > 0 && _cmbPlantillas.SelectedIndex < 0) _cmbPlantillas.SelectedIndex = 0;
        if (_txtCuadre.Text.Trim().Length == 0)
            _txtCuadre.Text = DbService.ObtenerConfig("cuenta_cuadre", "");
        _cuadreActual = CuentasDisponibles.SoloCodigo(_txtCuadre.Text);
        _lblCuadre.Text = NombreCuenta(_cuadreActual);
        RefrescarNombresCuenta();
        RefrescarPeriodos();
        ActualizarTotales();
    }

    /// <summary>Autocompletado del catálogo en un TextBox de cuenta.</summary>
    private static void ConfigurarAutocompletadoCuadre(TextBox tb)
    {
        var fuente = new AutoCompleteStringCollection();
        var sugerencias = CuentasDisponibles.ConstruirSugerencias();
        if (sugerencias.Length > 0) fuente.AddRange(sugerencias);
        tb.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
        tb.AutoCompleteSource = AutoCompleteSource.CustomSource;
        tb.AutoCompleteCustomSource = fuente;
    }

    /// <summary>Vuelve a llenar el combo de periodos conservando el filtro elegido.</summary>
    private void RefrescarPeriodos()
    {
        var valores = _asientos
            .Select(a => a.Periodo)
            .Where(p => p.Length > 0)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .OrderByDescending(p => p, StringComparer.OrdinalIgnoreCase)
            .ToList();

        if (_periodoSel.Length > 0 && !valores.Contains(_periodoSel, StringComparer.OrdinalIgnoreCase))
            valores.Insert(0, _periodoSel);

        // Al abrir, si aún no hay filtro, mostrar el mes más reciente con asientos.
        if (_periodoSel.Length == 0 && valores.Count > 0)
            _periodoSel = valores[0];

        _cmbPeriodo.SelectedIndexChanged -= PeriodoCambiado;
        _cmbPeriodo.BeginUpdate();
        _cmbPeriodo.Items.Clear();
        _cmbPeriodo.Items.Add(new PeriodoItem { Valor = "" });
        foreach (string p in valores) _cmbPeriodo.Items.Add(new PeriodoItem { Valor = p });

        int idx = 0;
        for (int i = 1; i < _cmbPeriodo.Items.Count; i++)
            if (_cmbPeriodo.Items[i] is PeriodoItem it &&
                it.Valor.Equals(_periodoSel, StringComparison.OrdinalIgnoreCase))
            {
                idx = i;
                break;
            }

        _cmbPeriodo.SelectedIndex = idx;
        _periodoSel = (_cmbPeriodo.SelectedItem as PeriodoItem)?.Valor ?? "";
        _cmbPeriodo.SelectedIndexChanged += PeriodoCambiado;
        _cmbPeriodo.EndUpdate();

        AplicarFiltroPeriodo();
    }

    private void PeriodoCambiado(object? sender, EventArgs e)
    {
        _periodoSel = (_cmbPeriodo.SelectedItem as PeriodoItem)?.Valor ?? "";
        AplicarFiltroPeriodo();
    }

    /// <summary>Asientos visibles según el periodo elegido (todos si no hay filtro).</summary>
    private List<AsientoManual> AsientosFiltrados =>
        _periodoSel.Length == 0
            ? _asientos.ToList()
            : _asientos.Where(a => a.Periodo.Equals(_periodoSel, StringComparison.OrdinalIgnoreCase)).ToList();

    private void AplicarFiltroPeriodo()
    {
        var filtrados = AsientosFiltrados;
        _lstAsientos.BeginUpdate();
        _lstAsientos.Items.Clear();
        foreach (var a in filtrados)
        {
            bool cuadre = _cuadreActual.Length > 0 &&
                          a.Lineas.Any(l => l.Cuenta.Equals(_cuadreActual, StringComparison.OrdinalIgnoreCase));
            string periodo = a.Periodo.Length > 0 ? PeriodoUtil.Etiqueta(a.Periodo) : "Sin periodo";
            string marca = !a.EstaCuadrado ? "  ⚠ no cuadra" : cuadre ? "  ⚠ cuadre" : "";
            string prefijo = _periodoSel.Length == 0 ? periodo + " · " : "";
            _lstAsientos.Items.Add(new AsientoLista
            {
                Asiento = a,
                Texto = $"{prefijo}{a.Folio} · {a.Concepto}{marca}"
            });
        }
        _lstAsientos.EndUpdate();

        decimal cargos = filtrados.Sum(a => a.TotalCargos);
        decimal abonos = filtrados.Sum(a => a.TotalAbonos);
        int descuadrados = filtrados.Count(a => !a.EstaCuadrado);
        _lblPeriodoInfo.Text = filtrados.Count == 0
            ? "Sin asientos en este periodo."
            : $"{filtrados.Count} asiento(s) · C {cargos:N2} / A {abonos:N2}" +
              (descuadrados > 0 ? $" · {descuadrados} sin cuadrar" : "");
        _lblPeriodoInfo.ForeColor = descuadrados > 0 ? Tema.Tinta : Tema.Tenue;
    }

    /// <summary>Selecciona el periodo indicado en el filtro (usado al abrir la copiadora).</summary>
    private void SeleccionarPeriodo(string periodo)
    {
        if (string.IsNullOrWhiteSpace(periodo)) return;
        _periodoSel = PeriodoUtil.Normalizar(periodo);

        for (int i = 0; i < _cmbPeriodo.Items.Count; i++)
            if (_cmbPeriodo.Items[i] is PeriodoItem it &&
                it.Valor.Equals(_periodoSel, StringComparison.OrdinalIgnoreCase))
            {
                _cmbPeriodo.SelectedIndex = i;
                return;
            }

        RefrescarPeriodos();
    }

    /// <summary>Elemento del combo de periodos: guarda "yyyy-MM" y muestra el mes en palabra.</summary>
    private sealed class PeriodoItem
    {
        public string Valor { get; init; } = "";
        public override string ToString() => Valor.Length == 0 ? "Todos los periodos" : PeriodoUtil.Etiqueta(Valor);
    }

    /// <summary>Elemento de la lista de asientos: guarda el asiento y el texto ya formateado.</summary>
    private sealed class AsientoLista
    {
        public AsientoManual Asiento { get; init; } = null!;
        public string Texto { get; init; } = "";
        public override string ToString() => Texto;
    }

    /// <summary>Abre el visor de XML para elegir facturas y generar los movimientos.</summary>
    private void GenerarDesdeFacturas()
    {
        var plantilla = PlantillaSeleccionada;
        if (plantilla == null)
        {
            MessageBox.Show(this, "Crea o selecciona una plantilla de provisión (XML) primero.", "Contabilizador",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        if (!plantilla.EsPlantillaXml)
        {
            MessageBox.Show(this,
                "La plantilla elegida es manual. Para generar desde facturas usa una plantilla de provisión (XML).\n\n" +
                "Puedes crear una con «Nueva…».", "Contabilizador", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        int folioInicial = CopiadoraXmlService.SiguienteFolio(_asientos);
        var modo = ModoSeleccionado();
        string cuadre = CuentasDisponibles.SoloCodigo(_txtCuadre.Text);

        using var dlg = new VisorXmlForm(plantilla, modo, cuadre, _periodoSel, folioInicial);
        dlg.EnviarAMetadatosHandler = trabajos => EnviarAMetadatos?.Invoke(trabajos);

        var dueno = FindForm();
        var resultado = dueno != null ? dlg.ShowDialog(dueno) : dlg.ShowDialog();
        if (resultado != DialogResult.OK || dlg.AsientosGenerados.Count == 0) return;

        foreach (var a in dlg.AsientosGenerados)
            a.Id = DbService.GuardarAsiento(a);

        Recargar();
        SeleccionarPeriodo(dlg.PeriodoGenerado);

        MessageBox.Show(this,
            $"Se agregaron {dlg.AsientosGenerados.Count} asiento(s) al Contabilizador" +
            (dlg.PeriodoGenerado.Length > 0 ? $" en {PeriodoUtil.Etiqueta(dlg.PeriodoGenerado)}" : "") + ".\n" +
            "Revisa los marcados con «⚠ cuadre» (movimientos sin cuenta de proveedor).",
            "Contabilizador", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    /// <summary>Callback para enviar UUIDs a Metadatos ADD (lo asigna MainForm).</summary>
    public Action<IReadOnlyList<AddTrabajo>>? EnviarAMetadatos { get; set; }

    /// <summary>Genera un asiento sin factura desde los movimientos de la plantilla.</summary>
    private void GenerarSinFactura()
    {
        var plantilla = PlantillaSeleccionada;
        if (plantilla == null)
        {
            MessageBox.Show(this, "Crea o selecciona una plantilla primero.", "Contabilizador",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        using var dlg = new MontosForm(plantilla, CuentasDisponibles.Todas);
        var dueno = FindForm();
        var resultado = dueno != null ? dlg.ShowDialog(dueno) : dlg.ShowDialog();
        if (resultado != DialogResult.OK) return;

        var asiento = new AsientoManual
        {
            Fecha = _dtpFecha.Value.ToString("dd/MM/yyyy"),
            Folio = _txtFolio.Text.Trim(),
            TipoPol = _cmbTipo.SelectedIndex + 1,
            Concepto = string.IsNullOrWhiteSpace(dlg.Concepto) ? plantilla.Nombre : dlg.Concepto,
            Periodo = PeriodoUtil.De(_dtpFecha.Value.ToString("dd/MM/yyyy")),
            Lineas = dlg.Lineas
        };

        asiento.Id = DbService.GuardarAsiento(asiento);
        Recargar();
        SeleccionarPeriodo(asiento.Periodo);
        CargarAsientoEnGrid(asiento);
    }

    private ModoGeneracion ModoSeleccionado() => _cmbModo.SelectedIndex switch
    {
        1 => ModoGeneracion.UnaSola,
        2 => ModoGeneracion.PorProveedor,
        _ => ModoGeneracion.PorFactura
    };

    private PlantillaAsiento? PlantillaSeleccionada =>
        _cmbPlantillas.SelectedIndex >= 0 && _cmbPlantillas.SelectedIndex < _plantillas.Count
            ? _plantillas[_cmbPlantillas.SelectedIndex]
            : null;

    private void NuevaPlantilla()
    {
        using var dlg = new PlantillaForm(null);
        var dueno = FindForm();
        if ((dueno != null ? dlg.ShowDialog(dueno) : dlg.ShowDialog()) != DialogResult.OK) return;
        DbService.GuardarPlantilla(dlg.Plantilla);
        Recargar();
        int idx = _plantillas.FindIndex(p => p.Id == dlg.Plantilla.Id);
        if (idx >= 0) _cmbPlantillas.SelectedIndex = idx;
    }

    private void EditarPlantilla()
    {
        var p = PlantillaSeleccionada;
        if (p == null) { MessageBox.Show(this, "Selecciona una plantilla.", "Contabilizador", MessageBoxButtons.OK, MessageBoxIcon.Information); return; }
        using var dlg = new PlantillaForm(p);
        var dueno = FindForm();
        if ((dueno != null ? dlg.ShowDialog(dueno) : dlg.ShowDialog()) != DialogResult.OK) return;
        DbService.GuardarPlantilla(dlg.Plantilla);
        Recargar();
        int idx = _plantillas.FindIndex(x => x.Id == dlg.Plantilla.Id);
        if (idx >= 0) _cmbPlantillas.SelectedIndex = idx;
    }

    private void CargarAsientoEnGrid(AsientoManual a)
    {
        _editandoId = a.Id;
        if (AppService.TryParseFecha(a.Fecha, out var fecha) &&
            fecha >= _dtpFecha.MinDate && fecha <= _dtpFecha.MaxDate)
            _dtpFecha.Value = fecha;
        _txtFolio.Text = a.Folio;
        _cmbTipo.SelectedIndex = Math.Clamp(a.TipoPol - 1, 0, 2);
        _txtConcepto.Text = a.Concepto;
        _dtLineas.Rows.Clear();
        foreach (var l in a.Lineas)
            NuevaFila(l.Cuenta, l.Concepto, l.Referencia, l.Cargo.ToString("F2"), l.Abono.ToString("F2"));
        Renumerar();
        ActualizarTotales();
    }

    /// <summary>Nombre del catálogo para un código; se refresca solo si el catálogo cambió.</summary>
    private string NombreCuenta(string? codigo)
    {
        string cta = CuentasDisponibles.SoloCodigo(codigo);
        if (cta.Length == 0) return "";
        if (!ReferenceEquals(_catalogoCache, CuentasDisponibles.Todas)) RefrescarNombresCuenta();
        return _nombresCuenta.TryGetValue(cta, out var nombre) ? nombre : "";
    }

    private void RefrescarNombresCuenta()
    {
        _catalogoCache = CuentasDisponibles.Todas;
        _nombresCuenta = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var c in _catalogoCache)
            if (!string.IsNullOrWhiteSpace(c.Codigo)) _nombresCuenta[c.Codigo] = c.Nombre;
    }

    private DataRow NuevaFila(string cuenta = "", string concepto = "", string referencia = "", string cargo = "0.00", string abono = "0.00", int? indice = null)
    {
        var r = _dtLineas.NewRow();
        r["No"] = "";
        r["Cuenta"] = cuenta;
        r["Nombre"] = NombreCuenta(cuenta);
        r["Concepto"] = concepto;
        r["Referencia"] = referencia;
        r["Cargo"] = cargo;
        r["Abono"] = abono;
        int idx = Math.Clamp(indice ?? _dtLineas.Rows.Count, 0, _dtLineas.Rows.Count);
        _dtLineas.Rows.InsertAt(r, idx);
        return r;
    }

    /// <summary>Índice donde debe insertarse la siguiente línea: justo debajo de la actual.</summary>
    private int IndiceBajoActual()
    {
        int fila = _grid.CurrentRow?.Index ?? -1;
        if (fila < 0 || fila >= _dtLineas.Rows.Count) return _dtLineas.Rows.Count;
        return fila + 1;
    }

    private void SeleccionarFila(int fila, string columna)
    {
        if (fila < 0 || fila >= _grid.Rows.Count || _grid.Rows[fila].IsNewRow) return;
        _grid.CurrentCell = _grid.Rows[fila].Cells[columna];
        _grid.Focus();
    }

    private void AgregarLinea()
    {
        _grid.EndEdit();
        int idx = IndiceBajoActual();
        NuevaFila(indice: idx);
        Renumerar();
        SeleccionarFila(idx, "Cuenta");
        ActualizarTotales();
    }

    private void InsertarLineaEn(int indice)
    {
        _grid.EndEdit();
        int idx = Math.Clamp(indice, 0, _dtLineas.Rows.Count);
        NuevaFila(indice: idx);
        Renumerar();
        SeleccionarFila(idx, "Cuenta");
        ActualizarTotales();
    }

    private void DuplicarLinea(int fila)
    {
        if (fila < 0 || fila >= _dtLineas.Rows.Count) return;
        _grid.EndEdit();
        var o = _dtLineas.Rows[fila];
        NuevaFila(
            o["Cuenta"]?.ToString() ?? "",
            o["Concepto"]?.ToString() ?? "",
            o["Referencia"]?.ToString() ?? "",
            o["Cargo"]?.ToString() ?? "0.00",
            o["Abono"]?.ToString() ?? "0.00",
            fila + 1);
        Renumerar();
        SeleccionarFila(fila + 1, "Cargo");
        ActualizarTotales();
    }

    private void Renumerar()
    {
        int n = 0;
        foreach (DataRow r in _dtLineas.Rows)
        {
            if (r.RowState == DataRowState.Deleted) continue;
            r["No"] = (++n).ToString();
        }
    }

    /// <summary>Completa la columna Nombre cuando se captura el código de cuenta.</summary>
    private void RellenarNombre(int fila)
    {
        if (fila < 0 || fila >= _dtLineas.Rows.Count) return;
        var r = _dtLineas.Rows[fila];
        if (r.RowState == DataRowState.Deleted) return;
        string cta = CuentasDisponibles.SoloCodigo(r["Cuenta"]?.ToString());
        r["Cuenta"] = cta;
        r["Nombre"] = NombreCuenta(cta);
    }

    private void FiltrarCuentas()
    {
        string q = _txtBuscarCuenta.Text.Trim();
        if (q.Length == 0) { _lstCuentas.Items.Clear(); OcultarListaCuentas(); return; }

        var coincidencias = CuentasDisponibles.Todas
            .Where(c => !string.IsNullOrWhiteSpace(c.Codigo) &&
                        (c.Codigo.Contains(q, StringComparison.OrdinalIgnoreCase) ||
                         c.Nombre.Contains(q, StringComparison.OrdinalIgnoreCase)))
            .OrderBy(c => c.Codigo, StringComparer.OrdinalIgnoreCase)
            .Take(30)
            .ToList();

        if (coincidencias.Count == 0) { _lstCuentas.Items.Clear(); OcultarListaCuentas(); return; }

        _lstCuentas.BeginUpdate();
        try
        {
            _lstCuentas.Items.Clear();
            foreach (var c in coincidencias) _lstCuentas.Items.Add(c);
            _lstCuentas.SelectedIndex = 0;
        }
        finally { _lstCuentas.EndUpdate(); }

        MostrarListaCuentas();
    }

    private void MostrarListaCuentas()
    {
        var origen = _cardGrid.PointToClient(_txtBuscarCuenta.PointToScreen(Point.Empty));
        int alto = Math.Min(240, Math.Max(_lstCuentas.ItemHeight, _lstCuentas.Items.Count * _lstCuentas.ItemHeight + 4));
        int ancho = Math.Max(320, Math.Min(520, _cardGrid.ClientSize.Width - origen.X - 12));
        _lstCuentas.Bounds = new Rectangle(origen.X, _grid.Top + 1, ancho, alto);
        _lstCuentas.BringToFront();
        _lstCuentas.Visible = true;
    }

    private void OcultarListaCuentas()
    {
        if (_lstCuentas == null) return;
        _lstCuentas.Visible = false;
    }

    private void BuscarCuentaKeyDown(object? sender, KeyEventArgs e)
    {
        switch (e.KeyCode)
        {
            case Keys.Down:
                e.SuppressKeyPress = true;
                if (_lstCuentas.Visible && _lstCuentas.Items.Count > 0)
                    _lstCuentas.SelectedIndex = Math.Min(_lstCuentas.Items.Count - 1, _lstCuentas.SelectedIndex + 1);
                break;
            case Keys.Up:
                e.SuppressKeyPress = true;
                if (_lstCuentas.Visible && _lstCuentas.Items.Count > 0)
                    _lstCuentas.SelectedIndex = Math.Max(0, _lstCuentas.SelectedIndex - 1);
                break;
            case Keys.Enter:
                e.SuppressKeyPress = true;
                InsertarCuentaSeleccionada();
                break;
            case Keys.Escape:
                e.SuppressKeyPress = true;
                OcultarListaCuentas();
                break;
        }
    }

    /// <summary>Pasa la cuenta elegida a la línea actual (o crea una nueva si ya tiene cuenta).</summary>
    private void InsertarCuentaSeleccionada()
    {
        CuentaCatalogo? cuenta = _lstCuentas.Visible ? _lstCuentas.SelectedItem as CuentaCatalogo : null;
        if (cuenta == null)
        {
            string q = _txtBuscarCuenta.Text.Trim();
            cuenta = CuentasDisponibles.Todas.FirstOrDefault(c => c.Codigo.Equals(q, StringComparison.OrdinalIgnoreCase));
            if (cuenta == null) return;
        }

        _grid.EndEdit();
        int fila = _grid.CurrentRow?.Index ?? -1;
        bool esFilaNueva = fila < 0 || _grid.Rows[fila].IsNewRow;
        bool enCeldaCuenta = !esFilaNueva && _grid.CurrentCell != null &&
                             _grid.Columns[_grid.CurrentCell.ColumnIndex].Name == "Cuenta";
        bool filaVacia = !esFilaNueva &&
                         string.IsNullOrWhiteSpace(_dtLineas.Rows[fila]["Cuenta"]?.ToString());
        // Se reemplaza la cuenta si la fila está vacía o si el cursor está en su columna Cuenta;
        // en cualquier otro caso se agrega una línea nueva.
        bool usarFilaActual = !esFilaNueva && (filaVacia || enCeldaCuenta);

        if (!usarFilaActual)
        {
            fila = IndiceBajoActual();
            NuevaFila(indice: fila);
        }

        var r = _dtLineas.Rows[fila];
        r["Cuenta"] = cuenta.Codigo;
        r["Nombre"] = cuenta.Nombre;
        if (string.IsNullOrWhiteSpace(r["Cargo"]?.ToString())) r["Cargo"] = "0.00";
        if (string.IsNullOrWhiteSpace(r["Abono"]?.ToString())) r["Abono"] = "0.00";
        Renumerar();

        _txtBuscarCuenta.Clear();
        OcultarListaCuentas();
        SeleccionarFila(fila, "Cargo");
        ActualizarTotales();
    }

    private static decimal ImporteDe(object? valor) =>
        decimal.TryParse((valor?.ToString() ?? "").Replace(",", "").Trim(),
            System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out var v)
            ? v : 0m;

    /// <summary>Supr o Retroceso sobre una línea piden confirmación y la eliminan.</summary>
    private void GridKeyDown(object? sender, KeyEventArgs e)
    {
        if (_grid.IsCurrentCellInEditMode) return;
        if (e.KeyCode != Keys.Delete && e.KeyCode != Keys.Back) return;
        if (_grid.CurrentRow == null || _grid.CurrentRow.IsNewRow) return;

        e.Handled = true;
        e.SuppressKeyPress = true;
        EliminarLinea(_grid.CurrentRow.Index);
    }

    private void EliminarLinea(int fila)
    {
        if (fila < 0 || fila >= _dtLineas.Rows.Count) return;

        var r = _dtLineas.Rows[fila];
        string cta = (r["Cuenta"]?.ToString() ?? "").Trim();
        string nom = (r["Nombre"]?.ToString() ?? "").Trim();
        string detalle = cta.Length == 0
            ? $"la línea {fila + 1}"
            : $"la línea {fila + 1} ({cta}{(nom.Length > 0 ? " · " + nom : "")})";

        var resp = MessageBox.Show(this, $"¿Eliminar {detalle}?", "Eliminar movimiento",
            MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
        if (resp != DialogResult.Yes) return;

        _grid.EndEdit();
        _dtLineas.Rows.RemoveAt(fila);
        Renumerar();
        ActualizarTotales();

        int destino = Math.Min(fila, _dtLineas.Rows.Count - 1);
        if (destino >= 0) SeleccionarFila(destino, "Cuenta");
    }

    private void GridCellDoubleClick(object? sender, DataGridViewCellEventArgs e)
    {
        if (e.RowIndex < 0 || e.RowIndex >= _dtLineas.Rows.Count) return;
        if (_grid.Rows[e.RowIndex].IsNewRow) return;
        MostrarMenuMovimiento(e.RowIndex, Cursor.Position);
    }

    private void GridCellMouseClick(object? sender, DataGridViewCellMouseEventArgs e)
    {
        if (e.Button != MouseButtons.Right || e.RowIndex < 0) return;
        if (e.RowIndex >= _dtLineas.Rows.Count || _grid.Rows[e.RowIndex].IsNewRow) return;
        MostrarMenuMovimiento(e.RowIndex, Cursor.Position);
    }

    /// <summary>Menú de opciones del movimiento (doble clic o clic derecho).</summary>
    private void MostrarMenuMovimiento(int fila, Point posicionPantalla)
    {
        if (fila < 0 || fila >= _dtLineas.Rows.Count) return;
        _grid.EndEdit();
        _grid.CurrentCell = _grid.Rows[fila].Cells["Cuenta"];

        var menu = new ContextMenuStrip { ShowImageMargin = false, Font = Tema.F(9.5F) };
        var editar = new ToolStripMenuItem("Editar movimiento…");
        editar.Click += (_, _) => EditarMovimiento(fila);
        var insertar = new ToolStripMenuItem("Insertar línea abajo");
        insertar.Click += (_, _) => InsertarLineaEn(fila + 1);
        var duplicar = new ToolStripMenuItem("Duplicar línea");
        duplicar.Click += (_, _) => DuplicarLinea(fila);
        var eliminar = new ToolStripMenuItem("Eliminar línea");
        eliminar.Click += (_, _) => EliminarLinea(fila);

        menu.Items.Add(editar);
        menu.Items.Add(new ToolStripSeparator());
        menu.Items.Add(insertar);
        menu.Items.Add(duplicar);
        menu.Items.Add(new ToolStripSeparator());
        menu.Items.Add(eliminar);

        menu.Closed += (_, _) =>
        {
            try { _grid.BeginInvoke(new Action(menu.Dispose)); } catch { }
        };
        menu.Show(_grid, _grid.PointToClient(posicionPantalla));
    }

    /// <summary>Abre la ventana de captura del movimiento, al estilo CONTPAQi.</summary>
    private void EditarMovimiento(int fila)
    {
        if (fila < 0 || fila >= _dtLineas.Rows.Count) return;

        decimal otrosCargos = 0, otrosAbonos = 0;
        for (int i = 0; i < _dtLineas.Rows.Count; i++)
        {
            if (i == fila) continue;
            otrosCargos += ImporteDe(_dtLineas.Rows[i]["Cargo"]);
            otrosAbonos += ImporteDe(_dtLineas.Rows[i]["Abono"]);
        }

        var r = _dtLineas.Rows[fila];
        using var dlg = new MovimientoForm(
            fila + 1,
            r["Cuenta"]?.ToString() ?? "",
            r["Nombre"]?.ToString() ?? "",
            ImporteDe(r["Cargo"]),
            ImporteDe(r["Abono"]),
            r["Referencia"]?.ToString() ?? "",
            r["Concepto"]?.ToString() ?? "",
            otrosCargos,
            otrosAbonos);

        var dueno = FindForm();
        var resultado = dueno != null ? dlg.ShowDialog(dueno) : dlg.ShowDialog();
        if (resultado != DialogResult.OK) return;

        r["Cuenta"] = dlg.Cuenta;
        r["Nombre"] = dlg.Nombre;
        r["Cargo"] = dlg.Cargo.ToString("F2");
        r["Abono"] = dlg.Abono.ToString("F2");
        r["Referencia"] = dlg.Referencia;
        r["Concepto"] = dlg.Concepto;
        Renumerar();
        ActualizarTotales();
    }

    private List<AsientoLinea> LeerLineas()
    {
        _grid.EndEdit();
        var l = new List<AsientoLinea>();
        int o = 0;
        foreach (DataRow r in _dtLineas.Rows)
        {
            if (r.RowState == DataRowState.Deleted) continue;
            string cta = CuentasDisponibles.SoloCodigo(r["Cuenta"]?.ToString());
            if (cta.Length == 0) continue;
            decimal.TryParse((r["Cargo"]?.ToString() ?? "0").Replace(",", ""), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out var car);
            decimal.TryParse((r["Abono"]?.ToString() ?? "0").Replace(",", ""), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out var abo);
            l.Add(new AsientoLinea
            {
                Orden = o++, Cuenta = cta,
                Concepto = r["Concepto"]?.ToString() ?? "",
                Referencia = (r["Referencia"]?.ToString() ?? "").Trim(),
                Cargo = car, Abono = abo
            });
        }
        return l;
    }

    private void ActualizarTotales()
    {
        var lins = LeerLineas();
        decimal c = lins.Sum(x => x.Cargo), a = lins.Sum(x => x.Abono);
        bool cuadra = c == a && c > 0;
        _lblTotales.Text = $"C {c:N2}  |  A {a:N2}  |  {(cuadra ? "CUADRA" : "NO CUADRA")}";
        _lblTotales.ForeColor = Tema.Tinta;
        _lblTotales.BackColor = cuadra ? Tema.Papel : Tema.Superficie;
        _lblTotalCargo.Text = c.ToString("N2");
        _lblTotalAbono.Text = a.ToString("N2");
        _lblTotalCargo.ForeColor = cuadra ? Tema.Tinta : Tema.Grafito;
        _lblTotalAbono.ForeColor = cuadra ? Tema.Tinta : Tema.Grafito;
        _lblDiferencia.Text = (c - a).ToString("N2");
        _lblDiferencia.ForeColor = c == a ? Tema.Tinta : Tema.Grafito;
    }

    private void CargarPlantilla()
    {
        var p = PlantillaSeleccionada;
        if (p == null) return;

        if (p.EsPlantillaXml)
        {
            MessageBox.Show(this,
                "Esta es una plantilla de provisión (XML). Usa «Cargar facturas (Visor de XML)…» para " +
                "generar desde facturas o «Sin factura: capturar montos…» para capturar los importes.",
                "Contabilizador", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        _dtLineas.Rows.Clear();
        foreach (var lin in p.Lineas)
            NuevaFila(lin.Cuenta, lin.Concepto, lin.Referencia,
                lin.TipoMov == 0 ? "0.00" : "", lin.TipoMov == 1 ? "0.00" : "");
        if (!string.IsNullOrWhiteSpace(p.Descripcion)) _txtConcepto.Text = p.Descripcion;
        Renumerar();
        ActualizarTotales();
    }

    private void GuardarPlantilla()
    {
        var lins = LeerLineas();
        if (lins.Count == 0)
        {
            MessageBox.Show(this, "Captura al menos una línea con cuenta para guardarla como plantilla.",
                "Contabilizador", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        var p = new PlantillaAsiento
        {
            Nombre = string.IsNullOrWhiteSpace(_txtConcepto.Text) ? "Plantilla" : _txtConcepto.Text.Trim(),
            Descripcion = _txtConcepto.Text.Trim(),
            Tipo = "MANUAL",
            TipoPol = _cmbTipo.SelectedIndex + 1,
            CuentaCuadre = CuentasDisponibles.SoloCodigo(_txtCuadre.Text)
        };
        int o = 0;
        foreach (var l in lins)
            p.Lineas.Add(new PlantillaLinea { Orden = o++, Cuenta = l.Cuenta, Concepto = l.Concepto, Referencia = l.Referencia, TipoMov = l.Cargo > 0 ? 0 : 1 });

        using var dlg = new PlantillaForm(p);
        var dueno = FindForm();
        if ((dueno != null ? dlg.ShowDialog(dueno) : dlg.ShowDialog()) != DialogResult.OK) return;
        DbService.GuardarPlantilla(dlg.Plantilla);
        Recargar();
        int idx = _plantillas.FindIndex(x => x.Id == dlg.Plantilla.Id);
        if (idx >= 0) _cmbPlantillas.SelectedIndex = idx;
    }

    private void GuardarAsiento()
    {
        var lins = LeerLineas();
        if (lins.Count == 0) { MessageBox.Show(this, "Agrega al menos una línea con cuenta.", "Contabilizador", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
        var a = new AsientoManual
        {
            Id = _editandoId,
            Fecha = _dtpFecha.Value.ToString("dd/MM/yyyy"),
            Folio = _txtFolio.Text.Trim(),
            TipoPol = _cmbTipo.SelectedIndex + 1,
            Concepto = _txtConcepto.Text.Trim(),
            Periodo = PeriodoUtil.De(_dtpFecha.Value.ToString("dd/MM/yyyy")),
            Lineas = lins
        };
        if (!a.EstaCuadrado)
        {
            var r = MessageBox.Show(this, $"El asiento no cuadra (C {a.TotalCargos:N2} vs A {a.TotalAbonos:N2}). ¿Guardar de todos modos?", "Contabilizador", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            if (r != DialogResult.Yes) return;
        }
        _editandoId = DbService.GuardarAsiento(a);

        // Recuerda la cuenta de cuadre configurada.
        string cuadre = CuentasDisponibles.SoloCodigo(_txtCuadre.Text);
        if (cuadre.Length > 0) { try { DbService.GuardarConfig("cuenta_cuadre", cuadre); } catch { } }
        _cuadreActual = cuadre;

        Recargar();
    }

    private void CargarAsiento()
    {
        if (_lstAsientos.SelectedItem is not AsientoLista item) return;
        CargarAsientoEnGrid(item.Asiento);
        AlternarAsientos(false);
    }

    /// <summary>
    /// Muestra u oculta el panel de asientos guardados. Oculto, la tabla de movimientos
    /// ocupa todo el ancho; el botón «Asientos» de la barra superior lo despliega.
    /// </summary>
    private void AlternarAsientos(bool? mostrar = null)
    {
        if (_pnlAsientos == null || _tlCuerpo == null || _btnAsientos == null) return;

        bool visible = mostrar ?? !_pnlAsientos.Visible;
        _pnlAsientos.Visible = visible;
        _tlCuerpo.ColumnStyles[1].Width = visible ? 286F : 0F;
        _tlCuerpo.PerformLayout();
        _btnAsientos.Resaltado = visible;
        _btnAsientos.Invalidate();

        if (visible)
        {
            AplicarFiltroPeriodo();
            _lstAsientos.Focus();
        }
    }

    private void Exportar()
    {
        // Se exporta lo que está a la vista: el periodo elegido (o todos si no hay filtro).
        var lista = AsientosFiltrados;
        if (lista.Count == 0)
        {
            MessageBox.Show(this, "No hay asientos guardados para exportar.", "Contabilizador", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        string etiquetaPeriodo = _periodoSel.Length == 0 ? "todos los periodos" : PeriodoUtil.Etiqueta(_periodoSel);
        string rutaInicial = SesionCliente.CarpetaSalidaSugerida;
        using var dlg = new SaveFileDialog
        {
            Title = $"Guardar asientos para CONTPAQi ({etiquetaPeriodo})",
            Filter = "TXT CONTPAQi (*.txt)|*.txt",
            FileName = _periodoSel.Length == 0 ? "asientos_importar.txt" : $"asientos_{_periodoSel}.txt",
            InitialDirectory = Directory.Exists(rutaInicial) ? rutaInicial : SesionCliente.CarpetaDatos,
            OverwritePrompt = true,
            RestoreDirectory = true
        };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;

        // Antes de escribir el TXT se piden referencia y observaciones.
        using var refDlg = new ReferenciaObservacionesForm(lista);
        var respuesta = refDlg.ShowDialog(this);
        if (respuesta != DialogResult.OK) return;
        if (refDlg.AplicarCambios)
        {
            foreach (var a in lista) DbService.GuardarAsiento(a);
            Recargar();
        }

        var (n, errores) = AppService.GenerarTxtContabilizador(lista, dlg.FileName);
        string msg = $"Se exportaron {n} asiento(s) ({etiquetaPeriodo}) a:\n{dlg.FileName}";
        if (errores.Count > 0) msg += "\n\nOmitidos:\n- " + string.Join("\n- ", errores);
        MessageBox.Show(this, msg, "Contabilizador", MessageBoxButtons.OK, errores.Count > 0 ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
    }

    // ================== ACCIONES DE LA BARRA DE HERRAMIENTAS ==================

    private static BotonHerramienta CrearHerramienta(string texto, string icono, bool resaltado = false) =>
        new BotonHerramienta(texto, icono, resaltado) { Size = new Size(66, 54) };

    private static Button CrearBotonPequeno(string texto, int ancho, int alto = 25)
    {
        var b = new Button
        {
            Text = texto,
            Width = ancho,
            Height = alto,
            FlatStyle = FlatStyle.Flat,
            BackColor = Tema.Papel,
            ForeColor = Tema.Tinta,
            Cursor = Cursors.Hand,
            Margin = new Padding(0, 2, 4, 0),
            Tag = "keep"
        };
        Tema.EstilizarBoton(b, primario: false);
        b.Font = Tema.F(8F);
        b.Padding = new Padding(2, 0, 2, 0);
        return b;
    }

    private static Label CrearEtiquetaCampo(string texto) => new()
    {
        Text = texto,
        Dock = DockStyle.Fill,
        Font = Tema.FB(7.5F),
        ForeColor = Tema.Apagado,
        TextAlign = ContentAlignment.BottomLeft,
        Margin = new Padding(0)
    };

    private void BorrarLineaActual()
    {
        if (_grid.CurrentRow == null || _grid.CurrentRow.IsNewRow)
        {
            MessageBox.Show(this, "Selecciona la línea que deseas eliminar.",
                "Contabilizador", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        EliminarLinea(_grid.CurrentRow.Index);
    }

    private void CopiarLineaActual()
    {
        if (_grid.CurrentRow == null || _grid.CurrentRow.IsNewRow)
        {
            MessageBox.Show(this, "Selecciona la línea que deseas duplicar.",
                "Contabilizador", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        DuplicarLinea(_grid.CurrentRow.Index);
    }

    private void MostrarMenuPlantillas(Control ancla)
    {
        var menu = new ContextMenuStrip { ShowImageMargin = false, Font = Tema.F(9F) };
        var mNueva = new ToolStripMenuItem("Nueva plantilla…");
        mNueva.Click += (_, _) => NuevaPlantilla();
        var mEditar = new ToolStripMenuItem("Editar plantilla seleccionada…");
        mEditar.Click += (_, _) => EditarPlantilla();
        var mCargar = new ToolStripMenuItem("Cargar plantilla en la tabla");
        mCargar.Click += (_, _) => CargarPlantilla();
        var mSinFactura = new ToolStripMenuItem("Sin factura: capturar montos…");
        mSinFactura.Click += (_, _) => GenerarSinFactura();

        menu.Items.Add(mNueva);
        menu.Items.Add(mEditar);
        menu.Items.Add(new ToolStripSeparator());
        menu.Items.Add(mCargar);
        menu.Items.Add(mSinFactura);
        menu.Closed += (_, _) => { try { BeginInvoke(new Action(menu.Dispose)); } catch { } };
        menu.Show(ancla, new Point(0, ancla.Height + 2));
    }

    private void IrAMetadatosAdd() => (FindForm() as MainForm)?.IrAPestana(7);

    private void ImprimirAsiento()
    {
        var lineas = LeerLineas();
        if (lineas.Count == 0)
        {
            MessageBox.Show(this, "Captura al menos un movimiento para imprimir el asiento.",
                "Contabilizador", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        string empresa = SesionCliente.Actual?.Nombre ?? "Sin cliente";
        string rfc = SesionCliente.Actual?.Rfc ?? "";
        string fecha = _dtpFecha.Value.ToString("dd/MM/yyyy");
        string tipo = _cmbTipo.Text;
        string folio = _txtFolio.Text.Trim();
        string concepto = _txtConcepto.Text.Trim();
        decimal cargos = lineas.Sum(l => l.Cargo);
        decimal abonos = lineas.Sum(l => l.Abono);

        int indice = 0;
        using var doc = new PrintDocument { DocumentName = $"Asiento {folio}" };
        doc.DefaultPageSettings.Margins = new Margins(55, 55, 55, 55);
        doc.PrintPage += (_, e) =>
        {
            var g = e.Graphics!;
            float x = e.MarginBounds.Left;
            float y = e.MarginBounds.Top;
            float ancho = e.MarginBounds.Width;

            using var fTitulo = new Font("Segoe UI", 14F, FontStyle.Bold);
            using var fBold = new Font("Segoe UI", 9F, FontStyle.Bold);
            using var fNormal = new Font("Segoe UI", 8.5F);
            using var negro = new SolidBrush(Color.Black);
            using var gris = new SolidBrush(Color.Gray);
            using var pen = new Pen(Color.Black, 0.8F);
            using var der = new StringFormat { Alignment = StringAlignment.Far };

            if (indice == 0)
            {
                g.DrawString("XmlToContpaqi · Asiento contable", fTitulo, negro, x, y);
                y += 28;
                g.DrawString($"{empresa}    RFC: {rfc}", fNormal, gris, x, y);
                y += 16;
                g.DrawString($"Fecha: {fecha}    Tipo: {tipo}    Número: {folio}", fNormal, gris, x, y);
                y += 16;
                g.DrawString($"Concepto: {concepto}", fBold, negro, new RectangleF(x, y, ancho, 30));
                y += 34;
                g.DrawLine(pen, x, y, x + ancho, y);
                y += 8;

                g.DrawString("No.", fBold, negro, x, y);
                g.DrawString("Cuenta", fBold, negro, x + 28, y);
                g.DrawString("Nombre", fBold, negro, x + 118, y);
                g.DrawString("Cargo", fBold, negro, new RectangleF(x + 300, y, 70, 16), der);
                g.DrawString("Abono", fBold, negro, new RectangleF(x + 374, y, 70, 16), der);
                g.DrawString("Referencia", fBold, negro, x + 452, y);
                g.DrawString("Concepto", fBold, negro, x + 540, y);
                y += 16;
                g.DrawLine(pen, x, y, x + ancho, y);
                y += 8;
            }

            while (indice < lineas.Count)
            {
                if (y > e.MarginBounds.Bottom - 70)
                {
                    e.HasMorePages = true;
                    return;
                }

                var l = lineas[indice];
                string nombre = NombreCuenta(l.Cuenta);
                g.DrawString((indice + 1).ToString(), fNormal, negro, x, y);
                g.DrawString(l.Cuenta, fNormal, negro, x + 28, y);
                g.DrawString(nombre, fNormal, negro, new RectangleF(x + 118, y, 178, 16));
                g.DrawString(l.Cargo == 0 ? "" : l.Cargo.ToString("N2"), fNormal, negro,
                    new RectangleF(x + 300, y, 70, 16), der);
                g.DrawString(l.Abono == 0 ? "" : l.Abono.ToString("N2"), fNormal, negro,
                    new RectangleF(x + 374, y, 70, 16), der);
                g.DrawString(l.Referencia, fNormal, negro, new RectangleF(x + 452, y, 84, 16));
                g.DrawString(l.Concepto, fNormal, negro,
                    new RectangleF(x + 540, y, Math.Max(80, ancho - 540), 16));
                y += 15;
                indice++;
            }

            y += 6;
            g.DrawLine(pen, x, y, x + ancho, y);
            y += 8;
            g.DrawString("SUMAS IGUALES", fBold, negro, new RectangleF(x + 180, y, 115, 16), der);
            g.DrawString("$ " + cargos.ToString("N2"), fBold, negro, new RectangleF(x + 300, y, 70, 16), der);
            g.DrawString("$ " + abonos.ToString("N2"), fBold, negro, new RectangleF(x + 374, y, 70, 16), der);
            y += 18;
            g.DrawString("DIFERENCIA", fNormal, gris, new RectangleF(x + 180, y, 115, 16), der);
            g.DrawString("$ " + (cargos - abonos).ToString("N2"), fBold, negro,
                new RectangleF(x + 300, y, 70, 16), der);
            e.HasMorePages = false;
        };

        using var preview = new PrintPreviewDialog
        {
            Document = doc,
            Width = 1000,
            Height = 720,
            StartPosition = FormStartPosition.CenterParent,
            Text = $"Vista previa · Asiento {folio}"
        };
        try
        {
            preview.ShowDialog(this);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this,
                "No se pudo abrir la vista previa de impresión.\n\n" + ex.Message,
                "Imprimir asiento", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }
}

/// <summary>FASE 3: Catálogo jerárquico Mayor  Subcuentas, por cliente.</summary>
public sealed class PaginaCatalogo : TabPage
{
    private TreeView _tree = null!;
    private DataGridView _grid = null!;
    private DataTable _dt = null!;
    private TextBox _txtBuscar = null!;
    private List<CuentaCatalogo> _todas = new();
    private Dictionary<string, List<CuentaCatalogo>> _hijos = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _expandidos = new(StringComparer.OrdinalIgnoreCase);
    private bool _arbolInicializado;

    public PaginaCatalogo()
    {
        Text = "Catálogo";
        BackColor = Tema.Superficie;
        Padding = new Padding(24);

        var pnlBar = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 46, FlowDirection = FlowDirection.LeftToRight };
        _txtBuscar = new TextBox { Width = 260, PlaceholderText = "Buscar cuenta...", Margin = new Padding(0, 4, 8, 0) };
        _txtBuscar.TextChanged += (_, _) => Refrescar();
        var btnAddMayor = new Button { Text = "Cuenta mayor", Width = 140, Height = 32, BackColor = Tema.Papel, ForeColor = Tema.Tinta, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand, Margin = new Padding(0, 4, 6, 0) };
        Tema.EstilizarBoton(btnAddMayor, primario: false);
        btnAddMayor.Click += (_, _) => AgregarMayor();
        var btnImportar = new Button { Text = "Importar CONTPAQi", Width = 176, Height = 32, BackColor = Tema.Papel, ForeColor = Tema.Tinta, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand, Margin = new Padding(0, 4, 6, 0) };
        Tema.EstilizarBoton(btnImportar, primario: false);
        btnImportar.Click += (_, _) => ImportarContpaqi();
        var btnAddSub = new Button { Text = "Subcuenta", Width = 130, Height = 32, BackColor = Tema.Papel, ForeColor = Tema.Tinta, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand, Margin = new Padding(0, 4, 6, 0) };
        Tema.EstilizarBoton(btnAddSub, primario: false);
        btnAddSub.Click += (_, _) => AgregarSub();
        var btnDel = new Button { Text = "Eliminar", Width = 110, Height = 32, BackColor = Tema.Papel, ForeColor = Tema.Tinta, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand, Margin = new Padding(0, 4, 6, 0) };
        Tema.EstilizarBoton(btnDel, primario: false);
        btnDel.Click += (_, _) => Eliminar();
        var btnSave = new Button { Text = "Guardar cambios", Width = 150, Height = 32, BackColor = Tema.Papel, ForeColor = Tema.Tinta, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand, Margin = new Padding(0, 4, 0, 0) };
        Tema.EstilizarBoton(btnSave, primario: true);
        btnSave.Click += (_, _) => Guardar();
        pnlBar.Controls.Add(_txtBuscar); pnlBar.Controls.Add(btnAddMayor);
        pnlBar.Controls.Add(btnImportar);
        pnlBar.Controls.Add(btnAddSub); pnlBar.Controls.Add(btnDel); pnlBar.Controls.Add(btnSave);

        var body = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            BackColor = Tema.Superficie,
            Padding = new Padding(0, 6, 0, 0)
        };
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 320F));
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

        var cardLista = new Panel { Dock = DockStyle.Fill, BackColor = Tema.Papel, Margin = new Padding(0, 0, 16, 0) };
        Tema.EstilizarTarjeta(cardLista);

        _tree = new TreeView
        {
            Dock = DockStyle.Fill,
            Padding = new Padding(0),
            BorderStyle = BorderStyle.None,
            BackColor = Tema.Papel,
            ForeColor = Tema.Texto,
            Font = Tema.F(9.5F),
            FullRowSelect = true,
            HideSelection = false,
            ShowLines = true,
            ShowRootLines = true,
            ShowPlusMinus = true,
            ShowNodeToolTips = true,
            ItemHeight = 26,
            DrawMode = TreeViewDrawMode.OwnerDrawText
        };
        _tree.AfterSelect += (_, _) => { if (!_actualizando) Refrescar(); };
        _tree.AfterExpand += (_, e) =>
        {
            if (e.Node?.Tag is CuentaCatalogo c) _expandidos.Add(c.Codigo);
        };
        _tree.AfterCollapse += (_, e) =>
        {
            if (e.Node?.Tag is CuentaCatalogo c) _expandidos.Remove(c.Codigo);
        };
        _tree.DrawNode += DibujarNodoCuenta;

        var cardGrid = new Panel { Dock = DockStyle.Fill, BackColor = Tema.Papel, Margin = new Padding(0) };
        Tema.EstilizarTarjeta(cardGrid);

        _dt = new DataTable();
        _dt.Columns.Add("Codigo"); _dt.Columns.Add("Nombre"); _dt.Columns.Add("Naturaleza");
        _grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            AutoGenerateColumns = false,
            BackgroundColor = Tema.Papel,
            RowHeadersVisible = false,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            MultiSelect = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect
        };
        _grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Codigo", HeaderText = "Código", Name = "Codigo", Width = 130, ReadOnly = true });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Nombre", HeaderText = "Nombre", Name = "Nombre", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Naturaleza", HeaderText = "Naturaleza", Name = "Naturaleza", Width = 110 });
        _grid.DataSource = _dt;

        cardLista.Controls.Add(_tree);
        cardGrid.Controls.Add(_grid);
        body.Controls.Add(cardLista, 0, 0);
        body.Controls.Add(cardGrid, 1, 0);

        Controls.Add(body);
        Controls.Add(pnlBar);
        Tema.Aplicar(this);
        Recargar();
    }

    private bool _actualizando = false;

    private void Recargar()
    {
        _actualizando = true;
        try
        {
            _todas = DbService.ObtenerCatalogo();
            if (_todas.Count == 0) SembrarBase();
            _todas = DbService.ObtenerCatalogo();

            string? sel = (_tree.SelectedNode?.Tag as CuentaCatalogo)?.Codigo;
            GuardarExpansion(_tree.Nodes);

            _hijos = _todas
                .Where(c => !string.IsNullOrWhiteSpace(c.Padre))
                .GroupBy(c => c.Padre, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(
                    g => g.Key,
                    g => g.OrderBy(c => c.Codigo, StringComparer.OrdinalIgnoreCase).ToList(),
                    StringComparer.OrdinalIgnoreCase);

            var codigos = _todas.Select(c => c.Codigo).ToHashSet(StringComparer.OrdinalIgnoreCase);
            var raices = _todas
                .Where(c => string.IsNullOrWhiteSpace(c.Padre) || !codigos.Contains(c.Padre))
                .OrderBy(c => c.Codigo, StringComparer.OrdinalIgnoreCase)
                .ToList();

            bool primeraVez = !_arbolInicializado;
            _tree.BeginUpdate();
            try
            {
                _tree.Nodes.Clear();
                var visitados = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (var raiz in raices)
                {
                    var nodo = CrearNodoCuenta(raiz, visitados);
                    _tree.Nodes.Add(nodo);
                    if (primeraVez || _expandidos.Contains(raiz.Codigo))
                        nodo.Expand();
                }
            }
            finally
            {
                _tree.EndUpdate();
                _arbolInicializado = true;
            }

            // Restaura también la expansión de las subcuentas internas.
            if (!primeraVez && _expandidos.Count > 0)
            {
                _tree.BeginUpdate();
                try { RestaurarExpansion(_tree.Nodes); }
                finally { _tree.EndUpdate(); }
            }

            RestaurarSeleccion(sel);
        }
        finally { _actualizando = false; }
        CuentasDisponibles.Recargar();
        Refrescar();
    }

    /// <summary>Crea el nodo de una cuenta y cuelga recursivamente sus subcuentas.</summary>
    private TreeNode CrearNodoCuenta(CuentaCatalogo cuenta, HashSet<string> visitados)
    {
        var nodo = new TreeNode($"{cuenta.Codigo} · {cuenta.Nombre}")
        {
            Tag = cuenta,
            ToolTipText = $"{cuenta.Codigo} · {cuenta.Nombre}  ({cuenta.Naturaleza})"
        };

        if (!visitados.Add(cuenta.Codigo)) return nodo;

        if (_hijos.TryGetValue(cuenta.Codigo, out var hijos))
            foreach (var hijo in hijos)
                if (!visitados.Contains(hijo.Codigo))
                    nodo.Nodes.Add(CrearNodoCuenta(hijo, visitados));

        return nodo;
    }

    private void GuardarExpansion(TreeNodeCollection nodos)
    {
        foreach (TreeNode nodo in nodos)
        {
            if (nodo.Tag is CuentaCatalogo c)
            {
                if (nodo.IsExpanded) _expandidos.Add(c.Codigo);
                else _expandidos.Remove(c.Codigo);
            }
            GuardarExpansion(nodo.Nodes);
        }
    }

    /// <summary>Vuelve a expandir los nodos que estaban abiertos (cualquier nivel).</summary>
    private void RestaurarExpansion(TreeNodeCollection nodos)
    {
        foreach (TreeNode nodo in nodos)
        {
            if (nodo.Tag is CuentaCatalogo c && _expandidos.Contains(c.Codigo))
                nodo.Expand();
            RestaurarExpansion(nodo.Nodes);
        }
    }

    private void RestaurarSeleccion(string? codigo)
    {
        TreeNode? encontrado = codigo == null ? null : BuscarNodo(_tree.Nodes, codigo);
        encontrado ??= _tree.Nodes.Count > 0 ? _tree.Nodes[0] : null;
        if (encontrado == null) return;

        _tree.SelectedNode = encontrado;
        encontrado.EnsureVisible();
    }

    private static TreeNode? BuscarNodo(TreeNodeCollection nodos, string codigo)
    {
        foreach (TreeNode nodo in nodos)
        {
            if (nodo.Tag is CuentaCatalogo c &&
                c.Codigo.Equals(codigo, StringComparison.OrdinalIgnoreCase))
                return nodo;

            var encontrado = BuscarNodo(nodo.Nodes, codigo);
            if (encontrado != null) return encontrado;
        }
        return null;
    }

    private void DibujarNodoCuenta(object? sender, DrawTreeNodeEventArgs e)
    {
        if (e.Node == null || e.Graphics == null) return;

        bool seleccionado = (e.State & TreeNodeStates.Selected) != 0;

        // e.Bounds en modo OwnerDrawText llega del ancho calculado de la
        // etiqueta, no de la fila: con nombres largos el texto se cortaba a
        // media tarjeta. Se pinta la fila completa y se dibuja sobre el ancho
        // real del árbol.
        int anchoFila = Math.Max(0, _tree.ClientSize.Width);
        var fila = new Rectangle(0, e.Bounds.Y, anchoFila, e.Bounds.Height);

        using (var fondo = new SolidBrush(seleccionado ? Tema.Superficie : Tema.Papel))
            e.Graphics.FillRectangle(fondo, fila);

        if (seleccionado)
        {
            using var marca = new SolidBrush(Tema.BordeFuerte);
            e.Graphics.FillRectangle(marca, 0, e.Bounds.Top, 3, e.Bounds.Height);
        }

        int x = e.Bounds.X + 4;
        var area = new Rectangle(x, e.Bounds.Y,
            Math.Max(0, anchoFila - x - 8), e.Bounds.Height);
        TextRenderer.DrawText(e.Graphics, e.Node.Text, _tree.Font, area,
            seleccionado ? Tema.Tinta : Tema.Texto,
            TextFormatFlags.Left | TextFormatFlags.VerticalCenter |
            TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
    }

    /// <summary>Todas las subcuentas de la rama, incluida la cuenta seleccionada.</summary>
    private List<CuentaCatalogo> RamaSeleccionada(CuentaCatalogo raiz)
    {
        var lista = new List<CuentaCatalogo>();
        var pendientes = new Stack<CuentaCatalogo>();
        var vistos = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        pendientes.Push(raiz);

        while (pendientes.Count > 0)
        {
            var cuenta = pendientes.Pop();
            if (!vistos.Add(cuenta.Codigo)) continue;
            lista.Add(cuenta);

            if (_hijos.TryGetValue(cuenta.Codigo, out var hijos))
                foreach (var hijo in hijos) pendientes.Push(hijo);
        }

        return lista;
    }

    private void ImportarContpaqi()
    {
        using var dlg = new ImportarCatalogoForm();
        if (dlg.ShowDialog(this) == DialogResult.OK)
        {
            _expandidos.Clear();
            _arbolInicializado = false;
            Recargar();
        }
    }

    private void SembrarBase()
    {
        foreach (var (co, no) in new[] { ("1000", "ACTIVO"), ("2000", "PASIVO"), ("3000", "CAPITAL"), ("4000", "INGRESOS"), ("5000", "EGRESOS") })
            DbService.GuardarCuentaCatalogo(new CuentaCatalogo { Codigo = co, Nombre = no, Padre = "", Nivel = 1 });
    }

    private void Refrescar()
    {
        string q = (_txtBuscar.Text ?? "").Trim().ToUpperInvariant();
        _dt.Rows.Clear();

        IEnumerable<CuentaCatalogo> filas;
        if (q.Length > 0)
        {
            filas = _todas.Where(c =>
                c.Codigo.ToUpperInvariant().Contains(q) ||
                c.Nombre.ToUpperInvariant().Contains(q));
        }
        else if (_tree.SelectedNode?.Tag is CuentaCatalogo seleccionada)
        {
            // Muestra la rama completa: subcuentas de las subcuentas.
            filas = RamaSeleccionada(seleccionada);
        }
        else
        {
            filas = _todas.Where(c => c.EsMayor);
        }

        foreach (var s in filas.OrderBy(c => c.Codigo, StringComparer.OrdinalIgnoreCase))
            _dt.Rows.Add(s.Codigo, s.Nombre, s.Naturaleza);
    }

    private void AgregarMayor()
    {
        string co = Microsoft.VisualBasic.Interaction.InputBox("Código de la cuenta mayor (ej. 1100):", "Nueva mayor", "");
        if (string.IsNullOrWhiteSpace(co)) return;
        string no = Microsoft.VisualBasic.Interaction.InputBox("Nombre de la cuenta mayor:", "Nueva mayor", "");
        if (string.IsNullOrWhiteSpace(no)) return;
        DbService.GuardarCuentaCatalogo(new CuentaCatalogo { Codigo = co.Trim(), Nombre = no.Trim(), Padre = "", Nivel = 1 });
        Recargar();
    }

    private void AgregarSub()
    {
        if (_tree.SelectedNode?.Tag is not CuentaCatalogo padre)
        {
            MessageBox.Show(this, "Selecciona en el árbol la cuenta a la que pertenecerá la nueva subcuenta.",
                "Catálogo", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        string sugerido = padre.Codigo.Length >= 11 ? padre.Codigo + "1" : $"{padre.Codigo}-";
        string co = Microsoft.VisualBasic.Interaction.InputBox(
            $"Código de la subcuenta de {padre.Codigo} (ej. {sugerido}):", "Nueva subcuenta", sugerido);
        if (string.IsNullOrWhiteSpace(co)) return;

        string no = Microsoft.VisualBasic.Interaction.InputBox("Nombre de la subcuenta:", "Nueva subcuenta", "");
        if (string.IsNullOrWhiteSpace(no)) return;

        DbService.GuardarCuentaCatalogo(new CuentaCatalogo
        {
            Codigo = co.Trim(),
            Nombre = no.Trim(),
            Padre = padre.Codigo,
            Nivel = padre.Nivel + 1,
            Naturaleza = padre.Naturaleza
        });
        _todas = DbService.ObtenerCatalogo();
        Recargar();

        if (_tree.SelectedNode?.Tag is CuentaCatalogo nueva && nueva.Codigo == padre.Codigo)
        {
            _tree.SelectedNode.Expand();
            var hijo = BuscarNodo(_tree.SelectedNode.Nodes, co.Trim());
            if (hijo != null)
            {
                _tree.SelectedNode = hijo;
                hijo.EnsureVisible();
            }
        }
    }

    private void Eliminar()
    {
        string co = "";
        if (_grid.CurrentRow != null && !_grid.CurrentRow.IsNewRow)
            co = _grid.CurrentRow.Cells["Codigo"].Value?.ToString() ?? "";
        else if (_tree.SelectedNode?.Tag is CuentaCatalogo m)
            co = m.Codigo;
        if (co.Length == 0) return;
        if (MessageBox.Show(this, $"¿Eliminar {co} y todas sus subcuentas?", "Catálogo", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;
        DbService.EliminarCuentaCatalogo(co);
        Recargar();
    }

    private void Guardar()
    {
        _grid.EndEdit();

        var porCodigo = _todas.ToDictionary(c => c.Codigo, StringComparer.OrdinalIgnoreCase);
        int actualizadas = 0;

        foreach (DataRow r in _dt.Rows)
        {
            if (r.RowState == DataRowState.Deleted) continue;
            string co = (r["Codigo"]?.ToString() ?? "").Trim();
            if (co.Length == 0) continue;

            // Se conserva el padre y el nivel originales: la tabla puede mostrar
            // varias generaciones (cuenta → subcuenta → subcuenta).
            if (!porCodigo.TryGetValue(co, out var cuenta)) continue;

            cuenta.Nombre = (r["Nombre"]?.ToString() ?? "").Trim();
            string naturaleza = (r["Naturaleza"]?.ToString() ?? "").Trim();
            if (naturaleza.Length > 0) cuenta.Naturaleza = naturaleza;

            DbService.GuardarCuentaCatalogo(cuenta);
            actualizadas++;
        }

        _todas = DbService.ObtenerCatalogo();
        MessageBox.Show(this, $"Catálogo guardado ({actualizadas} cuenta(s)).", "Catálogo", MessageBoxButtons.OK, MessageBoxIcon.Information);
        Recargar();
    }
}
