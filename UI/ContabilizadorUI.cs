using System.Data;
using System.Drawing.Printing;

namespace XmlToContpaqi;

/// <summary>FASE 2: Contabilizador de asientos manuales + plantillas, exporta TXT CONTPAQi.</summary>
public sealed partial class PaginaContabilizador : TabPage
{
    private DataTable _dtLineas = null!;
    private DataGridView _grid = null!;
    private ComboBox _cmbPlantillas = null!;
    private DateTimePicker _dtpFecha = null!;
    private TextBox _txtFolio = null!, _txtConcepto = null!;
    private TextBox _txtBuscarCuenta = null!;
    private TextBox _txtReferenciaSeleccion = null!, _txtConceptoSeleccion = null!;
    private Label _lblAyudaBuscar = null!;
    private ListBox _lstCuentas = null!;
    private Panel _cardGrid = null!;
    private TableLayoutPanel _tlTotales = null!;
    private Label _lblTotales = null!, _lblTotalCargo = null!, _lblTotalAbono = null!, _lblDiferencia = null!;
    private ComboBox _cmbTipo = null!;
    private ComboBox _cmbModo = null!;
    private TextBox _txtCuadre = null!;
    private Label _lblCuadre = null!;
    private ListBox _lstAsientos = null!;
    private Button _btnEliminarAsiento = null!;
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
        var bGenerar = CrearHerramienta("Generar movimientos", "\uE710");
        bGenerar.Click += (_, _) => GenerarMovimientosPlantilla();
        var bFacturas = CrearHerramienta("Facturas XML", "\uE7C3");
        _btnAsientos = CrearHerramienta("Asientos", "\uE81C");
        var bExportar = CrearHerramienta("Exportar TXT", "\uE896");

        bGuardar.Click += (_, _) => GuardarAsiento();
        bBorrar.Click += (_, _) => BorrarLineaActual();
        bCopiar.Click += (_, _) => CopiarLineaActual();
        bImprimir.Click += (_, _) => ImprimirAsiento();
        bGuardarPlantilla.Click += (_, _) => GuardarPlantilla();
        bPlantillas.Click += (_, _) => MostrarMenuPlantillas(bPlantillas);
        bFacturas.Click += (_, _) => GenerarDesdeFacturas();
        _btnAsientos.Click += (_, _) => AlternarAsientos();
        bExportar.Click += (_, _) => Exportar();

        FlowLayoutPanel CrearGrupoHerramientas(params Control[] controles)
        {
            var grupo = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                AutoScroll = false,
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
        tlHerramientas.Controls.Add(CrearGrupoHerramientas(bGenerar, bGuardarPlantilla, bPlantillas), 2, 0);
        tlHerramientas.Controls.Add(new Panel { Dock = DockStyle.Fill, BackColor = Tema.Borde, Margin = new Padding(0, 12, 0, 12) }, 3, 0);
        tlHerramientas.Controls.Add(CrearGrupoHerramientas(bFacturas), 4, 0);
        tlHerramientas.Controls.Add(new Panel { Dock = DockStyle.Fill, BackColor = Tema.Borde, Margin = new Padding(0, 12, 0, 12) }, 5, 0);
        tlHerramientas.Controls.Add(CrearGrupoHerramientas(_btnAsientos, bExportar), 6, 0);
        pnlToolbar.Controls.Add(tlHerramientas);
        pnlToolbar.Resize += (_, _) =>
        {
            float escala = DeviceDpi / 96F;
            int alto = (int)((pnlToolbar.ClientSize.Width < 1060 * escala ? 124 : 66) * escala);
            if (pnlToolbar.Height != alto) pnlToolbar.Height = alto;
        };

        var tipHerramientas = new ToolTip();
        tipHerramientas.SetToolTip(bGenerar, "Repetir la plantilla con importes manuales o desde XML");
        tipHerramientas.SetToolTip(bGuardar, "Guardar el asiento contable");
        tipHerramientas.SetToolTip(bBorrar, "Eliminar el movimiento seleccionado");
        tipHerramientas.SetToolTip(bCopiar, "Duplicar el movimiento seleccionado");
        tipHerramientas.SetToolTip(bImprimir, "Vista previa e impresión del asiento");
        tipHerramientas.SetToolTip(bGuardarPlantilla, "Guardar las líneas actuales como plantilla");
        tipHerramientas.SetToolTip(bPlantillas, "Nueva, editar o cargar plantillas");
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
        CuentasDisponibles.Habilitar(_txtCuadre);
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
            RowHeadersVisible = false,
            MultiSelect = true,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect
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
            if (e.RowIndex >= 0 && e.ColumnIndex >= 0)
            {
                string columna = _grid.Columns[e.ColumnIndex].Name;
                if (columna == "Cuenta") RellenarNombre(e.RowIndex);
                else if (columna is "Cargo" or "Abono")
                {
                    var celda = _grid.Rows[e.RowIndex].Cells[e.ColumnIndex];
                    string texto = (celda.Value?.ToString() ?? "").Replace(",", "").Trim();
                    if (decimal.TryParse(texto, System.Globalization.NumberStyles.Any,
                            System.Globalization.CultureInfo.InvariantCulture, out var importe))
                        celda.Value = importe.ToString("N2");
                }
            }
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
        var pnlBuscar = new Panel { Dock = DockStyle.Top, Height = 74, BackColor = Tema.Papel, Padding = new Padding(10, 2, 10, 2) };
        Tema.LineaInferior(pnlBuscar);
        var tlBuscar = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 3,
            RowCount = 2,
            Margin = new Padding(0),
            BackColor = Tema.Papel
        };
        tlBuscar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 120F));
        tlBuscar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 40F));
        tlBuscar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 60F));
        tlBuscar.RowStyles.Add(new RowStyle(SizeType.Absolute, 32F));
        tlBuscar.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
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
        _lblAyudaBuscar = new Label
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
        tlBuscar.Controls.Add(_lblAyudaBuscar, 2, 0);

        var tlAplicarSeleccion = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 7,
            RowCount = 1,
            Margin = new Padding(0),
            BackColor = Tema.Papel
        };
        tlAplicarSeleccion.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 54F));
        tlAplicarSeleccion.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 22F));
        tlAplicarSeleccion.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 78F));
        tlAplicarSeleccion.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 16F));
        tlAplicarSeleccion.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 76F));
        tlAplicarSeleccion.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 78F));
        tlAplicarSeleccion.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 78F));
        tlAplicarSeleccion.Controls.Add(new Label
        {
            Text = "REF. (10)", Dock = DockStyle.Fill, Font = Tema.FB(7.5F),
            ForeColor = Tema.Apagado, TextAlign = ContentAlignment.MiddleLeft, Margin = new Padding(0)
        }, 0, 0);
        _txtReferenciaSeleccion = new TextBox { Dock = DockStyle.Fill, MaxLength = 10, Margin = new Padding(0, 3, 6, 2), PlaceholderText = "Referencia manual" };
        var btnAplicarReferencia = CrearBotonPequeno("Aplicar", 74, 25);
        btnAplicarReferencia.Dock = DockStyle.Fill;
        btnAplicarReferencia.Margin = new Padding(0, 2, 4, 1);
        btnAplicarReferencia.Click += (_, _) => AplicarValorSeleccionado("Referencia", _txtReferenciaSeleccion);
        tlAplicarSeleccion.Controls.Add(_txtReferenciaSeleccion, 1, 0);
        tlAplicarSeleccion.Controls.Add(btnAplicarReferencia, 2, 0);
        tlAplicarSeleccion.Controls.Add(new Label
        {
            Text = "CONCEPTO", Dock = DockStyle.Fill, Font = Tema.FB(7.5F),
            ForeColor = Tema.Apagado, TextAlign = ContentAlignment.MiddleLeft, Margin = new Padding(4, 0, 0, 0)
        }, 4, 0);
        _txtConceptoSeleccion = new TextBox { Dock = DockStyle.Fill, MaxLength = 100, Margin = new Padding(0, 3, 6, 2), PlaceholderText = "Concepto manual" };
        var btnAplicarConcepto = CrearBotonPequeno("Aplicar", 74, 25);
        btnAplicarConcepto.Dock = DockStyle.Fill;
        btnAplicarConcepto.Margin = new Padding(0, 2, 4, 1);
        btnAplicarConcepto.Click += (_, _) => AplicarValorSeleccionado("Concepto", _txtConceptoSeleccion);
        tlAplicarSeleccion.Controls.Add(_txtConceptoSeleccion, 5, 0);
        tlAplicarSeleccion.Controls.Add(btnAplicarConcepto, 6, 0);
        tlBuscar.Controls.Add(tlAplicarSeleccion, 0, 1);
        tlBuscar.SetColumnSpan(tlAplicarSeleccion, 3);
        pnlBuscar.Controls.Add(tlBuscar);
        var tipAplicacionManual = new ToolTip();
        tipAplicacionManual.SetToolTip(_txtReferenciaSeleccion, "Referencia manual, máximo 10 caracteres. Se aplica a todos los movimientos seleccionados.");
        tipAplicacionManual.SetToolTip(_txtConceptoSeleccion, "Escribe un concepto y aplícalo a todos los movimientos seleccionados.");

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
            RowCount = 6,
            Padding = new Padding(10, 8, 10, 8),
            BackColor = Tema.Papel,
            Margin = new Padding(0)
        };
        tlDer.RowStyles.Add(new RowStyle(SizeType.Absolute, 22F));
        tlDer.RowStyles.Add(new RowStyle(SizeType.Absolute, 16F));
        tlDer.RowStyles.Add(new RowStyle(SizeType.Absolute, 28F));
        tlDer.RowStyles.Add(new RowStyle(SizeType.Absolute, 40F));
        tlDer.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
        tlDer.RowStyles.Add(new RowStyle(SizeType.Absolute, 44F));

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
        _btnEliminarAsiento = new Button
        {
            Text = "Eliminar asiento seleccionado",
            Dock = DockStyle.Fill,
            Enabled = false,
            Margin = new Padding(0, 6, 0, 4),
            Cursor = Cursors.Hand
        };
        Tema.EstilizarBoton(_btnEliminarAsiento);
        _btnEliminarAsiento.Click += (_, _) => EliminarAsientoSeleccionado();
        _lstAsientos.SelectedIndexChanged += (_, _) =>
            _btnEliminarAsiento.Enabled = _lstAsientos.SelectedItem is AsientoLista;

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
        tlDer.Controls.Add(_btnEliminarAsiento, 0, 5);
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

}
