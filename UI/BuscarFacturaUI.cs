using System.Data;
using System.Diagnostics;

namespace XmlToContpaqi;

/// <summary>
/// Buscador de facturas para conciliar el estado de cuenta bancario con el ADD.
/// No interpreta el PDF: tú lees RFC, monto y razón social del estado de cuenta,
/// los capturas aquí y la app busca los XML que ya tiene indexados.
/// </summary>
public sealed class PaginaBuscarFactura : TabPage
{
    private readonly Func<IReadOnlyList<CfdiInfo>> _proveedorXmls;
    private readonly Action<IReadOnlyList<AddTrabajo>> _enviarAdd;
    private readonly Action? _rescan;

    private TextBox _txtRfc = null!;
    private TextBox _txtMonto = null!;
    private NumericUpDown _numTolerancia = null!;
    private TextBox _txtNombre = null!;
    private ComboBox _cmbDireccion = null!;
    private ComboBox _cmbTipo = null!;
    private DateTimePicker _dtpDesde = null!;
    private DateTimePicker _dtpHasta = null!;

    private DataGridView _grid = null!;
    private DataTable _dt = null!;
    private Label _lblInfo = null!;
    private Label _lblEstado = null!;
    private readonly ToolTip _toolTip = new();

    public PaginaBuscarFactura(
        Func<IReadOnlyList<CfdiInfo>> proveedorXmls,
        Action<IReadOnlyList<AddTrabajo>> enviarAdd,
        Action? rescan = null)
    {
        _proveedorXmls = proveedorXmls;
        _enviarAdd = enviarAdd;
        _rescan = rescan;

        Text = "Buscar Factura";
        BackColor = Tema.Superficie;
        Padding = new Padding(24);

        _dt = new DataTable();
        _dt.Columns.Add("Sel", typeof(bool));
        _dt.Columns.Add("Uuid");
        _dt.Columns.Add("Score", typeof(int));
        _dt.Columns.Add("Coincide");
        _dt.Columns.Add("SerieFolio");
        _dt.Columns.Add("Fecha");
        _dt.Columns.Add("Tipo");
        _dt.Columns.Add("RfcContraparte");
        _dt.Columns.Add("Contraparte");
        _dt.Columns.Add("Total", typeof(decimal));
        _dt.Columns.Add("Concepto");

        // ---------------- Encabezado + filtros ----------------
        var pnlTop = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Tema.Papel,
            Padding = new Padding(16, 10, 16, 10)
        };
        Tema.EstilizarTarjeta(pnlTop);

        var pnlEncabezado = new Panel { Dock = DockStyle.Top, Height = 22, Margin = new Padding(0) };

        _lblInfo = new Label
        {
            Dock = DockStyle.Fill,
            TextAlign = ContentAlignment.MiddleRight,
            Font = Tema.F(8F),
            ForeColor = Tema.Apagado,
            AutoEllipsis = true
        };

        var lblTitulo = new Label
        {
            Text = "BUSCAR FACTURA PARA EL ADD",
            Dock = DockStyle.Left,
            Width = 260,
            TextAlign = ContentAlignment.MiddleLeft,
            Font = Tema.FB(10F),
            ForeColor = Tema.Tinta
        };

        pnlEncabezado.Controls.Add(_lblInfo);
        pnlEncabezado.Controls.Add(lblTitulo);

        var lblAyuda = new Label
        {
            Text = "Lee del estado de cuenta el RFC, el monto y la razón social del movimiento, captúralos aquí y la app " +
                   "busca la factura entre los XML indexados. Después envía el UUID a Metadatos ADD.",
            Dock = DockStyle.Top,
            Height = 32,
            Font = Tema.F(8F),
            ForeColor = Tema.Apagado
        };

        var filtros = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 5,
            RowCount = 3,
            Padding = new Padding(0, 4, 0, 0)
        };
        filtros.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 140F));
        filtros.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 116F));
        filtros.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 112F));
        filtros.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 55F));
        filtros.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 45F));
        filtros.RowStyles.Add(new RowStyle(SizeType.Absolute, 54F));
        filtros.RowStyles.Add(new RowStyle(SizeType.Absolute, 46F));
        filtros.RowStyles.Add(new RowStyle(SizeType.Absolute, 42F));

        _txtRfc = new TextBox { CharacterCasing = CharacterCasing.Upper, MaxLength = 13 };
        _txtMonto = new TextBox();
        _numTolerancia = new NumericUpDown
        {
            DecimalPlaces = 2,
            Minimum = 0m,
            Maximum = 100000m,
            Increment = 0.5m,
            Value = 1m,
            ThousandsSeparator = true
        };
        _txtNombre = new TextBox();
        _cmbDireccion = CrearComboDireccion();
        _cmbTipo = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
        _cmbTipo.Items.Add(new OpcionCombo("Todas", ""));
        _cmbTipo.Items.Add(new OpcionCombo("Ingreso (facturas emitidas)", "I"));
        _cmbTipo.Items.Add(new OpcionCombo("Egreso (notas de crédito)", "E"));
        _cmbTipo.Items.Add(new OpcionCombo("Pago", "P"));
        _cmbTipo.Items.Add(new OpcionCombo("Traslado", "T"));
        _cmbTipo.SelectedIndex = 0;

        _dtpDesde = new DateTimePicker
        {
            Format = DateTimePickerFormat.Short,
            ShowCheckBox = true,
            Checked = false
        };
        _dtpHasta = new DateTimePicker
        {
            Format = DateTimePickerFormat.Short,
            ShowCheckBox = true,
            Checked = false
        };

        filtros.Controls.Add(CrearCampo("RFC DE LA CONTRAPARTE", _txtRfc, "Ej. XAXX010101000"), 0, 0);
        filtros.Controls.Add(CrearCampo("MONTO", _txtMonto, "Ej. 1,160.00"), 1, 0);
        filtros.Controls.Add(CrearCampo("TOLERANCIA ±", _numTolerancia), 2, 0);
        filtros.Controls.Add(CrearCampo("¿QUÉ MOVIMIENTO ES?", _cmbDireccion), 3, 0);
        filtros.Controls.Add(CrearCampo("TIPO DE CFDI", _cmbTipo), 4, 0);

        var pnlNombre = CrearCampo("RAZÓN SOCIAL (EMISOR O RECEPTOR)", _txtNombre);
        filtros.Controls.Add(pnlNombre, 0, 1);
        filtros.SetColumnSpan(pnlNombre, 5);

        filtros.Controls.Add(CrearCampo("DESDE (OPCIONAL)", _dtpDesde), 0, 2);
        filtros.Controls.Add(CrearCampo("HASTA (OPCIONAL)", _dtpHasta), 1, 2);

        var pnlBotones = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.RightToLeft,
            WrapContents = false,
            Padding = new Padding(0, 5, 0, 0)
        };
        var btnRescan = new Button { Text = "Re-escanear XMLs", Width = 145, Height = 29, Margin = new Padding(8, 0, 0, 0) };
        Tema.EstilizarBoton(btnRescan, primario: false);
        btnRescan.Click += (_, _) => Rescanear();
        var btnLimpiar = new Button { Text = "Limpiar", Width = 95, Height = 29, Margin = new Padding(8, 0, 0, 0) };
        Tema.EstilizarBoton(btnLimpiar, primario: false);
        btnLimpiar.Click += (_, _) => Limpiar();
        var btnBuscar = new Button { Text = "Buscar", Width = 120, Height = 29 };
        Tema.EstilizarBoton(btnBuscar, primario: true);
        btnBuscar.Click += (_, _) => Buscar();
        pnlBotones.Controls.Add(btnBuscar);
        pnlBotones.Controls.Add(btnLimpiar);
        pnlBotones.Controls.Add(btnRescan);
        filtros.Controls.Add(pnlBotones, 2, 2);
        filtros.SetColumnSpan(pnlBotones, 3);

        // Enter en cualquier campo ejecuta la búsqueda.
        foreach (var control in new Control[] { _txtRfc, _txtMonto, _txtNombre })
            control.KeyDown += (_, e) =>
            {
                if (e.KeyCode != Keys.Enter) return;
                e.SuppressKeyPress = true;
                Buscar();
            };

        pnlTop.Controls.Add(filtros);
        pnlTop.Controls.Add(lblAyuda);
        pnlTop.Controls.Add(pnlEncabezado);

        // ---------------- Grid de resultados ----------------
        var cardGrid = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Tema.Papel,
            Padding = new Padding(0)
        };
        Tema.EstilizarTarjeta(cardGrid);

        _grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            AutoGenerateColumns = false,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            MultiSelect = true,
            RowHeadersVisible = false
        };
        Tema.EstilizarGrid(_grid);

        AgregarColumna("Sel", "✓", 34);
        AgregarColumna("Uuid", "UUID", 216, fuenteMono: true);
        AgregarColumna("Score", "Score", 58, derecha: true);
        AgregarColumna("Coincide", "Coincidencia", 175, envolver: true);
        AgregarColumna("SerieFolio", "Serie/Folio", 78);
        AgregarColumna("Fecha", "Fecha", 80);
        AgregarColumna("Tipo", "Tipo", 58);
        AgregarColumna("Contraparte", "Contraparte", 185);
        AgregarColumna("Total", "Total", 85, derecha: true);
        AgregarColumna("Concepto", "Concepto", 130, relleno: true);

        _grid.Columns["Sel"]!.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
        _grid.Columns["Concepto"]!.MinimumWidth = 80;
        _grid.RowTemplate.Height = 30;
        _grid.DataSource = _dt;

        _grid.CurrentCellDirtyStateChanged += (_, _) =>
        {
            if (_grid.IsCurrentCellDirty)
                _grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
        };

        _grid.CellDoubleClick += (_, e) =>
        {
            if (e.RowIndex < 0) return;
            EnviarFilas(new[] { e.RowIndex });
        };

        _grid.CellFormatting += (_, e) =>
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0) return;
            if (_grid.Columns[e.ColumnIndex].Name != "Total") return;
            if (e.Value is decimal d) e.Value = d.ToString("N2");
        };

        cardGrid.Controls.Add(_grid);

        // ---------------- Barra inferior ----------------
        var pnlBottom = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            BackColor = Tema.Superficie,
            Padding = new Padding(0, 10, 0, 0)
        };
        pnlBottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
        pnlBottom.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

        _lblEstado = new Label
        {
            Dock = DockStyle.Fill,
            Text = "Escribe RFC, monto o razón social y presiona Buscar.",
            TextAlign = ContentAlignment.MiddleLeft,
            Font = Tema.F(8.5F),
            ForeColor = Tema.Apagado,
            AutoEllipsis = true
        };

        var pnlAcciones = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.RightToLeft,
            WrapContents = false,
            AutoSize = true
        };

        var btnEnviar = new Button { Text = "Enviar a Metadatos ADD", Width = 190, Height = 32, Margin = new Padding(8, 0, 0, 0) };
        Tema.EstilizarBoton(btnEnviar, primario: true);
        btnEnviar.Click += (_, _) => EnviarSeleccionados();

        var btnAbrir = new Button { Text = "Abrir XML", Width = 105, Height = 32 };
        Tema.EstilizarBoton(btnAbrir, primario: false);
        btnAbrir.Click += (_, _) => AbrirXmlSeleccionado();

        pnlAcciones.Controls.Add(btnEnviar);
        pnlAcciones.Controls.Add(btnAbrir);

        pnlBottom.Controls.Add(_lblEstado, 0, 0);
        pnlBottom.Controls.Add(pnlAcciones, 1, 0);

        // ---------------- Raíz ----------------
        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            BackColor = Tema.Superficie
        };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 220F));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 52F));

        root.Controls.Add(pnlTop, 0, 0);
        root.Controls.Add(cardGrid, 0, 1);
        root.Controls.Add(pnlBottom, 0, 2);
        Controls.Add(root);

        Tema.Aplicar(this);
        ActualizarInfo();
    }

    // ------------------------------------------------------------------
    // Construcción
    // ------------------------------------------------------------------

    private static ComboBox CrearComboDireccion()
    {
        var combo = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
        combo.Items.Add(new OpcionCombo("Me pagaron → cliente (receptor)", DireccionBusqueda.MePagaron));
        combo.Items.Add(new OpcionCombo("Yo pagué → proveedor (emisor)", DireccionBusqueda.YoPague));
        combo.Items.Add(new OpcionCombo("No sé / buscar en ambos", DireccionBusqueda.Ambas));
        combo.SelectedIndex = 2;
        return combo;
    }

    private static Panel CrearCampo(string etiqueta, Control control, string? ayuda = null)
    {
        var pnl = new Panel { Dock = DockStyle.Fill, Margin = new Padding(0, 0, 10, 0) };
        var lbl = new Label
        {
            Text = etiqueta,
            Dock = DockStyle.Top,
            Height = 15,
            Font = Tema.FB(7.5F),
            ForeColor = Tema.Apagado
        };
        control.Dock = DockStyle.Top;
        control.Margin = new Padding(0, 2, 0, 0);

        pnl.Controls.Add(control);
        pnl.Controls.Add(lbl);

        if (string.IsNullOrWhiteSpace(ayuda)) return pnl;

        var lblAyuda = new Label
        {
            Text = ayuda,
            Dock = DockStyle.Bottom,
            Height = 14,
            Font = Tema.F(7F),
            ForeColor = Tema.Tenue
        };
        pnl.Controls.Add(lblAyuda);
        return pnl;
    }

    private void AgregarColumna(string nombre, string titulo, int ancho, bool derecha = false, bool relleno = false, bool fuenteMono = false, bool envolver = false)
    {
        var col = new DataGridViewTextBoxColumn
        {
            DataPropertyName = nombre,
            Name = nombre,
            HeaderText = titulo,
            Width = ancho,
            ReadOnly = nombre != "Sel",
            SortMode = DataGridViewColumnSortMode.NotSortable
        };

        if (nombre == "Sel")
        {
            _grid.Columns.Add(new DataGridViewCheckBoxColumn
            {
                DataPropertyName = nombre,
                Name = nombre,
                HeaderText = titulo,
                Width = ancho,
                SortMode = DataGridViewColumnSortMode.NotSortable
            });
            return;
        }

        if (derecha) col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
        if (fuenteMono) col.DefaultCellStyle.Font = Tema.FM(7.5F);
        if (envolver) col.DefaultCellStyle.WrapMode = DataGridViewTriState.True;
        if (relleno) col.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
        _grid.Columns.Add(col);
    }

    // ------------------------------------------------------------------
    // Búsqueda
    // ------------------------------------------------------------------

    private void Buscar()
    {
        decimal? monto = null;
        if (!string.IsNullOrWhiteSpace(_txtMonto.Text))
        {
            if (!BusquedaFacturaService.TryParseMonto(_txtMonto.Text, out decimal m))
            {
                Estado($"No se entendió el monto \"{_txtMonto.Text.Trim()}\". Ejemplo válido: 1,160.00", true);
                _txtMonto.Focus();
                return;
            }
            monto = m;
        }

        if (_dtpDesde.Checked && _dtpHasta.Checked && _dtpDesde.Value.Date > _dtpHasta.Value.Date)
        {
            Estado("La fecha DESDE no puede ser mayor que HASTA.", true);
            return;
        }

        var criterios = new CriteriosBusqueda
        {
            Rfc = _txtRfc.Text.Trim(),
            Nombre = _txtNombre.Text.Trim(),
            Monto = monto,
            Tolerancia = _numTolerancia.Value,
            Direccion = (_cmbDireccion.SelectedItem as OpcionCombo)?.Direccion ?? DireccionBusqueda.Ambas,
            TipoComprobante = (_cmbTipo.SelectedItem as OpcionCombo)?.Tipo ?? "",
            Desde = _dtpDesde.Checked ? _dtpDesde.Value.Date : null,
            Hasta = _dtpHasta.Checked ? _dtpHasta.Value.Date : null
        };

        if (!criterios.TieneCriterios)
        {
            Estado("Escribe al menos el RFC, el monto o la razón social del movimiento.", true);
            _txtRfc.Focus();
            return;
        }

        var xmls = _proveedorXmls();
        if (xmls.Count == 0)
        {
            Estado("No hay XML indexados. Revisa la carpeta de XMLs en Configuración o presiona Re-escanear.", true);
            return;
        }

        var resultados = BusquedaFacturaService.Buscar(xmls, criterios);
        Poblar(resultados, xmls.Count, criterios);
    }

    private void Poblar(List<CandidatoFactura> resultados, int totalXmls, CriteriosBusqueda criterios)
    {
        _dt.Rows.Clear();

        // Si solo hay una coincidencia, se marca para enviarla con un clic.
        bool marcarUnico = resultados.Count == 1;

        foreach (var r in resultados)
        {
            var x = r.Xml;
            _dt.Rows.Add(
                marcarUnico,
                x.Uuid,
                r.Score,
                r.Motivos,
                x.SerieFolio,
                x.FechaTexto,
                x.TipoDescripcion,
                r.ContraparteRfc,
                r.ContraparteNombre,
                x.Total,
                x.Descripcion);
        }

        _grid.ClearSelection();

        if (resultados.Count == 0)
        {
            string pista = criterios.Monto.HasValue
                ? $" Prueba ampliando la tolerancia (ahora ±{criterios.Tolerancia:N2}) o revisa el importe."
                : " Prueba cambiando el RFC, el nombre o la dirección del movimiento.";
            Estado($"Sin coincidencias entre {totalXmls} XML indexados.{pista}", true);
            return;
        }

        string resumen = $"{resultados.Count} candidato(s) de {totalXmls} XML indexados.";
        if (resultados[0].Score >= 85)
            resumen += $" Mejor coincidencia: {resultados[0].Xml.SerieFolio} ({resultados[0].Score} pts).";
        Estado(resumen, false);

        _grid.Rows[0].Selected = true;
        _grid.CurrentCell = _grid.Rows[0].Cells[1];
    }

    private void Limpiar()
    {
        _txtRfc.Clear();
        _txtMonto.Clear();
        _txtNombre.Clear();
        _numTolerancia.Value = 1m;
        _cmbDireccion.SelectedIndex = 2;
        _cmbTipo.SelectedIndex = 0;
        _dtpDesde.Checked = false;
        _dtpHasta.Checked = false;
        _dt.Rows.Clear();
        Estado("Escribe RFC, monto o razón social y presiona Buscar.", false);
        ActualizarInfo();
        _txtRfc.Focus();
    }

    private void Rescanear()
    {
        if (_rescan == null) return;
        Cursor = Cursors.WaitCursor;
        try
        {
            _rescan();
        }
        finally
        {
            Cursor = Cursors.Default;
        }
        ActualizarInfo();
        Estado("XMLs re-escaneados. Vuelve a ejecutar la búsqueda.", false);
    }

    // ------------------------------------------------------------------
    // Envío al ADD
    // ------------------------------------------------------------------

    private void EnviarSeleccionados()
    {
        var filas = new List<int>();
        for (int i = 0; i < _dt.Rows.Count; i++)
            if (_dt.Rows[i]["Sel"] is bool marcado && marcado)
                filas.Add(i);

        if (filas.Count == 0)
        {
            Estado("Marca con ✓ las facturas que quieras enviar, o haz doble clic sobre una fila.", true);
            return;
        }

        EnviarFilas(filas);
    }

    private void EnviarFilas(IEnumerable<int> filas)
    {
        var trabajos = new List<AddTrabajo>();
        foreach (int i in filas.Distinct())
        {
            if (i < 0 || i >= _dt.Rows.Count) continue;
            string uuid = (_dt.Rows[i]["Uuid"]?.ToString() ?? "").Trim();
            if (uuid.Length == 0) continue;
            trabajos.Add(new AddTrabajo
            {
                Uuid = uuid,
                SerieFolio = _dt.Rows[i]["SerieFolio"]?.ToString() ?? "",
                Referencia = AddMetadataService.ReferenciaPorDefecto
            });
        }

        if (trabajos.Count == 0)
        {
            Estado("Las filas seleccionadas no tienen UUID.", true);
            return;
        }

        _enviarAdd(trabajos);
        Estado($"{trabajos.Count} UUID(s) enviados a Metadatos ADD.", false);
    }

    private void AbrirXmlSeleccionado()
    {
        if (_grid.CurrentRow == null) return;
        int i = _grid.CurrentRow.Index;
        if (i < 0 || i >= _dt.Rows.Count) return;

        string uuid = (_dt.Rows[i]["Uuid"]?.ToString() ?? "").Trim();
        var xml = _proveedorXmls().FirstOrDefault(x =>
            string.Equals(x.Uuid, uuid, StringComparison.OrdinalIgnoreCase));

        if (xml == null || !File.Exists(xml.RutaXml))
        {
            Estado("No se encontró el archivo XML de esa factura.", true);
            return;
        }

        try
        {
            Process.Start(new ProcessStartInfo(xml.RutaXml) { UseShellExecute = true });
        }
        catch (Exception ex)
        {
            Estado("No se pudo abrir el XML: " + ex.Message, true);
        }
    }

    // ------------------------------------------------------------------
    // Estado e información
    // ------------------------------------------------------------------

    private void ActualizarInfo()
    {
        int total = _proveedorXmls().Count;
        string carpeta = AppPaths.CarpetaXml;
        _lblInfo.Text = total == 0
            ? "Sin XML indexados · revisa la carpeta en Configuración"
            : $"{total} XML indexados · {Path.GetFileName(carpeta.TrimEnd(Path.DirectorySeparatorChar))}";
        _toolTip.SetToolTip(_lblInfo, carpeta);
    }

    /// <summary>La llama MainForm después del escaneo: el índice puede llegar después de crear la pestaña.</summary>
    public void RefrescarInfo() => ActualizarInfo();

    private void Estado(string texto, bool problema)
    {
        _lblEstado.Text = texto;
        _lblEstado.ForeColor = problema ? Tema.Tinta : Tema.Apagado;
        _lblEstado.Font = problema ? Tema.FB(8.5F) : Tema.F(8.5F);
    }

    protected override void OnVisibleChanged(EventArgs e)
    {
        base.OnVisibleChanged(e);
        if (Visible) ActualizarInfo();
    }

    protected override void OnEnter(EventArgs e)
    {
        base.OnEnter(e);
        ActualizarInfo();
    }

    private sealed class OpcionCombo
    {
        private readonly string _texto;

        public OpcionCombo(string texto, string tipo)
        {
            _texto = texto;
            Tipo = tipo;
        }

        public OpcionCombo(string texto, DireccionBusqueda direccion)
        {
            _texto = texto;
            Direccion = direccion;
        }

        public string Tipo { get; } = "";
        public DireccionBusqueda Direccion { get; } = DireccionBusqueda.Ambas;
        public override string ToString() => _texto;
    }
}
