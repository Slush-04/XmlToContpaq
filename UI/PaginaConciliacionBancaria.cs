using System.ComponentModel;
using System.Globalization;
using System.Text;

namespace XmlToContpaqi;

public sealed class PaginaConciliacionBancaria : TabPage
{
    private readonly BindingList<MovimientoEstadoCuenta> _movimientos = new();
    private readonly BindingList<FilaConciliacion> _filas = new();
    private readonly Func<IReadOnlyList<CfdiInfo>>? _proveedorFacturas;
    private IReadOnlyList<MovimientoAuxiliar> _auxiliares = Array.Empty<MovimientoAuxiliar>();
    private readonly DataGridView _grid;
    private readonly Label _lblArchivo;
    private readonly Label _lblAuxiliar;
    private readonly Label _lblResumen;
    private readonly CheckBox _chkFacturas;
    private readonly ComboBox _cmbCuenta;
    private string _textoExtraido = "";
    private IReadOnlyList<MovimientoAuxiliar> _auxiliaresImportados = Array.Empty<MovimientoAuxiliar>();

    public PaginaConciliacionBancaria(Func<IReadOnlyList<CfdiInfo>>? proveedorFacturas = null)
    {
        _proveedorFacturas = proveedorFacturas;
        BackColor = Tema.Superficie;
        Padding = new Padding(24);

        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            BackColor = Tema.Superficie,
            Margin = Padding.Empty
        };
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 100));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 54));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        var cabecera = new Panel { Dock = DockStyle.Fill, BackColor = Tema.Papel, Padding = new Padding(16, 12, 16, 10) };
        Tema.EstilizarTarjeta(cabecera);
        var titulo = new Label
        {
            Text = "FUENTES DE LA CONCILIACIÓN",
            Font = Tema.FB(10F),
            ForeColor = Tema.Tinta,
            AutoSize = true,
            Location = new Point(16, 12)
        };
        _lblArchivo = new Label
        {
            Text = "Banco: configura el estado de cuenta PDF en Configuración y Base de datos",
            Font = Tema.F(9F),
            ForeColor = Tema.Apagado,
            AutoEllipsis = true,
            Location = new Point(17, 37),
            Size = new Size(500, 20),
            Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        };
        _lblAuxiliar = new Label
        {
            Text = "CONTPAQi: configura el auxiliar en Configuración y Base de datos",
            Font = Tema.F(9F),
            ForeColor = Tema.Apagado,
            AutoEllipsis = true,
            Location = new Point(17, 62),
            Size = new Size(500, 20),
            Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        };
        _lblResumen = new Label
        {
            Text = "0 movimientos",
            Font = Tema.F(9F),
            ForeColor = Tema.Apagado,
            TextAlign = ContentAlignment.MiddleRight,
            Location = new Point(540, 37),
            Size = new Size(450, 42),
            Anchor = AnchorStyles.Top | AnchorStyles.Right
        };
        cabecera.Controls.Add(_lblResumen);
        cabecera.Controls.Add(_lblAuxiliar);
        cabecera.Controls.Add(_lblArchivo);
        cabecera.Controls.Add(titulo);

        var acciones = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            BackColor = Tema.Superficie,
            WrapContents = false,
            Padding = new Padding(0, 8, 0, 0)
        };
        var btnCargar = CrearBoton("Cargar archivos configurados", true);
        btnCargar.Click += async (_, _) => await CargarArchivosConfiguradosAsync();
        var btnTexto = CrearBoton("Ver texto extraído", false);
        btnTexto.Click += (_, _) => VerTextoExtraido();
        var btnConciliar = CrearBoton("Comparar movimientos", false);
        btnConciliar.Click += (_, _) => ActualizarConciliacion();
        _cmbCuenta = new ComboBox
        {
            Width = 190,
            Height = 32,
            DropDownStyle = ComboBoxStyle.DropDownList,
            Enabled = false,
            AccessibleName = "Filtrar movimientos auxiliares por cuenta contable",
            Margin = new Padding(8, 1, 8, 0)
        };
        _cmbCuenta.Items.Add("Todas las cuentas");
        _cmbCuenta.SelectedIndex = 0;
        _cmbCuenta.SelectedIndexChanged += CuentaAuxiliarSeleccionada;
        _chkFacturas = new CheckBox
        {
            Text = "Sugerir CFDI",
            AutoSize = true,
            Checked = false,
            Margin = new Padding(8, 8, 8, 0),
            ForeColor = Tema.Tinta,
            Font = Tema.F(9F),
            Enabled = _proveedorFacturas is not null
        };
        _chkFacturas.CheckedChanged += (_, _) => ActualizarConciliacion();
        var btnCsv = CrearBoton("Exportar conciliación CSV", false);
        btnCsv.Click += (_, _) => ExportarCsv();
        acciones.Controls.AddRange(new Control[] { btnCargar, _cmbCuenta, btnTexto, btnConciliar, _chkFacturas, btnCsv });

        _grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            AutoGenerateColumns = false,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = true,
            RowHeadersVisible = false,
            BackgroundColor = Tema.Papel,
            BorderStyle = BorderStyle.None,
            SelectionMode = DataGridViewSelectionMode.CellSelect,
            MultiSelect = true,
            DataSource = _filas
        };
        AgregarColumnaTexto(nameof(FilaConciliacion.Estado), "RESULTADO", 155);
        AgregarColumnaFecha(nameof(FilaConciliacion.FechaBanco), "FECHA BANCO", 100);
        AgregarColumnaTexto(nameof(FilaConciliacion.ConceptoBanco), "MOVIMIENTO BANCO", 220, true);
        AgregarColumnaImporte(nameof(FilaConciliacion.ImportePorClasificar), "IMPORTE SIN CLASIFICAR", 145);
        AgregarColumnaImporte(nameof(FilaConciliacion.Retiro), "RETIRO", 100);
        AgregarColumnaImporte(nameof(FilaConciliacion.Deposito), "DEPÓSITO", 100);
        AgregarColumnaFecha(nameof(FilaConciliacion.FechaAuxiliar), "FECHA AUX.", 100);
        AgregarColumnaTexto(nameof(FilaConciliacion.ConceptoAuxiliar), "CONCEPTO AUXILIAR", 220, true);
        AgregarColumnaTexto(nameof(FilaConciliacion.CuentaAuxiliar), "CUENTA", 120);
        AgregarColumnaImporte(nameof(FilaConciliacion.ImporteAuxiliar), "IMPORTE AUX.", 110, true);
        AgregarColumnaImporte(nameof(FilaConciliacion.Cargo), "CARGO", 100, true);
        AgregarColumnaImporte(nameof(FilaConciliacion.Abono), "ABONO", 100, true);
        AgregarColumnaImporte(nameof(FilaConciliacion.Diferencia), "DIFERENCIA", 110, true);
        AgregarColumnaTexto(nameof(FilaConciliacion.Factura), "CFDI POSIBLE", 190);
        AgregarColumnaTexto(nameof(FilaConciliacion.Detalle), "DETALLE", 300, true);
        Tema.EstilizarGrid(_grid);
        _grid.CellFormatting += FormatearEstado;
        _grid.CellEndEdit += (_, e) =>
        {
            string nombre = _grid.Columns[e.ColumnIndex].Name;
            if (nombre is nameof(FilaConciliacion.ImportePorClasificar) or nameof(FilaConciliacion.Retiro) or nameof(FilaConciliacion.Deposito))
                BeginInvoke((Action)ActualizarConciliacion);
        };

        root.Controls.Add(cabecera, 0, 0);
        root.Controls.Add(acciones, 0, 1);
        root.Controls.Add(_grid, 0, 2);
        Controls.Add(root);
        Tema.CambioModo += AplicarTema;
        Disposed += (_, _) => Tema.CambioModo -= AplicarTema;
    }

    private void AgregarColumnaTexto(string propiedad, string titulo, int ancho, bool fill = false) => _grid.Columns.Add(new DataGridViewTextBoxColumn
    {
        DataPropertyName = propiedad,
        Name = propiedad,
        HeaderText = titulo,
        Width = ancho,
        AutoSizeMode = fill ? DataGridViewAutoSizeColumnMode.Fill : DataGridViewAutoSizeColumnMode.None,
        MinimumWidth = fill ? 160 : 5,
        ReadOnly = true
    });

    private void AgregarColumnaFecha(string propiedad, string titulo, int ancho) => _grid.Columns.Add(new DataGridViewTextBoxColumn
    {
        DataPropertyName = propiedad,
        Name = propiedad,
        HeaderText = titulo,
        Width = ancho,
        ReadOnly = true,
        DefaultCellStyle = new DataGridViewCellStyle { Format = "dd/MM/yyyy", NullValue = "" }
    });

    private void AgregarColumnaImporte(string propiedad, string titulo, int ancho, bool soloLectura = false) => _grid.Columns.Add(new DataGridViewTextBoxColumn
    {
        DataPropertyName = propiedad,
        Name = propiedad,
        HeaderText = titulo,
        Width = ancho,
        DefaultCellStyle = new DataGridViewCellStyle
        {
            Alignment = DataGridViewContentAlignment.MiddleRight,
            Format = "N2",
            NullValue = ""
        },
        ReadOnly = soloLectura,
        AutoSizeMode = soloLectura ? DataGridViewAutoSizeColumnMode.None : DataGridViewAutoSizeColumnMode.None
    });

    private static Button CrearBoton(string texto, bool primario)
    {
        var boton = new Button { Text = texto, AutoSize = true, Height = 34, Margin = new Padding(0, 0, 8, 0) };
        Tema.EstilizarBoton(boton, primario);
        return boton;
    }

    private async Task CargarArchivosConfiguradosAsync()
    {
        string pdf = ConfiguracionRutas.PdfBanco;
        string auxiliar = ConfiguracionRutas.Auxiliar;
        if (!File.Exists(pdf) || !File.Exists(auxiliar))
        {
            MessageBox.Show(this, "Selecciona el PDF bancario y el auxiliar en Configuración y Base de datos.",
                "Archivos de conciliación", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        await CargarPdfAsync(pdf);
        CargarAuxiliar(auxiliar);
    }

    private async Task CargarPdfAsync(string ruta)
    {
        _movimientos.Clear();
        _textoExtraido = "";
        _lblArchivo.Text = $"Banco: leyendo {Path.GetFileName(ruta)}…";
        ActualizarConciliacion();
        Cursor anterior = Cursor;
        Cursor = Cursors.WaitCursor;
        try
        {
            string texto = await Task.Run(() => ExtractorEstadoCuentaPdf.ExtraerTexto(ruta));
            if (string.IsNullOrWhiteSpace(texto))
            {
                _lblArchivo.Text = "Banco: el PDF no contiene texto seleccionable";
                ActualizarConciliacion();
                MessageBox.Show(this,
                    "No se encontró texto seleccionable en el PDF. Si es un documento escaneado, hace falta OCR para leerlo.",
                    "PDF sin texto", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var extraidos = ExtractorEstadoCuentaPdf.ExtraerMovimientos(texto);
            _movimientos.RaiseListChangedEvents = false;
            _movimientos.Clear();
            foreach (var movimiento in extraidos) _movimientos.Add(movimiento);
            _movimientos.RaiseListChangedEvents = true;
            _movimientos.ResetBindings();

            _textoExtraido = texto;
            _lblArchivo.Text = $"Banco: {Path.GetFileName(ruta)}";
            ActualizarConciliacion();
            if (_movimientos.Count == 0)
                MessageBox.Show(this,
                    "Se pudo leer el texto del PDF, pero no se reconocieron movimientos con fecha e importes al inicio de cada línea. Revisa «Ver texto extraído»; el formato de este banco puede requerir una regla específica.",
                    "Sin movimientos detectados", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"No fue posible leer el PDF.\n\n{ex.Message}", "Error al leer el estado", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            _lblArchivo.Text = "Banco: no se pudo leer el PDF";
            ActualizarConciliacion();
        }
        finally
        {
            Cursor = anterior;
        }
    }

    private void CargarAuxiliar(string ruta)
    {
        try
        {
            var leidos = ImportadorAuxiliarContpaqi.Leer(ruta);
            _auxiliaresImportados = leidos;
            CargarCuentasAuxiliares();
            _lblAuxiliar.Text = $"CONTPAQi: {Path.GetFileName(ruta)} · {leidos.Count} movimientos";
            ActualizarConciliacion();
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"No pude importar el auxiliar.\n\n{ex.Message}", "Error al abrir el auxiliar", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private void CargarCuentasAuxiliares()
    {
        _cmbCuenta.SelectedIndexChanged -= CuentaAuxiliarSeleccionada;
        _cmbCuenta.Items.Clear();
        _cmbCuenta.Items.Add("Todas las cuentas");
        var cuentas = _auxiliaresImportados.Select(x => x.Cuenta).Where(x => x.Length > 0)
            .Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(x => x, StringComparer.OrdinalIgnoreCase).ToList();
        foreach (string cuenta in cuentas) _cmbCuenta.Items.Add(cuenta);
        _cmbCuenta.Enabled = cuentas.Count > 1;
        _cmbCuenta.SelectedIndex = cuentas.Count == 1 ? 1 : 0;
        _cmbCuenta.SelectedIndexChanged += CuentaAuxiliarSeleccionada;
        AplicarFiltroCuenta();
    }

    private void CuentaAuxiliarSeleccionada(object? sender, EventArgs e) => AplicarFiltroCuenta();

    private void AplicarFiltroCuenta()
    {
        string cuenta = _cmbCuenta.SelectedItem?.ToString() ?? "Todas las cuentas";
        _auxiliares = cuenta == "Todas las cuentas"
            ? _auxiliaresImportados
            : _auxiliaresImportados.Where(x => string.Equals(x.Cuenta, cuenta, StringComparison.OrdinalIgnoreCase)).ToList();
        ActualizarConciliacion();
    }

    private void VerTextoExtraido()
    {
        if (string.IsNullOrWhiteSpace(_textoExtraido))
        {
            MessageBox.Show(this, "Primero carga un estado de cuenta en PDF.", "Texto del estado", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        using var ventana = new Form
        {
            Text = "Texto extraído del estado de cuenta",
            StartPosition = FormStartPosition.CenterParent,
            Size = new Size(900, 650),
            MinimumSize = new Size(600, 400),
            BackColor = Tema.Papel
        };
        var texto = new RichTextBox
        {
            Dock = DockStyle.Fill,
            ReadOnly = true,
            WordWrap = false,
            Font = Tema.FM(9F),
            BackColor = Tema.Papel,
            ForeColor = Tema.Texto,
            Text = _textoExtraido
        };
        ventana.Controls.Add(texto);
        Tema.Aplicar(ventana);
        ventana.ShowDialog(this);
    }

    private void ExportarCsv()
    {
        if (_filas.Count == 0)
        {
            MessageBox.Show(this, "Carga el PDF y el auxiliar antes de exportar el resultado de conciliación.", "Exportar conciliación", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        string ruta;
        try { ruta = ConfiguracionRutas.NuevaRutaSalida("conciliacion_bancaria", ".csv"); }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.Message, "Carpeta de salida", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        using var escritor = new StreamWriter(ruta, false, new UTF8Encoding(true));
        escritor.WriteLine("Estado,FechaBanco,ConceptoBanco,ImporteSinClasificar,Retiro,Deposito,FechaAuxiliar,Cuenta,ConceptoAuxiliar,Referencia,Cargo,Abono,ImporteAuxiliar,Diferencia,Detalle,CFDIPosible");
        foreach (var fila in _filas)
        {
            var b = fila.Banco;
            var a = fila.Auxiliar;
            string[] campos =
            {
                fila.Estado,
                b?.Fecha?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) ?? "",
                b?.Descripcion ?? "",
                b?.MontoDetectado?.ToString("0.00", CultureInfo.InvariantCulture) ?? "",
                b?.Retiro?.ToString("0.00", CultureInfo.InvariantCulture) ?? "",
                b?.Deposito?.ToString("0.00", CultureInfo.InvariantCulture) ?? "",
                a?.Fecha?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) ?? "",
                a?.Cuenta ?? "",
                a?.Concepto ?? "",
                a?.Referencia ?? "",
                a?.Cargo.ToString("0.00", CultureInfo.InvariantCulture) ?? "",
                a?.Abono.ToString("0.00", CultureInfo.InvariantCulture) ?? "",
                a?.ImporteSinTipo?.ToString("0.00", CultureInfo.InvariantCulture) ?? "",
                fila.Diferencia.ToString("0.00", CultureInfo.InvariantCulture),
                fila.Detalle,
                fila.Factura
            };
            escritor.WriteLine(CsvUtil.UnirComas(campos));
        }
        MessageBox.Show(this, $"Resultado de conciliación exportado en:\n{ruta}", "Exportación completa", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    private void ActualizarConciliacion()
    {
        IReadOnlyList<CfdiInfo>? facturas = null;
        if (_chkFacturas.Checked)
        {
            try { facturas = _proveedorFacturas?.Invoke(); }
            catch { facturas = Array.Empty<CfdiInfo>(); }
        }

        var conciliados = ConciliadorMovimientosService.Conciliar(_movimientos.ToList(), _auxiliares, facturas);
        _filas.RaiseListChangedEvents = false;
        _filas.Clear();
        foreach (var fila in conciliados) _filas.Add(fila);
        _filas.RaiseListChangedEvents = true;
        _filas.ResetBindings();

        int correctos = _filas.Count(x => x.Estado == "Conciliado");
        int revisar = _filas.Count(x => x.Estado == "Revisar");
        int banco = _filas.Count(x => x.Estado == "Sólo estado de cuenta");
        int auxiliar = _filas.Count(x => x.Estado == "Sólo CONTPAQi");
        int cfdi = _filas.Count(x => x.Factura.StartsWith("1 posible", StringComparison.Ordinal));
        _lblResumen.Text = $"{correctos} conciliados · {revisar} revisar · {banco + auxiliar} sin pareja" +
            (_chkFacturas.Checked ? $" · {cfdi} CFDI posibles" : "");
    }

    private void FormatearEstado(object? sender, DataGridViewCellFormattingEventArgs e)
    {
        if (e.CellStyle is null || e.RowIndex < 0 || e.ColumnIndex < 0 ||
            _grid.Rows[e.RowIndex].DataBoundItem is not FilaConciliacion fila ||
            _grid.Columns[e.ColumnIndex].Name != nameof(FilaConciliacion.Estado)) return;
        if (fila.Estado == "Conciliado") e.CellStyle.ForeColor = Color.SeaGreen;
        else if (fila.Estado == "Revisar") e.CellStyle.ForeColor = Color.DarkOrange;
        else e.CellStyle.ForeColor = Tema.Apagado;
        e.CellStyle.Font = Tema.FB(8.5F);
    }

    private void AplicarTema()
    {
        BackColor = Tema.Superficie;
        Tema.Aplicar(this);
    }
}
