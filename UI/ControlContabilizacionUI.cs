using System.Globalization;
using System.Text;

namespace XmlToContpaqi;

/// <summary>
/// Control de contabilización por UUID: lista los CFDI del ADD y marca cuáles
/// ya tienen asiento o exportación a TXT en esta aplicación.
///
/// No lee pólizas de CONTPAQi ni requiere usuario de SQL: compara contra la base
/// local del cliente activo (asientos guardados e historial de exportaciones).
/// </summary>
public sealed class PaginaControlContabilizacion : TabPage
{
    private const string ClaveEmpresa = "control_contab_empresa_guid";

    private readonly ComboBox _cmbEmpresa = new();
    private readonly Button _btnRecargar;
    private readonly Button _btnAnalizar;
    private readonly DateTimePicker _dtpDesde;
    private readonly DateTimePicker _dtpHasta;
    private readonly TextBox _txtBuscar;
    private readonly ComboBox _cmbEstado;
    private readonly Button _btnRecalcular;
    private readonly Button _btnCsv;
    private readonly Button _btnCopiar;
    private readonly DataGridView _grid;
    private readonly Label _lblContexto;
    private readonly Label _lblResumen;
    private readonly Label _lblMensaje;
    private readonly ToolTip _tipEstados;

    private readonly List<AddEmpresa> _empresas = new();
    private List<FilaControlContabilizacion> _filas = new();
    private IReadOnlyList<AddDocumento> _documentos = Array.Empty<AddDocumento>();
    private string _empresaAnalizadaGuid = "";
    private bool _empresasCargadas;
    private bool _ocupado;

    public PaginaControlContabilizacion()
    {
        Text = "Control de contabilización";
        BackColor = Tema.Superficie;
        Padding = new Padding(24);

        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 4,
            BackColor = Tema.Superficie,
            Margin = Padding.Empty
        };
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 148));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 54));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        // ===== 1. Empresa, periodo y análisis =====
        var cabecera = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Tema.Papel,
            Padding = new Padding(16, 10, 16, 10)
        };
        Tema.EstilizarTarjeta(cabecera);

        var pnlTitulo = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            Height = 28,
            ColumnCount = 2,
            RowCount = 1,
            BackColor = Tema.Papel
        };
        pnlTitulo.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
        pnlTitulo.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

        pnlTitulo.Controls.Add(new Label
        {
            Text = "CONTROL DE CONTABILIZACIÓN POR UUID",
            Font = Tema.FB(10F),
            ForeColor = Tema.Tinta,
            AutoSize = true,
            Dock = DockStyle.Fill,
            TextAlign = ContentAlignment.MiddleLeft
        }, 0, 0);

        _lblContexto = new Label
        {
            Text = "Cliente local: — · ADD: elige una empresa",
            Font = Tema.F(8.5F),
            ForeColor = Tema.Apagado,
            AutoSize = true,
            Anchor = AnchorStyles.Right,
            TextAlign = ContentAlignment.MiddleRight
        };
        pnlTitulo.Controls.Add(_lblContexto, 1, 0);

        var tlCampos = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 4,
            RowCount = 2,
            BackColor = Tema.Papel,
            Padding = new Padding(0, 4, 0, 0)
        };
        tlCampos.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
        tlCampos.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 142F));
        tlCampos.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 142F));
        tlCampos.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 132F));
        tlCampos.RowStyles.Add(new RowStyle(SizeType.Absolute, 18F));
        tlCampos.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

        tlCampos.Controls.Add(CrearEtiqueta("EMPRESA DEL ADD"), 0, 0);
        tlCampos.Controls.Add(CrearEtiqueta("DESDE"), 1, 0);
        tlCampos.Controls.Add(CrearEtiqueta("HASTA"), 2, 0);
        tlCampos.Controls.Add(new Label { Text = "", Height = 1 }, 3, 0);

        var pnlEmpresa = new Panel { Dock = DockStyle.Fill, Margin = new Padding(0, 0, 12, 0) };
        _cmbEmpresa.Dock = DockStyle.Fill;
        _cmbEmpresa.DropDownStyle = ComboBoxStyle.DropDownList;
        _cmbEmpresa.Margin = new Padding(0);
        _cmbEmpresa.SelectedIndexChanged += (_, _) => GuardarEmpresaElegida();

        _btnRecargar = CrearBoton("Recargar", false);
        _btnRecargar.AutoSize = false;
        _btnRecargar.Dock = DockStyle.Right;
        _btnRecargar.Width = 84;
        _btnRecargar.Margin = new Padding(6, 0, 0, 0);
        _btnRecargar.Click += async (_, _) => await CargarEmpresasAsync(forzar: true);

        pnlEmpresa.Controls.Add(_cmbEmpresa);
        pnlEmpresa.Controls.Add(_btnRecargar);
        tlCampos.Controls.Add(pnlEmpresa, 0, 1);

        _dtpDesde = CrearFecha(DateTime.Today.AddMonths(-3));
        _dtpDesde.Margin = new Padding(0, 0, 12, 0);
        tlCampos.Controls.Add(_dtpDesde, 1, 1);

        _dtpHasta = CrearFecha(DateTime.Today);
        _dtpHasta.Margin = new Padding(0, 0, 12, 0);
        tlCampos.Controls.Add(_dtpHasta, 2, 1);

        _btnAnalizar = CrearBoton("Analizar ahora", true);
        _btnAnalizar.AutoSize = false;
        _btnAnalizar.Dock = DockStyle.Fill;
        _btnAnalizar.Margin = new Padding(0, 0, 0, 0);
        _btnAnalizar.Click += async (_, _) => await AnalizarAsync();
        tlCampos.Controls.Add(_btnAnalizar, 3, 1);

        cabecera.Controls.Add(tlCampos);
        cabecera.Controls.Add(pnlTitulo);

        // ===== 2. Filtros y acciones =====
        var acciones = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            BackColor = Tema.Superficie,
            WrapContents = true,
            AutoScroll = true,
            Padding = new Padding(0, 7, 0, 3),
            Margin = Padding.Empty
        };

        _cmbEstado = new ComboBox
        {
            Width = 145,
            DropDownStyle = ComboBoxStyle.DropDownList,
            Margin = new Padding(0, 0, 8, 0)
        };
        _cmbEstado.Items.AddRange(new object[]
        {
            "Todos los estados", "Pendientes", "Exportados", "Contabilizados", "Duplicados", "Sin UUID"
        });
        _cmbEstado.SelectedIndex = 0;
        _cmbEstado.SelectedIndexChanged += (_, _) => RefrescarVista();

        _txtBuscar = new TextBox
        {
            Width = 260,
            PlaceholderText = "Buscar UUID, serie/folio, RFC o emisor…",
            Margin = new Padding(0, 0, 8, 0)
        };
        _txtBuscar.TextChanged += (_, _) => RefrescarVista();

        _btnRecalcular = CrearBoton("Recalcular estado", false);
        _btnRecalcular.Margin = new Padding(0, 0, 8, 0);
        _btnRecalcular.Click += (_, _) => RecalcularEstados();

        _btnCsv = CrearBoton("Exportar CSV", false);
        _btnCsv.Margin = new Padding(0, 0, 8, 0);
        _btnCsv.Click += (_, _) => ExportarCsv();

        _btnCopiar = CrearBoton("Copiar UUIDs", false);
        _btnCopiar.Margin = new Padding(0, 0, 8, 0);
        _btnCopiar.Click += (_, _) => CopiarUuids();

        acciones.Controls.AddRange(new Control[]
        {
            _cmbEstado, _txtBuscar, _btnRecalcular, _btnCsv, _btnCopiar
        });

        _tipEstados = new ToolTip();
        const string ayudaEstados =
            "Contabilizado = asiento guardado en esta app (todavía debe cargarse el TXT en CONTPAQi). " +
            "Exportado = TXT generado desde esta app. No se leen pólizas directamente de CONTPAQi.";
        _tipEstados.SetToolTip(_cmbEstado, ayudaEstados);

        // ===== 3. Mensaje y resumen =====
        var pnlResumen = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            BackColor = Tema.Superficie,
            Margin = Padding.Empty
        };
        pnlResumen.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
        pnlResumen.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

        _lblMensaje = new Label
        {
            Text = "Elige la empresa del ADD y el periodo; después pulsa «Analizar ahora».",
            Font = Tema.F(8.5F),
            ForeColor = Tema.Apagado,
            AutoEllipsis = true,
            Dock = DockStyle.Fill,
            TextAlign = ContentAlignment.MiddleLeft
        };

        _lblResumen = new Label
        {
            Text = "Sin analizar",
            Font = Tema.FB(8.5F),
            ForeColor = Tema.Apagado,
            AutoSize = true,
            Anchor = AnchorStyles.Right,
            TextAlign = ContentAlignment.MiddleRight,
            Padding = new Padding(12, 0, 0, 0)
        };

        pnlResumen.Controls.Add(_lblMensaje, 0, 0);
        pnlResumen.Controls.Add(_lblResumen, 1, 0);
        _tipEstados.SetToolTip(_lblResumen, ayudaEstados);

        // ===== 4. Grid =====
        var cardGrid = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Tema.Papel,
            Margin = Padding.Empty
        };
        Tema.EstilizarTarjeta(cardGrid);

        _grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            AutoGenerateColumns = false,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AllowUserToResizeRows = false,
            RowHeadersVisible = false,
            BackgroundColor = Tema.Papel,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            MultiSelect = true,
            BorderStyle = BorderStyle.None
        };

        AgregarColumna("Fecha", "FECHA", 88, formatoFecha: true);
        AgregarColumna("SerieFolio", "SERIE/FOLIO", 88);
        AgregarColumna("Uuid", "UUID", 235);
        AgregarColumna("Tipo", "TIPO", 65);
        AgregarColumna("RfcEmisor", "RFC EMISOR", 105);
        AgregarColumna("NombreEmisor", "EMISOR", 155);
        AgregarColumna("RfcReceptor", "RFC RECEPTOR", 105);
        AgregarColumna("Total", "TOTAL", 90, alinearDerecha: true);
        AgregarColumna("Referencia", "REFERENCIA", 88);
        AgregarColumna("Observacion", "OBSERVACIÓN", 115);
        AgregarColumna("Estado", "ESTADO", 100);
        AgregarColumna("Asiento", "ASIENTO", 135);
        AgregarColumna("Exportacion", "TXT", 130);
        AgregarColumna("Metadatos", "METADATOS", 115);
        AgregarColumna("Detalle", "DETALLE", 240, rellenar: true);

        Tema.EstilizarGrid(_grid);
        _grid.DataBindingComplete += (_, _) => AplicarEstilosFilas();
        _grid.CellFormatting += FormatearEstado;
        _grid.CellDoubleClick += (_, e) => MostrarDetalle(e.RowIndex);
        cardGrid.Controls.Add(_grid);

        root.Controls.Add(cabecera, 0, 0);
        root.Controls.Add(acciones, 0, 1);
        root.Controls.Add(pnlResumen, 0, 2);
        root.Controls.Add(cardGrid, 0, 3);

        Controls.Add(root);
        Tema.Aplicar(this);

        Tema.CambioModo += AplicarTema;
        Disposed += (_, _) => Tema.CambioModo -= AplicarTema;

        VisibleChanged += async (_, _) =>
        {
            if (Visible && !_empresasCargadas) await CargarEmpresasAsync();
        };

        ActualizarContexto();
    }

    // -----------------------------------------------------------------------
    // Empresas del ADD
    // -----------------------------------------------------------------------

    private async Task CargarEmpresasAsync(bool forzar = false)
    {
        if (_ocupado) return;
        if (_empresasCargadas && !forzar) return;
        if (AddMetadataService.RutaScript == null)
        {
            Mensaje("No se encontró tools\\ActualizarMetadatosADD.ps1 junto a la aplicación.", true);
            return;
        }

        SetOcupado(true, "Consultando las empresas del ADD…");
        try
        {
            var lista = await AddMetadataService.ListarEmpresasAsync();
            if (IsDisposed) return;

            _empresas.Clear();
            _empresas.AddRange(lista);

            _cmbEmpresa.BeginUpdate();
            _cmbEmpresa.Items.Clear();
            foreach (var empresa in _empresas) _cmbEmpresa.Items.Add(empresa);

            string guardada = DbService.ObtenerConfig(ClaveEmpresa, "");
            int indice = _empresas.FindIndex(e => e.Guid.Equals(guardada, StringComparison.OrdinalIgnoreCase));

            if (indice < 0)
            {
                string rfc = (SesionCliente.Actual?.Rfc ?? "").Trim();
                if (rfc.Length > 0)
                    indice = _empresas.FindIndex(e => e.Rfc.Trim().Equals(rfc, StringComparison.OrdinalIgnoreCase));
            }

            if (indice < 0 && _empresas.Count > 0) indice = 0;
            if (indice >= 0) _cmbEmpresa.SelectedIndex = indice;
            _cmbEmpresa.EndUpdate();

            _empresasCargadas = true;
            ActualizarContexto();

            if (_empresas.Count == 0)
                Mensaje("El ADD no reportó empresas con documentos.", true);
            else
                Mensaje($"Empresas con documentos en el ADD: {_empresas.Count}. Elige una y pulsa «Analizar ahora».", false);
        }
        catch (Exception ex)
        {
            if (IsDisposed) return;
            Mensaje(ex.Message, true);
            if (forzar)
                MessageBox.Show(this, ex.Message, "Control de contabilización",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        finally
        {
            if (!IsDisposed) SetOcupado(false);
        }
    }

    private void GuardarEmpresaElegida()
    {
        if (_cmbEmpresa.SelectedItem is not AddEmpresa empresa) return;
        try { DbService.GuardarConfig(ClaveEmpresa, empresa.Guid); } catch { }

        // El grid no debe seguir mostrando el análisis de otra empresa.
        if (_empresaAnalizadaGuid.Length > 0 &&
            !empresa.Guid.Equals(_empresaAnalizadaGuid, StringComparison.OrdinalIgnoreCase))
        {
            _empresaAnalizadaGuid = "";
            _documentos = Array.Empty<AddDocumento>();
            _filas = new List<FilaControlContabilizacion>();
            _grid.DataSource = null;
            _lblResumen.Text = "Sin analizar";
            Mensaje("Empresa cambiada. Pulsa «Analizar ahora» para actualizar el control.", false);
        }

        ActualizarContexto();
    }

    private void ActualizarContexto()
    {
        string cliente = SesionCliente.Actual is { } c
            ? $"{c.Nombre} · {c.Rfc}"
            : "sin cliente activo";

        string add = _cmbEmpresa.SelectedItem is AddEmpresa e
            ? $"ADD: {e.Nombre} · {e.Rfc}"
            : "ADD: elige una empresa";

        _lblContexto.Text = $"Cliente local: {cliente}   |   {add}";
    }

    // -----------------------------------------------------------------------
    // Análisis
    // -----------------------------------------------------------------------

    private async Task AnalizarAsync()
    {
        if (_ocupado) return;

        if (_cmbEmpresa.SelectedItem is not AddEmpresa empresa)
        {
            Mensaje("Selecciona primero la empresa del ADD.", true);
            return;
        }

        if (_dtpDesde.Value.Date > _dtpHasta.Value.Date)
        {
            Mensaje("La fecha «Desde» no puede ser mayor que «Hasta».", true);
            return;
        }

        if (AddMetadataService.RutaScript == null)
        {
            Mensaje("No se encontró tools\\ActualizarMetadatosADD.ps1 junto a la aplicación.", true);
            return;
        }

        SetOcupado(true, "Leyendo los documentos del ADD. En empresas grandes puede tardar varios minutos…");
        try
        {
            var listado = await AddMetadataService.ListarDocumentosAsync(
                empresa.Guid,
                _dtpDesde.Value.Date,
                _dtpHasta.Value.Date,
                maxDocumentos: 3000,
                tiempoMaxSeg: 180);

            if (IsDisposed) return;

            var filas = await Task.Run(() => ControlContabilizacionService.Analizar(listado.Documentos));
            if (IsDisposed) return;

            _documentos = listado.Documentos;
            _filas = filas;
            _empresaAnalizadaGuid = empresa.Guid;
            RefrescarVista();

            bool aviso = listado.Truncado || listado.Incompleto;
            string extra = listado.Truncado
                ? " Se alcanzó el límite de 3000 documentos: reduce el periodo para ver el resto."
                : listado.Incompleto
                    ? " El ADD no terminó de recorrer el periodo: reduce el rango de fechas."
                    : "";
            if (!string.IsNullOrWhiteSpace(listado.Mensaje)) extra += " " + listado.Mensaje;

            Mensaje($"Analizados {_documentos.Count} documento(s) de {empresa.Nombre}.{extra}", aviso);
        }
        catch (Exception ex)
        {
            if (IsDisposed) return;
            Mensaje(ex.Message, true);
            MessageBox.Show(this, ex.Message, "Control de contabilización",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        finally
        {
            if (!IsDisposed) SetOcupado(false);
        }
    }

    private void RecalcularEstados()
    {
        if (_documentos.Count == 0)
        {
            Mensaje("Primero analiza un periodo del ADD.", true);
            return;
        }

        _filas = ControlContabilizacionService.Analizar(_documentos);
        RefrescarVista();
        Mensaje("Estado recalculado con los asientos y exportaciones actuales de esta app.", false);
    }

    // -----------------------------------------------------------------------
    // Filtro y presentación
    // -----------------------------------------------------------------------

    private void RefrescarVista()
    {
        if (_grid.Columns.Count == 0) return;

        var vista = _filas.AsEnumerable();

        vista = _cmbEstado.SelectedIndex switch
        {
            1 => vista.Where(f => f.Estado is ControlContabilizacionService.EstadoPendiente
                                  or ControlContabilizacionService.EstadoSinUuid),
            2 => vista.Where(f => f.Estado == ControlContabilizacionService.EstadoExportado),
            3 => vista.Where(f => f.Estado == ControlContabilizacionService.EstadoContabilizado),
            4 => vista.Where(f => f.Duplicado),
            5 => vista.Where(f => f.Estado == ControlContabilizacionService.EstadoSinUuid),
            _ => vista
        };

        string texto = _txtBuscar.Text.Trim();
        if (texto.Length > 0)
        {
            vista = vista.Where(f => Coincide(f, texto));
        }

        var lista = vista.ToList();
        _grid.DataSource = lista;
        AplicarEstilosFilas();

        int pendientes = _filas.Count(f => f.Estado is ControlContabilizacionService.EstadoPendiente
                                             or ControlContabilizacionService.EstadoSinUuid);
        int exportados = _filas.Count(f => f.Estado == ControlContabilizacionService.EstadoExportado);
        int contabilizados = _filas.Count(f => f.Estado == ControlContabilizacionService.EstadoContabilizado);
        int duplicados = _filas.Count(f => f.Duplicado);
        int sinMetadatos = _filas.Count(f => !f.MetadatosCompletos);

        string resumen = _filas.Count == 0
            ? (_empresaAnalizadaGuid.Length > 0 ? "0 documentos en el periodo" : "Sin analizar")
            : $"{_filas.Count} documentos · {pendientes} pendientes · {exportados} exportados · " +
              $"{contabilizados} contabilizados · {duplicados} duplicados · {sinMetadatos} sin metadatos completos";

        if (_filas.Count > 0 && lista.Count != _filas.Count)
            resumen += $" · mostrando {lista.Count}";

        _lblResumen.Text = resumen;
    }

    private static bool Coincide(FilaControlContabilizacion f, string texto)
    {
        return f.Uuid.Contains(texto, StringComparison.OrdinalIgnoreCase)
               || f.SerieFolio.Contains(texto, StringComparison.OrdinalIgnoreCase)
               || f.RfcEmisor.Contains(texto, StringComparison.OrdinalIgnoreCase)
               || f.NombreEmisor.Contains(texto, StringComparison.OrdinalIgnoreCase)
               || f.RfcReceptor.Contains(texto, StringComparison.OrdinalIgnoreCase)
               || f.NombreReceptor.Contains(texto, StringComparison.OrdinalIgnoreCase)
               || f.Referencia.Contains(texto, StringComparison.OrdinalIgnoreCase)
               || f.Observacion.Contains(texto, StringComparison.OrdinalIgnoreCase);
    }

    private void AplicarEstilosFilas()
    {
        foreach (DataGridViewRow row in _grid.Rows)
        {
            if (row.DataBoundItem is not FilaControlContabilizacion fila) continue;

            bool pendiente = fila.Estado is ControlContabilizacionService.EstadoPendiente
                                  or ControlContabilizacionService.EstadoSinUuid;

            Color color = fila.Duplicado
                ? Color.DarkOrange
                : pendiente
                    ? Tema.Tinta
                    : fila.Estado == ControlContabilizacionService.EstadoContabilizado
                        ? Tema.Apagado
                        : Tema.Texto;

            row.DefaultCellStyle.ForeColor = color;
            row.DefaultCellStyle.Font = fila.Duplicado || pendiente ? Tema.FB(8.5F) : Tema.F(8.5F);
        }
    }

    private void FormatearEstado(object? sender, DataGridViewCellFormattingEventArgs e)
    {
        if (e.RowIndex < 0 || e.ColumnIndex < 0) return;
        if (_grid.Columns[e.ColumnIndex].Name != "Estado") return;
        if (_grid.Rows[e.RowIndex].DataBoundItem is not FilaControlContabilizacion fila) return;

        e.CellStyle ??= new DataGridViewCellStyle();
        e.CellStyle.Font = Tema.FB(8.5F);
        e.CellStyle.ForeColor = fila.Estado == ControlContabilizacionService.EstadoContabilizado
            ? Tema.Apagado
            : fila.Estado == ControlContabilizacionService.EstadoExportado
                ? Tema.Texto
                : Tema.Tinta;
    }

    private void MostrarDetalle(int rowIndex)
    {
        if (rowIndex < 0 || rowIndex >= _grid.Rows.Count) return;
        if (_grid.Rows[rowIndex].DataBoundItem is not FilaControlContabilizacion f) return;

        var sb = new StringBuilder();
        sb.AppendLine($"UUID: {f.Uuid}");
        if (f.GuidDocument.Length > 0) sb.AppendLine($"GuidDocument: {f.GuidDocument}");
        sb.AppendLine($"Fecha: {f.FechaTexto}");
        sb.AppendLine($"Serie/Folio: {(f.SerieFolio.Length > 0 ? f.SerieFolio : "—")}");
        sb.AppendLine($"Tipo: {f.Tipo}");
        sb.AppendLine($"Emisor: {f.RfcEmisor} · {f.NombreEmisor}");
        sb.AppendLine($"Receptor: {f.RfcReceptor} · {f.NombreReceptor}");
        sb.AppendLine($"Total: {f.Total}");
        sb.AppendLine($"Referencia: {(f.Referencia.Length > 0 ? f.Referencia : "—")}");
        sb.AppendLine($"Observación: {(f.Observacion.Length > 0 ? f.Observacion : "—")}");
        sb.AppendLine();
        sb.AppendLine($"Estado: {f.Estado}");
        sb.AppendLine($"Asiento: {(f.Asiento.Length > 0 ? f.Asiento : "—")}");
        sb.AppendLine($"Exportación: {(f.Exportacion.Length > 0 ? f.Exportacion : "—")}");
        sb.AppendLine($"Veces en el ADD: {f.VecesEnAdd}");
        sb.AppendLine($"Detalle: {(f.Detalle.Length > 0 ? f.Detalle : "—")}");

        MessageBox.Show(this, sb.ToString(), "Detalle del comprobante",
            MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    // -----------------------------------------------------------------------
    // Exportación
    // -----------------------------------------------------------------------

    private void ExportarCsv()
    {
        var filas = _grid.Rows.Cast<DataGridViewRow>()
            .Select(r => r.DataBoundItem)
            .OfType<FilaControlContabilizacion>()
            .ToList();

        if (filas.Count == 0)
        {
            Mensaje("No hay filas para exportar. Analiza un periodo primero.", true);
            return;
        }

        string ruta;
        try { ruta = ConfiguracionRutas.NuevaRutaSalida("control_contabilizacion", ".csv"); }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.Message, "Carpeta de salida",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        using var escritor = new StreamWriter(ruta, false, new UTF8Encoding(true));
        escritor.WriteLine("Estado;Fecha;SerieFolio;UUID;Tipo;RFCEmisor;Emisor;RFCReceptor;Receptor;Total;" +
                           "Referencia;Observacion;Asiento;Exportacion;Metadatos;VecesEnAdd;VecesAsiento;" +
                           "VecesExportado;Detalle");

        foreach (var f in filas)
        {
            string[] campos =
            {
                f.Estado,
                f.Fecha?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) ?? f.FechaTexto,
                f.SerieFolio,
                f.Uuid,
                f.Tipo,
                f.RfcEmisor,
                f.NombreEmisor,
                f.RfcReceptor,
                f.NombreReceptor,
                f.Total,
                f.Referencia,
                f.Observacion,
                f.Asiento,
                f.Exportacion,
                f.Metadatos,
                f.VecesEnAdd.ToString(CultureInfo.InvariantCulture),
                f.VecesAsiento.ToString(CultureInfo.InvariantCulture),
                f.VecesExportado.ToString(CultureInfo.InvariantCulture),
                f.Detalle
            };
            escritor.WriteLine(CsvUtil.UnirPuntosYComa(campos));
        }

        Mensaje($"Reporte exportado en: {ruta}", false);
        MessageBox.Show(this, $"Control de contabilización exportado en:\n{ruta}",
            "Exportación completa", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    private void CopiarUuids()
    {
        var seleccionadas = _grid.SelectedRows.Cast<DataGridViewRow>()
            .Select(r => r.DataBoundItem)
            .OfType<FilaControlContabilizacion>()
            .ToList();

        if (seleccionadas.Count == 0)
        {
            seleccionadas = _grid.Rows.Cast<DataGridViewRow>()
                .Select(r => r.DataBoundItem)
                .OfType<FilaControlContabilizacion>()
                .ToList();
        }

        var uuids = seleccionadas
            .Select(f => f.Uuid)
            .Where(u => u.Length > 0)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToList();

        if (uuids.Count == 0)
        {
            Mensaje("No hay UUIDs para copiar.", true);
            return;
        }

        try
        {
            Clipboard.SetText(string.Join(Environment.NewLine, uuids));
            Mensaje($"Copiados {uuids.Count} UUID(s) al portapapeles.", false);
        }
        catch (Exception ex)
        {
            Mensaje("No se pudo copiar al portapapeles: " + ex.Message, true);
        }
    }

    // -----------------------------------------------------------------------
    // Utilidades de UI
    // -----------------------------------------------------------------------

    private void AgregarColumna(string propiedad, string titulo, int ancho,
        bool rellenar = false, bool alinearDerecha = false, bool formatoFecha = false)
    {
        var columna = new DataGridViewTextBoxColumn
        {
            DataPropertyName = propiedad,
            Name = propiedad,
            HeaderText = titulo,
            Width = ancho,
            ReadOnly = true,
            AutoSizeMode = rellenar
                ? DataGridViewAutoSizeColumnMode.Fill
                : DataGridViewAutoSizeColumnMode.None,
            MinimumWidth = rellenar ? 180 : 5
        };

        if (alinearDerecha)
            columna.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;

        if (formatoFecha)
        {
            columna.DefaultCellStyle.Format = "dd/MM/yyyy";
            columna.DefaultCellStyle.NullValue = "";
        }

        _grid.Columns.Add(columna);
    }

    private static DateTimePicker CrearFecha(DateTime valor) => new()
    {
        Format = DateTimePickerFormat.Custom,
        CustomFormat = "dd/MM/yyyy",
        Value = valor,
        Dock = DockStyle.Fill
    };

    private static Label CrearEtiqueta(string texto) => new()
    {
        Text = texto,
        Font = Tema.FB(8F),
        ForeColor = Tema.Apagado,
        AutoSize = true,
        Dock = DockStyle.Fill,
        TextAlign = ContentAlignment.BottomLeft
    };

    private static Button CrearBoton(string texto, bool primario)
    {
        var boton = new Button { Text = texto, AutoSize = true, Height = 32 };
        Tema.EstilizarBoton(boton, primario);
        return boton;
    }

    private void SetOcupado(bool ocupado, string? mensaje = null)
    {
        _ocupado = ocupado;
        Cursor = ocupado ? Cursors.WaitCursor : Cursors.Default;

        foreach (var control in new Control[]
                 {
                     _cmbEmpresa, _btnRecargar, _btnAnalizar, _dtpDesde, _dtpHasta,
                     _txtBuscar, _cmbEstado, _btnRecalcular, _btnCsv, _btnCopiar
                 })
            control.Enabled = !ocupado;

        if (mensaje != null) Mensaje(mensaje, false);
    }

    private void Mensaje(string texto, bool problema)
    {
        _lblMensaje.Text = texto;
        _lblMensaje.ForeColor = problema ? Tema.Tinta : Tema.Apagado;
        _lblMensaje.Font = problema ? Tema.FB(8.5F) : Tema.F(8.5F);
    }

    private void AplicarTema()
    {
        BackColor = Tema.Superficie;
        Tema.Aplicar(this);
        AplicarEstilosFilas();
    }
}
