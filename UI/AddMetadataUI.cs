using System.Data;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace XmlToContpaqi;

/// <summary>
/// Captura automatica de Referencia (ReferenceApp) y Observaciones (NotesApp)
/// de los XML ya cargados en el ADD de CONTPAQi.
///
/// Requiere elegir la empresa (indice) del ADD. Si un UUID no existe en esa
/// empresa se reporta como NO ENCONTRADO; no se busca en otras.
/// </summary>
public sealed class PaginaAddMetadata : TabPage
{
    private static readonly Regex PatronUuid = new(
        "[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}",
        RegexOptions.Compiled);

    private readonly Func<IReadOnlyList<CfdiInfo>>? _proveedorXmls;

    private ComboBox _cmbEmpresa = null!;
    private TextBox _txtReferencia = null!;
    private DataGridView _grid = null!;
    private DataTable _dt = null!;
    private Label _lblEmpresaInfo = null!;
    private Label _lblEstado = null!;

    private Button _btnRecargar = null!;
    private Button _btnImportar = null!;
    private Button _btnXmls = null!;
    private Button _btnAgregar = null!;
    private Button _btnQuitar = null!;
    private Button _btnCarpeta = null!;
    private Button _btnConsultar = null!;
    private Button _btnProvision = null!;
    private Button _btnTransferencia = null!;

    private readonly List<AddEmpresa> _empresas = new();
    private bool _empresasCargadas;
    private bool _ocupado;

    public PaginaAddMetadata(Func<IReadOnlyList<CfdiInfo>>? proveedorXmls = null)
    {
        _proveedorXmls = proveedorXmls;

        Text = "Metadatos ADD";
        BackColor = Tema.Superficie;
        Padding = new Padding(24);

        _dt = new DataTable();
        _dt.Columns.Add("Uuid");
        _dt.Columns.Add("SerieFolio");
        _dt.Columns.Add("Referencia");
        _dt.Columns.Add("RefActual");
        _dt.Columns.Add("ObsActual");
        _dt.Columns.Add("Estatus");
        _dt.Columns.Add("Resultado");
        _dt.Columns.Add("Mensaje");

        var pnlTop = new Panel
        {
            Dock = DockStyle.Top,
            Height = 124,
            BackColor = Tema.Papel,
            Padding = new Padding(16, 10, 16, 10)
        };
        Tema.EstilizarTarjeta(pnlTop);

        // --- Fila 1: empresa del ADD ---
        var lblEmpresa = new Label
        {
            Text = "EMPRESA DEL ADD (índice)",
            Location = new Point(18, 10),
            AutoSize = true,
            Font = Tema.FB(8F),
            ForeColor = Tema.Apagado
        };

        _cmbEmpresa = new ComboBox
        {
            Location = new Point(18, 28),
            Width = 520,
            DropDownStyle = ComboBoxStyle.DropDownList
        };
        _cmbEmpresa.SelectedIndexChanged += (_, _) => GuardarEmpresaElegida();

        _btnRecargar = CrearBoton("Recargar empresas", 150);
        _btnRecargar.Location = new Point(548, 27);
        _btnRecargar.Click += async (_, _) => await CargarEmpresasAsync(forzar: true);

        _lblEmpresaInfo = new Label
        {
            Location = new Point(710, 32),
            AutoSize = true,
            Font = Tema.F(8.5F),
            ForeColor = Tema.Apagado
        };

        // --- Fila 2: referencia e importacion ---
        var lblRef = new Label
        {
            Text = "REFERENCIA",
            Location = new Point(18, 66),
            AutoSize = true,
            Font = Tema.FB(8F),
            ForeColor = Tema.Apagado
        };

        _txtReferencia = new TextBox
        {
            Location = new Point(18, 84),
            Width = 78,
            Text = AddMetadataService.ReferenciaPorDefecto
        };

        _btnImportar = CrearBoton("Importar CSV/TXT", 126);
        _btnImportar.Location = new Point(106, 83);
        _btnImportar.Click += (_, _) => ImportarArchivo();

        _btnXmls = CrearBoton("Usar XMLs cargados", 142);
        _btnXmls.Location = new Point(240, 83);
        _btnXmls.Click += (_, _) => UsarXmlsCargados();

        _btnAgregar = CrearBoton("Agregar UUID", 108);
        _btnAgregar.Location = new Point(390, 83);
        _btnAgregar.Click += (_, _) => AgregarUuidManual();

        _btnQuitar = CrearBoton("Quitar", 72);
        _btnQuitar.Location = new Point(506, 83);
        _btnQuitar.Click += (_, _) => QuitarSeleccionados();

        _btnCarpeta = CrearBoton("Carpeta XML...", 124);
        _btnCarpeta.Location = new Point(586, 83);
        _btnCarpeta.Click += async (_, _) => await CargarCarpetaXmlAsync();

        pnlTop.Controls.Add(lblEmpresa);
        pnlTop.Controls.Add(_cmbEmpresa);
        pnlTop.Controls.Add(_btnRecargar);
        pnlTop.Controls.Add(_lblEmpresaInfo);
        pnlTop.Controls.Add(lblRef);
        pnlTop.Controls.Add(_txtReferencia);
        pnlTop.Controls.Add(_btnImportar);
        pnlTop.Controls.Add(_btnXmls);
        pnlTop.Controls.Add(_btnAgregar);
        pnlTop.Controls.Add(_btnQuitar);
        pnlTop.Controls.Add(_btnCarpeta);

        // --- Grid ---
        var cardGrid = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Tema.Papel,
            Margin = new Padding(0, 10, 0, 0)
        };
        Tema.EstilizarTarjeta(cardGrid);

        _grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            AutoGenerateColumns = false,
            BackgroundColor = Tema.Papel,
            RowHeadersVisible = false,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            MultiSelect = true
        };

        AgregarColumna("Uuid", "UUID", 250, true);
        AgregarColumna("SerieFolio", "Serie/Folio", 85, true);
        AgregarColumna("Referencia", "Referencia", 85, false);
        AgregarColumna("RefActual", "Ref. actual", 85, true);
        AgregarColumna("ObsActual", "Observación actual", 130, true);
        AgregarColumna("Estatus", "Estatus", 85, true);
        AgregarColumna("Resultado", "Resultado", 100, true);
        AgregarColumna("Mensaje", "Detalle", 120, true);
        _grid.Columns["Mensaje"]!.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
        _grid.DataSource = _dt;

        // El detalle puede quedar recortado; mostrarlo completo al pasar el mouse.
        _grid.CellToolTipTextNeeded += (_, e) =>
        {
            if (e.RowIndex >= 0 && e.ColumnIndex >= 0 &&
                _grid.Columns[e.ColumnIndex].Name == "Mensaje")
                e.ToolTipText = _grid.Rows[e.RowIndex].Cells[e.ColumnIndex].Value?.ToString() ?? "";
        };

        cardGrid.Controls.Add(_grid);

        // --- Barra de acciones ---
        var pnlAcciones = new TableLayoutPanel
        {
            Dock = DockStyle.Bottom,
            Height = 58,
            ColumnCount = 2,
            RowCount = 1,
            BackColor = Tema.Superficie,
            Padding = new Padding(0, 12, 0, 0)
        };
        pnlAcciones.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
        pnlAcciones.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

        _lblEstado = new Label
        {
            Dock = DockStyle.Fill,
            Text = "Elige la empresa del ADD para comenzar.",
            TextAlign = ContentAlignment.MiddleLeft,
            Font = Tema.F(8.5F),
            ForeColor = Tema.Apagado,
            AutoEllipsis = true
        };

        var flujoAcciones = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            BackColor = Tema.Superficie
        };

        _btnConsultar = CrearBoton("Consultar estado", 130);
        _btnConsultar.Click += async (_, _) => await EjecutarAsync(transferencia: false, soloLectura: true);

        _btnProvision = CrearBoton("Aplicar PROVISION", 142);
        _btnProvision.Click += async (_, _) => await EjecutarAsync(transferencia: false, soloLectura: false);

        _btnTransferencia = CrearBoton("Aplicar TRANSFERENCIA", 166);
        _btnTransferencia.Click += async (_, _) => await EjecutarAsync(transferencia: true, soloLectura: false);

        flujoAcciones.Controls.Add(_btnConsultar);
        flujoAcciones.Controls.Add(_btnProvision);
        flujoAcciones.Controls.Add(_btnTransferencia);

        pnlAcciones.Controls.Add(_lblEstado, 0, 0);
        pnlAcciones.Controls.Add(flujoAcciones, 1, 0);

        Controls.Add(cardGrid);
        Controls.Add(pnlAcciones);
        Controls.Add(pnlTop);

        Tema.Aplicar(this);

        VisibleChanged += async (_, _) =>
        {
            if (Visible && !_empresasCargadas) await CargarEmpresasAsync();
        };
    }

    // -----------------------------------------------------------------------
    // Precarga desde otra pantalla (vista previa de pólizas)
    // -----------------------------------------------------------------------

    /// <summary>
    /// Reemplaza el contenido del grid con los UUIDs indicados. Conserva la empresa
    /// del ADD ya elegida. Devuelve cuantos UUIDs quedaron cargados.
    /// </summary>
    public int Precargar(IReadOnlyList<AddTrabajo> trabajos, string? origen = null)
    {
        if (trabajos == null || trabajos.Count == 0) return 0;

        _dt.Rows.Clear();

        int agregados = 0;
        foreach (var t in trabajos)
            if (AgregarUuid(t.Uuid, t.SerieFolio, t.Referencia))
                agregados++;

        string etiqueta = string.IsNullOrWhiteSpace(origen) ? "" : $" de {origen}";
        Estado($"Precargados {agregados} UUID(s){etiqueta}. En el grid: {_dt.Rows.Count}.",
            agregados == 0);

        return agregados;
    }

    // -----------------------------------------------------------------------
    // Carga de empresas
    // -----------------------------------------------------------------------

    private async Task CargarEmpresasAsync(bool forzar = false)
    {
        if (_ocupado) return;
        if (_empresasCargadas && !forzar) return;
        if (AddMetadataService.RutaScript == null)
        {
            Estado("No se encontró tools\\ActualizarMetadatosADD.ps1 junto a la aplicación.", true);
            return;
        }

        SetOcupado(true, "Consultando las empresas del ADD...");
        try
        {
            var lista = await AddMetadataService.ListarEmpresasAsync();
            if (IsDisposed) return;

            _empresas.Clear();
            _empresas.AddRange(lista);

            _cmbEmpresa.BeginUpdate();
            _cmbEmpresa.Items.Clear();
            foreach (var e in _empresas) _cmbEmpresa.Items.Add(e);

            string guardada = DbService.ObtenerConfig("add_empresa_guid", "");
            int idx = _empresas.FindIndex(e => e.Guid.Equals(guardada, StringComparison.OrdinalIgnoreCase));
            if (idx < 0 && _empresas.Count > 0) idx = 0;
            if (idx >= 0) _cmbEmpresa.SelectedIndex = idx;
            _cmbEmpresa.EndUpdate();

            _empresasCargadas = true;

            if (_empresas.Count == 0)
                Estado("El ADD no reportó empresas con documentos.", true);
            else
                Estado($"Empresas con documentos: {_empresas.Count}.", false);
        }
        catch (Exception ex)
        {
            if (IsDisposed) return;
            Estado(ex.Message, true);
            if (forzar)
                MessageBox.Show(this, ex.Message, "Metadatos ADD", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        finally
        {
            if (!IsDisposed) SetOcupado(false);
        }
    }

    private void GuardarEmpresaElegida()
    {
        if (_cmbEmpresa.SelectedItem is not AddEmpresa e) return;

        try { DbService.GuardarConfig("add_empresa_guid", e.Guid); } catch { }
        _lblEmpresaInfo.Text = $"GUID: {e.Guid}";
    }

    // -----------------------------------------------------------------------
    // Captura de UUIDs
    // -----------------------------------------------------------------------

    private void ImportarArchivo()
    {
        using var dlg = new OpenFileDialog
        {
            Title = "Importar UUIDs",
            Filter = "UUIDs (*.csv;*.txt)|*.csv;*.txt|Todos los archivos (*.*)|*.*"
        };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;

        try
        {
            var filas = LeerArchivoUuids(dlg.FileName);
            int agregados = 0;
            foreach (var (uuid, referencia) in filas)
                if (AgregarUuid(uuid, "", referencia)) agregados++;

            Estado($"Importados {agregados} UUID(s) de {Path.GetFileName(dlg.FileName)}. " +
                   $"En el grid: {_dt.Rows.Count}.", agregados == 0);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "No se pudo leer el archivo:\n\n" + ex.Message,
                "Metadatos ADD", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private void UsarXmlsCargados()
    {
        var xmls = _proveedorXmls?.Invoke() ?? Array.Empty<CfdiInfo>();
        if (xmls.Count == 0)
        {
            MessageBox.Show(this, "No hay XMLs indexados. Escanea la carpeta de XMLs primero.",
                "Metadatos ADD", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        int agregados = 0;
        foreach (var x in xmls)
            if (AgregarUuid(x.Uuid, x.SerieFolio, "")) agregados++;

        Estado($"Agregados {agregados} UUID(s) desde los XMLs. En el grid: {_dt.Rows.Count}.",
            agregados == 0);
    }

    private async Task CargarCarpetaXmlAsync()
    {
        using var dlg = new FolderBrowserDialog
        {
            Description = "Carpeta con los XML ya cargados en el ADD",
            UseDescriptionForTitle = true
        };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;

        SetOcupado(true, "Escaneando XMLs...");
        try
        {
            string carpeta = dlg.SelectedPath;
            var escaneo = await Task.Run(() => AppService.EscanearXmls(carpeta, true));
            if (IsDisposed) return;

            int agregados = 0;
            foreach (var info in escaneo.Indice.Values)
                if (AgregarUuid(info.Uuid, info.SerieFolio, "")) agregados++;

            Estado($"Agregados {agregados} UUID(s) de {escaneo.Indice.Count} XML(s). " +
                   $"En el grid: {_dt.Rows.Count}.", agregados == 0);
        }
        catch (Exception ex)
        {
            if (!IsDisposed)
                MessageBox.Show(this, "No se pudo escanear la carpeta:\n\n" + ex.Message,
                    "Metadatos ADD", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        finally
        {
            if (!IsDisposed) SetOcupado(false);
        }
    }

    private void AgregarUuidManual()
    {
        string texto = Microsoft.VisualBasic.Interaction.InputBox(
            "Pega uno o varios UUID (separados por coma, espacio o salto de línea):",
            "Agregar UUID", "");
        if (string.IsNullOrWhiteSpace(texto)) return;

        int agregados = 0;
        foreach (var parte in texto.Split(new[] { ',', ';', ' ', '\t', '\r', '\n' },
                     StringSplitOptions.RemoveEmptyEntries))
            if (AgregarUuid(parte, "", "")) agregados++;

        if (agregados == 0 && texto.Trim().Length > 0)
            MessageBox.Show(this, "No se encontró ningún UUID válido en el texto.",
                "Metadatos ADD", MessageBoxButtons.OK, MessageBoxIcon.Information);

        Estado($"Agregados {agregados} UUID(s). En el grid: {_dt.Rows.Count}.", agregados == 0);
    }

    private void QuitarSeleccionados()
    {
        if (_grid.SelectedRows.Count == 0) return;

        var uuids = _grid.SelectedRows
            .Cast<DataGridViewRow>()
            .Select(r => r.Cells["Uuid"].Value?.ToString() ?? "")
            .Where(u => u.Length > 0)
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        foreach (DataRow r in _dt.Rows.Cast<DataRow>().ToList())
            if (uuids.Contains((r["Uuid"]?.ToString() ?? "").Trim()))
                r.Delete();

        Estado($"En el grid: {_dt.Rows.Count}.", false);
    }

    private bool AgregarUuid(string uuid, string serieFolio, string referencia)
    {
        string? limpio = NormalizarUuid(uuid);
        if (limpio == null) return false;

        string refFinal = string.IsNullOrWhiteSpace(referencia)
            ? (string.IsNullOrWhiteSpace(_txtReferencia.Text)
                ? AddMetadataService.ReferenciaPorDefecto
                : _txtReferencia.Text.Trim())
            : referencia.Trim();

        foreach (DataRow existente in _dt.Rows)
        {
            if ((existente["Uuid"]?.ToString() ?? "").Equals(limpio, StringComparison.OrdinalIgnoreCase))
            {
                if (!string.IsNullOrWhiteSpace(serieFolio) &&
                    string.IsNullOrWhiteSpace(existente["SerieFolio"]?.ToString()))
                    existente["SerieFolio"] = serieFolio;

                if (!string.IsNullOrWhiteSpace(referencia))
                    existente["Referencia"] = refFinal;

                return false;
            }
        }

        _dt.Rows.Add(limpio, serieFolio, refFinal, "", "", "", "", "");
        return true;
    }

    // -----------------------------------------------------------------------
    // Consulta / escritura
    // -----------------------------------------------------------------------

    private async Task EjecutarAsync(bool transferencia, bool soloLectura)
    {
        if (_ocupado) return;

        if (_cmbEmpresa.SelectedItem is not AddEmpresa empresa)
        {
            MessageBox.Show(this, "Selecciona primero la empresa del ADD.",
                "Metadatos ADD", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        _grid.EndEdit();

        var trabajos = LeerTrabajos();
        if (trabajos.Count == 0)
        {
            MessageBox.Show(this, "Agrega al menos un UUID válido al grid.",
                "Metadatos ADD", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        string observacion = transferencia
            ? AddMetadataService.ObservacionTransferencia
            : AddMetadataService.ObservacionProvision;

        string referencia = string.IsNullOrWhiteSpace(_txtReferencia.Text)
            ? AddMetadataService.ReferenciaPorDefecto
            : _txtReferencia.Text.Trim();

        if (!soloLectura)
        {
            string pregunta =
                $"Se escribirán {trabajos.Count} documento(s) en:\n\n" +
                $"  {empresa.Nombre}\n  {empresa.Guid}\n\n" +
                $"Referencia:  {referencia}\n" +
                $"Observación: {observacion}\n\n" +
                "¿Continuar?";

            if (MessageBox.Show(this, pregunta, "Metadatos ADD",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                return;
        }

        SetOcupado(true, soloLectura
            ? "Consultando el ADD..."
            : $"Escribiendo {observacion} en el ADD...");

        try
        {
            var resultados = await AddMetadataService.ProcesarAsync(
                trabajos, empresa.Guid, transferencia, soloLectura);
            if (IsDisposed) return;

            AplicarResultados(resultados);

            int problema = resultados.Count(r =>
                r.Estado is "ERROR" or "AMBIGUO" or "VERIFICAR");

            if (soloLectura)
            {
                Estado($"Consulta terminada: {resultados.Count} documento(s), " +
                       $"{problema} con problema.", problema > 0);
            }
            else
            {
                int ok = resultados.Count(r => r.Estado == "OK");
                Estado($"Listo: {ok} actualizado(s), {problema} con problema.", problema > 0);
            }
        }
        catch (Exception ex)
        {
            if (IsDisposed) return;
            Estado(ex.Message, true);
            MessageBox.Show(this, ex.Message, "Metadatos ADD",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        finally
        {
            if (!IsDisposed) SetOcupado(false);
        }
    }

    private List<AddTrabajo> LeerTrabajos()
    {
        string refDefecto = string.IsNullOrWhiteSpace(_txtReferencia.Text)
            ? AddMetadataService.ReferenciaPorDefecto
            : _txtReferencia.Text.Trim();

        var lista = new List<AddTrabajo>();

        foreach (DataRow r in _dt.Rows)
        {
            string uuid = (r["Uuid"]?.ToString() ?? "").Trim();
            if (uuid.Length == 0) continue;

            string? limpio = NormalizarUuid(uuid);
            if (limpio == null) continue;

            string referencia = (r["Referencia"]?.ToString() ?? "").Trim();
            if (referencia.Length == 0) referencia = refDefecto;

            lista.Add(new AddTrabajo
            {
                Uuid = limpio,
                SerieFolio = r["SerieFolio"]?.ToString() ?? "",
                Referencia = referencia
            });
        }

        return lista;
    }

    private void AplicarResultados(IReadOnlyList<AddResultado> resultados)
    {
        var porUuid = new Dictionary<string, AddResultado>(StringComparer.OrdinalIgnoreCase);
        foreach (var r in resultados)
            porUuid[r.Uuid.Trim()] = r;

        foreach (DataRow fila in _dt.Rows)
        {
            string uuid = (fila["Uuid"]?.ToString() ?? "").Trim();
            if (!porUuid.TryGetValue(uuid, out var res)) continue;

            // En el grid se muestra NO ENCONTRADO cuando el UUID no esta en la empresa.
            string estadoVisible = res.Estado == "ERROR" &&
                                   res.Mensaje.Contains("no encontrado", StringComparison.OrdinalIgnoreCase)
                ? "NO ENCONTRADO"
                : res.Estado;

            fila["Referencia"] = res.Referencia;
            fila["RefActual"] = res.ReferenciaLeida;
            fila["ObsActual"] = res.ObservacionLeida;
            fila["Estatus"] = res.Estatus;
            fila["Resultado"] = estadoVisible;
            fila["Mensaje"] = res.Mensaje;
        }

        foreach (DataGridViewRow row in _grid.Rows)
        {
            string estado = row.Cells["Resultado"].Value?.ToString() ?? "";
            bool problema = estado is "ERROR" or "AMBIGUO" or "VERIFICAR" or "NO ENCONTRADO";

            row.DefaultCellStyle.ForeColor = problema ? Tema.Tinta : Tema.Texto;
            row.DefaultCellStyle.Font = problema ? Tema.FB(8.5F) : Tema.F(8.5F);
        }
    }

    // -----------------------------------------------------------------------
    // Lectura de archivos de UUIDs
    // -----------------------------------------------------------------------

    private static List<(string Uuid, string Referencia)> LeerArchivoUuids(string ruta)
    {
        var resultado = new List<(string, string)>();

        string texto = File.ReadAllText(ruta);
        var lineas = texto.Replace("\r", "")
            .Split('\n')
            .Where(l => l.Trim().Length > 0)
            .ToList();
        if (lineas.Count == 0) return resultado;

        string primera = lineas[0].Trim();
        char delimitador = '\0';

        // Excel a veces antepone "sep=;".
        if (primera.StartsWith("sep=", StringComparison.OrdinalIgnoreCase) && primera.Length >= 5)
        {
            delimitador = primera[4];
            lineas.RemoveAt(0);
            if (lineas.Count == 0) return resultado;
            primera = lineas[0].Trim();
        }

        // Caso 1: lista simple, una linea por UUID.
        if (NormalizarUuid(primera) != null && primera.Length <= 45)
        {
            foreach (string linea in lineas)
            {
                string? uuid = NormalizarUuid(linea);
                if (uuid != null) resultado.Add((uuid, ""));
            }
            return resultado;
        }

        // Caso 2: CSV con encabezados. Detectar el delimitador.
        if (delimitador == '\0')
        {
            var conteo = new (char Delim, int Veces)[]
            {
                (';', primera.Count(c => c == ';')),
                (',', primera.Count(c => c == ',')),
                ('\t', primera.Count(c => c == '\t'))
            };
            delimitador = conteo.OrderByDescending(x => x.Veces).First().Delim;
            if (primera.Count(c => c == ';') == 0 &&
                primera.Count(c => c == ',') == 0 &&
                primera.Count(c => c == '\t') == 0)
                delimitador = ';';
        }

        var encabezados = SepararCsv(primera, delimitador);
        int iUuid = IndiceColumna(encabezados,
            "uuid", "foliofiscal", "folio fiscal", "uuidfiscal", "timbre", "cfdi");
        int iRef = IndiceColumna(encabezados, "referencia", "ref", "reference");

        if (iUuid < 0 && encabezados.Count == 1) iUuid = 0;
        if (iUuid < 0) return resultado;

        foreach (string linea in lineas.Skip(1))
        {
            var campos = SepararCsv(linea, delimitador);
            string? uuid = iUuid < campos.Count
                ? NormalizarUuid(campos[iUuid])
                : NormalizarUuid(linea);
            if (uuid == null) continue;

            string referencia = iRef >= 0 && iRef < campos.Count
                ? campos[iRef].Trim()
                : "";

            resultado.Add((uuid, referencia));
        }

        return resultado;
    }

    private static List<string> SepararCsv(string linea, char delimitador)
    {
        var campos = new List<string>();
        var actual = new StringBuilder();
        bool entreComillas = false;

        for (int i = 0; i < linea.Length; i++)
        {
            char c = linea[i];

            if (c == '"')
            {
                if (entreComillas && i + 1 < linea.Length && linea[i + 1] == '"')
                {
                    actual.Append('"');
                    i++;
                }
                else
                {
                    entreComillas = !entreComillas;
                }
            }
            else if (c == delimitador && !entreComillas)
            {
                campos.Add(actual.ToString());
                actual.Clear();
            }
            else
            {
                actual.Append(c);
            }
        }

        campos.Add(actual.ToString());
        return campos;
    }

    private static int IndiceColumna(IReadOnlyList<string> encabezados, params string[] nombres)
    {
        for (int i = 0; i < encabezados.Count; i++)
        {
            string actual = SinAcentos(encabezados[i]).Trim().ToLowerInvariant();
            foreach (string nombre in nombres)
                if (actual == SinAcentos(nombre).Trim().ToLowerInvariant())
                    return i;
        }
        return -1;
    }

    private static string SinAcentos(string texto)
    {
        if (string.IsNullOrEmpty(texto)) return "";
        string descompuesto = texto.Normalize(NormalizationForm.FormD);
        var sb = new StringBuilder(descompuesto.Length);

        foreach (char c in descompuesto)
            if (CharUnicodeInfo.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark)
                sb.Append(c);

        return sb.ToString().Normalize(NormalizationForm.FormC);
    }

    // -----------------------------------------------------------------------
    // Utilidades de UI
    // -----------------------------------------------------------------------

    private void AgregarColumna(string propiedad, string encabezado, int ancho, bool soloLectura)
    {
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            DataPropertyName = propiedad,
            HeaderText = encabezado,
            Name = propiedad,
            Width = ancho,
            ReadOnly = soloLectura
        });
    }

    private static Button CrearBoton(string texto, int ancho)
    {
        var btn = new Button
        {
            Text = texto,
            Width = ancho,
            Height = 30,
            BackColor = Tema.Papel,
            ForeColor = Tema.Tinta,
            FlatStyle = FlatStyle.Flat,
            Cursor = Cursors.Hand,
            Margin = new Padding(0, 0, 8, 0)
        };
        Tema.EstilizarBoton(btn, primario: false);
        return btn;
    }

    private void SetOcupado(bool ocupado, string? mensaje = null)
    {
        _ocupado = ocupado;
        Cursor = ocupado ? Cursors.WaitCursor : Cursors.Default;

        foreach (var b in new[]
                 {
                     _btnRecargar, _btnImportar, _btnXmls, _btnAgregar, _btnQuitar, _btnCarpeta,
                     _btnConsultar, _btnProvision, _btnTransferencia
                 })
            b.Enabled = !ocupado;

        if (mensaje != null) Estado(mensaje, false);
    }

    private void Estado(string texto, bool problema)
    {
        _lblEstado.Text = texto;
        _lblEstado.ForeColor = problema ? Tema.Tinta : Tema.Apagado;
        _lblEstado.Font = problema ? Tema.FB(8.5F) : Tema.F(8.5F);
    }

    private static string? NormalizarUuid(string texto)
    {
        if (string.IsNullOrWhiteSpace(texto)) return null;
        var m = PatronUuid.Match(texto);
        return m.Success ? m.Value.ToUpperInvariant() : null;
    }
}
