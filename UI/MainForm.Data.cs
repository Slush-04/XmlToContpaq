using System.Data;
using System.Diagnostics;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;

namespace XmlToContpaqi;

public sealed partial class MainForm
{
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


}
