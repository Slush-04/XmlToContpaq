using System.Data;
using System.Diagnostics;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;

namespace XmlToContpaqi;

public sealed partial class MainForm
{
    private void FiltrarGridActual()
    {
        string busqueda = _txtSearch.Text.Trim();

        DataTable dtActual = _tabMain.SelectedIndex switch
        {
            0 => _dtXmls,
            1 => _dtPolizas,
            2 => _dtCuentas,
            3 => _dtReglas,
            _ => null!
        };

        if (dtActual == null) return;

        if (string.IsNullOrEmpty(busqueda))
        {
            dtActual.DefaultView.RowFilter = "";
            return;
        }

        // LIKE trata estos caracteres como patrones; una búsqueda debe ser literal.
        string q = string.Concat(busqueda.Select(c => c switch
        {
            '\'' => "''", '[' => "[[]", ']' => "[]]", '%' => "[%]", '*' => "[*]",
            _ => c.ToString()
        }));
        List<string> conds = new();
        foreach (DataColumn c in dtActual.Columns)
        {
            if (c.DataType == typeof(string))
                conds.Add($"[{c.ColumnName}] LIKE '%{q}%'");
        }
        dtActual.DefaultView.RowFilter = string.Join(" OR ", conds);
    }

    private void ActualizarComboReglas()
    {
        var dtR = new DataTable();
        dtR.Columns.Add("Valor", typeof(int));
        dtR.Columns.Add("Nombre", typeof(string));
        dtR.Rows.Add(0, " Auto (Por Conceptos)");
        foreach (var r in _reglas.OrderBy(x => x.Orden))
        {
            string nom = !string.IsNullOrWhiteSpace(r.Nombre) ? r.Nombre : r.Cuenta;
            dtR.Rows.Add(r.Id, $"{r.Id} · {nom}");
        }

        if (_gridPolizas.Columns["ReglaId"] is DataGridViewComboBoxColumn colRegla)
        {
            colRegla.DataSource = dtR;
            colRegla.DisplayMember = "Nombre";
            colRegla.ValueMember = "Valor";
        }
    }

    private void OnGridPolizasCellEndEdit(object? sender, DataGridViewCellEventArgs e)
    {
        if (e.RowIndex < 0 || _suspendido) return;

        var row = _gridPolizas.Rows[e.RowIndex];
        string colName = _gridPolizas.Columns[e.ColumnIndex].Name;

        if (colName == "SerieFolio")
        {
            string sf = (row.Cells["SerieFolio"].Value?.ToString() ?? "").Trim();
            if (!string.IsNullOrEmpty(sf) && _xmlIndice.TryGetValue(sf, out var info) && info != null)
            {
                int numConceptos = info.Conceptos.Count > 1 ? info.Conceptos.Count : 1;

                string fecha = !string.IsNullOrWhiteSpace(row.Cells["FechaOperacion"].Value?.ToString())
                    ? row.Cells["FechaOperacion"].Value.ToString()!
                    : DateTime.Today.ToString("dd/MM/yyyy");

                string folioPol = !string.IsNullOrWhiteSpace(row.Cells["FolioPol"].Value?.ToString())
                    ? row.Cells["FolioPol"].Value.ToString()!
                    : (_polizas.Count > 0 ? (_polizas.Max(p => int.TryParse(p.FolioPol, out var f) ? f : 0) + 1).ToString() : "1");

                // Asignar datos a la fila actual (Movimiento 1)
                row.Cells["ConceptoIdx"].Value = 0;
                row.Cells["FechaOperacion"].Value = fecha;
                row.Cells["FolioPol"].Value = folioPol;
                string desc1 = numConceptos > 1 ? info.Conceptos[0].Descripcion : info.Descripcion;
                row.Cells["ConceptoMov"].Value = desc1;
                row.Cells["SubTotal"].Value = (numConceptos > 1 ? info.Conceptos[0].Importe : info.SubTotal).ToString("N2");

                var rAuto1 = AppService.ResolverRegla(desc1, _reglas);
                if (rAuto1 != null)
                {
                    row.Cells["CtaIngreso"].Value = rAuto1.Cuenta;
                    row.Cells["Diario"].Value = rAuto1.Diario;
                    if (!string.IsNullOrWhiteSpace(rAuto1.ConceptoPoliza))
                        row.Cells["ConceptoPol"].Value = rAuto1.ConceptoPoliza;
                }

                if (numConceptos > 1)
                {
                    // Si el XML tiene más de 1 movimiento, verificar cuántas filas ya existen para este SerieFolio
                    int filasExistentesParaEsteSf = 0;
                    foreach (DataGridViewRow r in _gridPolizas.Rows)
                    {
                        if (!r.IsNewRow && (r.Cells["SerieFolio"].Value?.ToString() ?? "").Equals(sf, StringComparison.OrdinalIgnoreCase))
                            filasExistentesParaEsteSf++;
                    }

                    if (filasExistentesParaEsteSf < numConceptos)
                    {
                        // Commit de la fila actual antes de leer
                        _gridPolizas.EndEdit();
                        _polizas = LeerPolizas();

                        // Agregar las filas restantes para los demás conceptos (Movimiento 2, 3...)
                        var indicesPresentes = new HashSet<int>(
                            _polizas.Where(p => p.SerieFolio.Equals(sf, StringComparison.OrdinalIgnoreCase))
                                    .Select(p => p.ConceptoIdx)
                        );
                        indicesPresentes.Add(0);

                        for (int ci = 1; ci < numConceptos; ci++)
                        {
                            if (!indicesPresentes.Contains(ci))
                            {
                                string desc = info.Conceptos[ci].Descripcion;
                                var rAuto = AppService.ResolverRegla(desc, _reglas);
                                _polizas.Add(new PolizaRow
                                {
                                    SerieFolio = sf,
                                    ConceptoIdx = ci,
                                    FechaOperacion = fecha,
                                    FolioPol = folioPol,
                                    Diario = rAuto?.Diario ?? (row.Cells["Diario"].Value?.ToString() ?? ""),
                                    TipoPol = _tipoPolGlobal,
                                    ReglaId = 0,
                                    ConceptoPol = rAuto?.ConceptoPoliza ?? (row.Cells["ConceptoPol"].Value?.ToString() ?? ""),
                                    ConceptoMov = desc,
                                    CuentaIngreso = rAuto?.Cuenta ?? ""
                                });
                            }
                        }

                        // Ordenar y persistir
                        _polizas = _polizas
                            .OrderBy(p => int.TryParse(p.FolioPol, out var num) ? num : 999999)
                            .ThenBy(p => p.SerieFolio, StringComparer.OrdinalIgnoreCase)
                            .ThenBy(p => p.ConceptoIdx)
                            .ToList();

                        DbService.GuardarPolizasLote(_polizas);
                        PoblarGridPolizas();
                        RefrescarCalculadosYMetricas();
                        return;
                    }
                }
            }
        }
        else if (colName == "ReglaId")
        {
            int reglaId = 0;
            if (row.Cells["ReglaId"].Value != null && int.TryParse(row.Cells["ReglaId"].Value.ToString(), out int rid))
                reglaId = rid;

            string sf = row.Cells["SerieFolio"].Value?.ToString() ?? "";
            _xmlIndice.TryGetValue(sf, out var info);

            if (reglaId > 0)
            {
                var rSel = _reglas.FirstOrDefault(r => r.Id == reglaId);
                if (rSel != null)
                {
                    row.Cells["CtaIngreso"].Value = rSel.Cuenta;
                    row.Cells["Diario"].Value = rSel.Diario;
                    if (!string.IsNullOrWhiteSpace(rSel.ConceptoPoliza))
                        row.Cells["ConceptoPol"].Value = rSel.ConceptoPoliza;
                }
            }
            else
            {
                string conceptoFila = row.Cells["ConceptoMov"].Value?.ToString() ?? "";
                if (string.IsNullOrWhiteSpace(conceptoFila) && info != null)
                    conceptoFila = info.Descripcion;

                if (!string.IsNullOrWhiteSpace(conceptoFila))
                {
                    var rAuto = AppService.ResolverRegla(conceptoFila, _reglas);
                    if (rAuto != null)
                    {
                        row.Cells["CtaIngreso"].Value = rAuto.Cuenta;
                        row.Cells["Diario"].Value = rAuto.Diario;
                        row.Cells["ConceptoPol"].Value = rAuto.ConceptoPoliza;
                    }
                }
            }
        }
        else if (colName is "ConceptoPol" or "FechaOperacion")
        {
            // Sincronizar automáticamente filas que compartan el mismo Folio de Póliza
            string folioActual = (row.Cells["FolioPol"].Value?.ToString() ?? "").Trim();
            if (!string.IsNullOrEmpty(folioActual))
            {
                string nuevoValor = row.Cells[colName].Value?.ToString() ?? "";
                foreach (DataGridViewRow r in _gridPolizas.Rows)
                {
                    if (r.Index != e.RowIndex && (r.Cells["FolioPol"].Value?.ToString() ?? "").Trim() == folioActual)
                    {
                        r.Cells[colName].Value = nuevoValor;
                    }
                }
            }
        }

        GuardarTodoEnDb();
    }

    private void ConstruirMenuContextualGridPolizas()
    {
        var cms = new ContextMenuStrip { Font = Tema.F(9.5F) };

        var mnuRellenarAbajo = new ToolStripMenuItem(" Rellenar celda hacia abajo (Ctrl+D estilo Excel)");
        mnuRellenarAbajo.Click += (_, _) => AutoCompletarHaciaAbajo();

        var mnuFechaHoy = new ToolStripMenuItem(" Asignar fecha de HOY a todas las filas");
        mnuFechaHoy.Click += (_, _) => AsignarFechaATodas(DateTime.Today.ToString("dd/MM/yyyy"));

        var mnuFechaCelda = new ToolStripMenuItem(" Copiar esta Fecha a toda la columna");
        mnuFechaCelda.Click += (_, _) =>
        {
            if (_gridPolizas.CurrentRow != null)
            {
                string fecha = _gridPolizas.CurrentRow.Cells["FechaOperacion"].Value?.ToString() ?? "";
                if (!string.IsNullOrEmpty(fecha)) AsignarFechaATodas(fecha);
            }
        };

        var mnuRenumerar = new ToolStripMenuItem(" Renumerar Folios de Póliza consecutivamente (1, 2, 3...)");
        mnuRenumerar.Click += (_, _) => RenumerarFoliosConsecutivos();

        var sep1 = new ToolStripSeparator();

        var mnuAplicarReglaSel = new ToolStripMenuItem(" Aplicar Regla de esta celda a todas las filas seleccionadas");
        mnuAplicarReglaSel.Click += (_, _) => AplicarReglaASeleccionadas();

        var mnuCopiarConceptoSel = new ToolStripMenuItem(" Copiar Concepto de Póliza a todas las filas seleccionadas");
        mnuCopiarConceptoSel.Click += (_, _) => CopiarConceptoPolizaASeleccionadas();

        var sep2 = new ToolStripSeparator();

        var mnuBorrarSel = new ToolStripMenuItem(" Borrar contenido de celdas seleccionadas (Supr / Delete)");
        mnuBorrarSel.Click += (_, _) => BorrarCeldasSeleccionadas();

        var mnuExpandirConceptos = new ToolStripMenuItem(" Re-expandir todos los XMLs con múltiples conceptos");
        mnuExpandirConceptos.Click += (_, _) => SincronizarPolizasDesdeXmls();

        cms.Items.Add(mnuRellenarAbajo);
        cms.Items.Add(mnuFechaHoy);
        cms.Items.Add(mnuFechaCelda);
        cms.Items.Add(mnuRenumerar);
        cms.Items.Add(sep1);
        cms.Items.Add(mnuAplicarReglaSel);
        cms.Items.Add(mnuCopiarConceptoSel);
        cms.Items.Add(sep2);
        cms.Items.Add(mnuBorrarSel);
        cms.Items.Add(mnuExpandirConceptos);

        _gridPolizas.ContextMenuStrip = cms;
    }

    private void AutoCompletarHaciaAbajo()
    {
        if (_gridPolizas.CurrentCell == null) return;
        int colIndex = _gridPolizas.CurrentCell.ColumnIndex;
        int rowIndex = _gridPolizas.CurrentCell.RowIndex;
        string colName = _gridPolizas.Columns[colIndex].Name;

        if (colName is "Total" or "SubTotal" or "Iva" or "Receptor" or "CtaBanco" or "Estado" or "ConceptoIdx")
            return;

        object? valOrigen = _gridPolizas.CurrentCell.Value;

        // Si hay celdas seleccionadas en la misma columna, rellenar esas seleccionadas
        var celdasMismaCol = _gridPolizas.SelectedCells.Cast<DataGridViewCell>()
            .Where(c => c.ColumnIndex == colIndex && c.RowIndex != rowIndex)
            .OrderBy(c => c.RowIndex)
            .ToList();

        if (celdasMismaCol.Count > 0)
        {
            foreach (var c in celdasMismaCol) c.Value = valOrigen;
        }
        else
        {
            // Rellenar desde la fila actual hasta el final
            for (int r = rowIndex + 1; r < _gridPolizas.Rows.Count; r++)
            {
                if (!_gridPolizas.Rows[r].IsNewRow)
                    _gridPolizas.Rows[r].Cells[colIndex].Value = valOrigen;
            }
        }

        GuardarTodoEnDb();
        RefrescarCalculadosYMetricas();
    }

    private void AsignarFechaATodas(string fecha)
    {
        _suspendido = true;
        try
        {
            foreach (DataRow r in _dtPolizas.Rows)
            {
                if (r.RowState != DataRowState.Deleted)
                    r["FechaOperacion"] = fecha;
            }
        }
        finally
        {
            _suspendido = false;
        }
        GuardarTodoEnDb();
        RefrescarCalculadosYMetricas();
    }

    private void RenumerarFoliosConsecutivos()
    {
        _suspendido = true;
        try
        {
            // Agrupar por SerieFolio para que los movimientos de una misma factura conserven el mismo folio
            int folio = 1;
            var mapaFolios = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            foreach (DataRow r in _dtPolizas.Rows)
            {
                if (r.RowState == DataRowState.Deleted) continue;
                string sf = (r["SerieFolio"]?.ToString() ?? "").Trim();
                if (string.IsNullOrEmpty(sf)) continue;

                if (!mapaFolios.TryGetValue(sf, out string? folAsignado))
                {
                    folAsignado = (folio++).ToString();
                    mapaFolios[sf] = folAsignado;
                }
                r["FolioPol"] = folAsignado;
            }
        }
        finally
        {
            _suspendido = false;
        }
        GuardarTodoEnDb();
        RefrescarCalculadosYMetricas();
    }

    private void AplicarReglaASeleccionadas()
    {
        if (_gridPolizas.CurrentRow == null) return;
        int rid = int.TryParse(_gridPolizas.CurrentRow.Cells["ReglaId"].Value?.ToString(), out int r) ? r : 0;
        var rSel = _reglas.FirstOrDefault(x => x.Id == rid);

        var filasAfectadas = _gridPolizas.SelectedCells.Cast<DataGridViewCell>()
            .Select(c => c.OwningRow)
            .Distinct()
            .ToList();

        if (filasAfectadas.Count == 0) filasAfectadas.Add(_gridPolizas.CurrentRow);

        foreach (var row in filasAfectadas)
        {
            if (row.IsNewRow) continue;
            row.Cells["ReglaId"].Value = rid;
            if (rSel != null)
            {
                row.Cells["CtaIngreso"].Value = rSel.Cuenta;
                row.Cells["Diario"].Value = rSel.Diario;
                if (!string.IsNullOrWhiteSpace(rSel.ConceptoPoliza))
                    row.Cells["ConceptoPol"].Value = rSel.ConceptoPoliza;
            }
        }

        GuardarTodoEnDb();
        RefrescarCalculadosYMetricas();
    }

    private void CopiarConceptoPolizaASeleccionadas()
    {
        if (_gridPolizas.CurrentRow == null) return;
        string concepto = _gridPolizas.CurrentRow.Cells["ConceptoPol"].Value?.ToString() ?? "";

        var filasAfectadas = _gridPolizas.SelectedCells.Cast<DataGridViewCell>()
            .Select(c => c.OwningRow)
            .Distinct()
            .ToList();

        foreach (var row in filasAfectadas)
        {
            if (!row.IsNewRow) row.Cells["ConceptoPol"].Value = concepto;
        }

        GuardarTodoEnDb();
    }

    private void BorrarCeldasSeleccionadas()
    {
        if (_gridPolizas.SelectedCells.Count == 0) return;

        var celdasEditables = _gridPolizas.SelectedCells.Cast<DataGridViewCell>()
            .Where(c => !c.ReadOnly && !_gridPolizas.Rows[c.RowIndex].IsNewRow)
            .ToList();

        if (celdasEditables.Count == 0) return;

        _suspendido = true;
        try
        {
            foreach (var c in celdasEditables)
            {
                string colName = _gridPolizas.Columns[c.ColumnIndex].Name;

                // Columnas protegidas/calculadas que no deben limpiarse manualmente
                if (colName is "Total" or "SubTotal" or "Iva" or "Receptor" or "CtaBanco" or "Estado" or "ConceptoIdx")
                    continue;

                if (colName == "ReglaId")
                    c.Value = 0;
                else
                    c.Value = "";
            }
        }
        finally
        {
            _suspendido = false;
        }

        GuardarTodoEnDb();
        RefrescarCalculadosYMetricas();
    }

    private void ResaltarEstadoPoliza(object? sender, DataGridViewCellFormattingEventArgs e)
    {
        if (e.RowIndex < 0) return;
        string colName = _gridPolizas.Columns[e.ColumnIndex].Name;

        // Resaltar pólizas unificadas en la columna FolioPol
        if (colName == "FolioPol")
        {
            string folio = (e.Value?.ToString() ?? "").Trim();
            if (!string.IsNullOrEmpty(folio) && _foliosUnificados.Contains(folio))
            {
                e.CellStyle!.BackColor = Tema.Superficie;
                e.CellStyle.ForeColor = Tema.Tinta;
                e.CellStyle.Font = _fontGridBold ??= new Font(_gridPolizas.Font, FontStyle.Bold);
            }
            return;
        }

        if (colName != "Estado" || e.Value == null) return;
        string s = e.Value.ToString() ?? "";
        e.CellStyle!.Font = _fontGridBold ??= new Font(_gridPolizas.Font, FontStyle.Bold);

        if (s.StartsWith("OK") || s == "Lista")
        {
            e.CellStyle.ForeColor = Tema.Tinta;
            e.CellStyle.BackColor = Tema.Papel;
        }
        else if (s.StartsWith("Regla:"))
        {
            e.CellStyle.ForeColor = Tema.Grafito;
            e.CellStyle.BackColor = Tema.Superficie2;
        }
        else if (s == "Sin regla")
        {
            e.CellStyle.ForeColor = Tema.Tinta;
            e.CellStyle.BackColor = Tema.Superficie;
        }
        else if (s.StartsWith("Sin") || s.StartsWith("Falta"))
        {
            e.CellStyle.ForeColor = Tema.Tinta;
            e.CellStyle.BackColor = Tema.Superficie;
        }
    }

    private void MostrarDialogoImportarSeries()
    {
        using var dlg = new Form
        {
            Text = "Importar lista de Series-Folio",
            Size = new Size(560, 500),
            StartPosition = FormStartPosition.CenterParent,
            FormBorderStyle = FormBorderStyle.FixedDialog,
            MaximizeBox = false,
            MinimizeBox = false,
            BackColor = Tema.Papel,
            Font = Tema.F(9.5F)
        };

        var pnlHeader = new Panel
        {
            Dock = DockStyle.Top,
            Height = 72,
            BackColor = Tema.Papel,
            Padding = new Padding(22, 14, 22, 12)
        };
        Tema.LineaInferior(pnlHeader, Tema.Borde);
        var lblTit = new Label
        {
            Text = "Carga o pega la lista de Series-Folio",
            Font = Tema.FB(13F),
            ForeColor = Tema.Tinta,
            AutoSize = true,
            Location = new Point(22, 14)
        };
        var lblSub = new Label
        {
            Text = "Puedes subir un archivo (.txt, .csv) o pegar los folios, uno por renglón.",
            Font = Tema.F(8.5F),
            ForeColor = Tema.Apagado,
            Location = new Point(23, 41),
            AutoSize = true
        };
        pnlHeader.Controls.Add(lblTit);
        pnlHeader.Controls.Add(lblSub);

        var pnlActions = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            Height = 48,
            Padding = new Padding(22, 8, 22, 6),
            BackColor = Tema.Papel
        };
        var btnSubir = CrearBotonAccion("Cargar archivo .txt / .csv", Tema.Papel, Tema.Tinta);
        pnlActions.Controls.Add(btnSubir);

        var txtArea = new TextBox
        {
            Multiline = true,
            ScrollBars = ScrollBars.Vertical,
            Dock = DockStyle.Fill,
            Font = Tema.FM(9.5F),
            BackColor = Tema.Papel,
            ForeColor = Tema.Texto,
            BorderStyle = BorderStyle.FixedSingle,
            PlaceholderText = "Pega aquí tus Series-Folio (ejemplo:\nA-4072\nB-9238\nB-9239\nC-1348)"
        };

        btnSubir.Click += (_, _) =>
        {
            using var ofd = new OpenFileDialog
            {
                Filter = "Archivos de texto (*.txt;*.csv)|*.txt;*.csv|Todos los archivos (*.*)|*.*",
                Title = "Seleccionar archivo de Series-Folio"
            };
            if (ofd.ShowDialog(dlg) == DialogResult.OK)
            {
                txtArea.Text = File.ReadAllText(ofd.FileName);
            }
        };

        var pnlFooter = new Panel
        {
            Dock = DockStyle.Bottom,
            Height = 64,
            BackColor = Tema.Papel,
            Padding = new Padding(22, 14, 22, 14)
        };
        Tema.LineaSuperior(pnlFooter, Tema.Borde);
        var btnImportar = CrearBotonAccion("Procesar e importar", Tema.Tinta, Tema.Papel);
        btnImportar.Location = new Point(238, 14);
        btnImportar.DialogResult = DialogResult.OK;

        var btnCancelar = CrearBotonAccion("Cancelar", Tema.Papel, Tema.Tinta);
        btnCancelar.Location = new Point(420, 14);
        btnCancelar.DialogResult = DialogResult.Cancel;

        pnlFooter.Controls.Add(btnImportar);
        pnlFooter.Controls.Add(btnCancelar);

        var pnlCenter = new Panel { Dock = DockStyle.Fill, Padding = new Padding(22, 12, 22, 10), BackColor = Tema.Papel };
        pnlCenter.Controls.Add(txtArea);

        dlg.Controls.Add(pnlCenter);
        dlg.Controls.Add(pnlActions);
        dlg.Controls.Add(pnlHeader);
        dlg.Controls.Add(pnlFooter);

        Tema.Aplicar(dlg);

        if (dlg.ShowDialog(this) == DialogResult.OK)
        {
            string texto = txtArea.Text;
            if (string.IsNullOrWhiteSpace(texto)) return;

            var lineas = texto.Split(new[] { '\r', '\n', ',', ';' }, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
            var seriesAImportar = new List<string>();
            foreach (var l in lineas)
            {
                string s = l.Trim().Trim('"', '\'');
                if (s.Length == 0 || s.Equals("SerieFolio", StringComparison.OrdinalIgnoreCase) || s.Equals("Folio", StringComparison.OrdinalIgnoreCase))
                    continue;
                if (!seriesAImportar.Contains(s, StringComparer.OrdinalIgnoreCase))
                    seriesAImportar.Add(s);
            }

            if (seriesAImportar.Count == 0)
            {
                MessageBox.Show(this, "No se detectaron series válidas en el texto o archivo proporcionado.", "Importar Series", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            _suspendido = true;
            int agregadas = 0;
            int conXml = 0;
            try
            {
                var existentes = new HashSet<string>(_polizas.Select(p => p.SerieFolio), StringComparer.OrdinalIgnoreCase);
                int folio = _polizas.Count > 0 ? _polizas.Max(p => int.TryParse(p.FolioPol, out var f) ? f : 0) + 1 : 1;
                string hoy = DateTime.Today.ToString("dd/MM/yyyy");

                foreach (string sf in seriesAImportar)
                {
                    if (existentes.Contains(sf)) continue;

                    _xmlIndice.TryGetValue(sf, out var info);
                    if (info != null) conXml++;

                    string folioStr = (folio++).ToString();
                    int numConceptos = (info != null && info.Conceptos.Count > 1) ? info.Conceptos.Count : 1;

                    for (int ci = 0; ci < numConceptos; ci++)
                    {
                        string descConcepto = (info != null && numConceptos > 1) ? info.Conceptos[ci].Descripcion : (info?.Descripcion ?? "");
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

                    agregadas++;
                }

                DbService.GuardarPolizasLote(_polizas);
                PoblarGridPolizas();
                RefrescarCalculadosYMetricas();
            }
            finally
            {
                _suspendido = false;
            }

            MessageBox.Show(this,
                $"Se importaron {agregadas} series-folio exitosamente ({conXml} con XML encontrado en la carpeta).\nFolios de póliza asignados consecutivamente.",
                "Importación de Series", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }

    private async void GenerarTxtContpaqi()
    {
        GuardarTodoEnDb();

        if (_polizas.Count == 0)
        {
            MessageBox.Show(this, "No hay pólizas capturadas para exportar.", "Generar TXT", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        var errores = AppService.Validar(_polizas, _xmlIndice, _tipoPolGlobal);
        if (errores.Count > 0)
        {
            MostrarErroresValidacion(errores);
            _lblStatusText.Text = $"Atención: Hay {errores.Count} detalle(s) por corregir antes de generar el TXT.";
            return;
        }

        string rutaInicial = SesionCliente.CarpetaSalidaSugerida;
        using var dlgGuardar = new SaveFileDialog
        {
            Title = "Guardar el TXT de pólizas para CONTPAQi",
            Filter = "TXT CONTPAQi (*.txt)|*.txt|Todos los archivos (*.*)|*.*",
            FileName = "polizas_importar.txt",
            InitialDirectory = Directory.Exists(rutaInicial) ? rutaInicial : SesionCliente.CarpetaDatos,
            OverwritePrompt = true,
            RestoreDirectory = true
        };
        if (dlgGuardar.ShowDialog(this) != DialogResult.OK)
        {
            _lblStatusText.Text = "Generación cancelada: no se eligió dónde guardar el TXT.";
            return;
        }

        string rutaFinal = dlgGuardar.FileName;
        string rutaTemporal = Path.Combine(AppPaths.BaseDir, "polizas_preview.tmp");

        try
        {
            AppService.GenerarTxt(_polizas, _xmlIndice, _mapaCuentas, _reglas, rutaTemporal, _tipoPolGlobal, _modoMultiConcepto);

            using var preview = new PreviewPolizasForm(_polizas, _xmlIndice, _reglas, rutaTemporal, rutaFinal, _mapaHistorialExportaciones, _tipoPolGlobal);
            var resultadoPreview = preview.ShowDialog(this);

            // El usuario prefirio capturar primero Referencia/Observacion en el ADD.
            if (preview.AbrirMetadatosAdd)
            {
                IrAPestana(7);
                int cargados = _paginaAddMetadata.Precargar(preview.UuidsMetadatos, "la vista previa de pólizas");
                _lblStatusText.Text =
                    $"Metadatos ADD: {cargados} UUID(s) de la vista previa. " +
                    "Elige la empresa, consulta o aplica PROVISION/TRANSFERENCIA; el TXT aún no se generó.";
                return;
            }

            if (resultadoPreview != DialogResult.OK)
            {
                _lblStatusText.Text = "Generación cancelada en la vista previa. No se creó ningún archivo.";
                return;
            }

            // Referencia/Observacion: se capturan al final, ya confirmados los XML a exportar.
            if (preview.UuidsMetadatos.Count > 0)
            {
                using var refDlg = new ReferenciaExportForm(preview.UuidsMetadatos);
                var refResultado = refDlg.ShowDialog(this);

                if (refResultado == DialogResult.Cancel)
                {
                    _lblStatusText.Text = "Exportación cancelada: no se escribió nada en el ADD.";
                    return;
                }

                if (refResultado == DialogResult.OK && refDlg.EscribirEnAdd)
                {
                    var trabajos = preview.UuidsMetadatos
                        .Select(t => new AddTrabajo
                        {
                            Uuid = t.Uuid,
                            SerieFolio = t.SerieFolio,
                            Referencia = refDlg.Referencia,
                            Observacion = refDlg.Observacion
                        })
                        .ToList();

                    try
                    {
                        Cursor = Cursors.WaitCursor;
                        _lblStatusText.Text = $"Escribiendo Referencia/Observación en {refDlg.EmpresaNombre}…";

                        var resultados = await AddMetadataService.ProcesarAsync(
                            trabajos, refDlg.EmpresaGuid, transferencia: false, soloLectura: false);

                        int actualizados = resultados.Count(r => r.Estado is "ACTUALIZADO" or "SIMULADO" or "SIN_CAMBIOS");
                        int conError = resultados.Count(r => r.Estado == "ERROR");
                        _lblStatusText.Text =
                            $"ADD: {actualizados} documento(s) con Referencia/Observación, {conError} con error.";
                    }
                    catch (Exception ex)
                    {
                        var continuar = MessageBox.Show(this,
                            "No se pudo escribir en el ADD:\n" + ex.Message +
                            "\n\n¿Deseas exportar el TXT de todos modos?",
                            "Referencia y observaciones", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                        if (continuar != DialogResult.Yes)
                        {
                            _lblStatusText.Text = "Exportación cancelada: falló la escritura en el ADD.";
                            return;
                        }
                    }
                    finally { Cursor = Cursors.Default; }
                }
            }

            File.Copy(rutaTemporal, rutaFinal, overwrite: true);

            // Registrar pólizas exportadas en el historial para detector de duplicados
            var registrosExportados = new List<RegistroExportacion>();
            string fechaHora = DateTime.Now.ToString("dd/MM/yyyy HH:mm");
            foreach (var p in _polizas)
            {
                if (_xmlIndice.TryGetValue(p.SerieFolio, out var info) && !string.IsNullOrWhiteSpace(info.Uuid))
                {
                    registrosExportados.Add(new RegistroExportacion
                    {
                        Uuid = info.Uuid,
                        SerieFolio = p.SerieFolio,
                        Receptor = info.Receptor,
                        Total = info.Total,
                        FechaExportacion = fechaHora,
                        ArchivoTxt = Path.GetFileName(rutaFinal)
                    });
                }
            }
            DbService.RegistrarExportacion(registrosExportados);
            _mapaHistorialExportaciones = DbService.ObtenerMapaUuidsExportados();

            int totalPolizasUnificadas = _polizas.Select(p => p.FolioPol.Trim()).Distinct().Count();
            _lblStatusText.Text = $"TXT generado: {totalPolizasUnificadas} pólizas ({_polizas.Count} facturas) en {rutaFinal}";

            var abrir = MessageBox.Show(this,
                $"¡Generación completada con éxito!\n\nSe crearon {totalPolizasUnificadas} pólizas contables (conteniendo {_polizas.Count} facturas XML) en formato CONTPAQi®:\n{rutaFinal}\n\nSe registraron {_polizas.Count} comprobante(s) en el historial de exportaciones para prevenir duplicados.\n\n¿Deseas abrir la carpeta del archivo?",
                "Pólizas Generadas", MessageBoxButtons.YesNo, MessageBoxIcon.Information);

            if (abrir == DialogResult.Yes)
            {
                Process.Start(new ProcessStartInfo("explorer.exe", $"/select,\"{rutaFinal}\"") { UseShellExecute = true });
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"Error al generar archivo TXT:\n{ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            try { if (File.Exists(rutaTemporal)) File.Delete(rutaTemporal); } catch { }
        }
    }

    private void MostrarErroresValidacion(List<ErrorValidacion> errores)
    {
        const int maxMostrar = 15;
        var lineas = errores.Take(maxMostrar).Select(e => "  " + e).ToList();
        if (errores.Count > maxMostrar)
            lineas.Add($"… y {errores.Count - maxMostrar} errores más.");

        using var dlg = new Form
        {
            Text = "Detalles requeridos para generar el TXT",
            Size = new Size(580, 400),
            StartPosition = FormStartPosition.CenterParent,
            FormBorderStyle = FormBorderStyle.FixedDialog,
            MaximizeBox = false,
            MinimizeBox = false
        };
        var lista = new ListBox { Dock = DockStyle.Fill, Font = Tema.FM(9.5F), Padding = new Padding(8) };
        lista.Items.AddRange(lineas.ToArray());
        var btnOk = new Button { Text = "Entendido", Dock = DockStyle.Bottom, Height = 36, DialogResult = DialogResult.OK };
        dlg.Controls.Add(lista);
        dlg.Controls.Add(btnOk);
        dlg.ShowDialog(this);
    }

}
