using System.Data;
using System.Drawing.Printing;

namespace XmlToContpaqi;

public sealed partial class PaginaContabilizador
{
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
            NuevaFila(l.Cuenta, l.Concepto, l.Referencia, l.Cargo.ToString("N2"), l.Abono.ToString("N2"));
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

    private void AplicarValorSeleccionado(string columna, TextBox entrada)
    {
        _grid.EndEdit();
        var filas = _grid.SelectedRows
            .Cast<DataGridViewRow>()
            .Where(f => !f.IsNewRow && f.DataBoundItem is DataRowView)
            .ToList();

        if (filas.Count == 0)
        {
            MessageBox.Show(this, "Selecciona uno o más movimientos de la tabla primero.", "Contabilizador",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        string valor = entrada.Text.Trim();
        foreach (var fila in filas)
            ((DataRowView)fila.DataBoundItem!)[columna] = valor;

        _grid.Refresh();
        _lblAyudaBuscar.Text = $"Se aplicó el {columna.ToLowerInvariant()} a {filas.Count} movimiento(s).";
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
        r["Cargo"] = dlg.Cargo.ToString("N2");
        r["Abono"] = dlg.Abono.ToString("N2");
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
            Observacion = _asientos.FirstOrDefault(x => x.Id == _editandoId)?.Observacion ?? "",
            UuidsXml = _asientos.FirstOrDefault(x => x.Id == _editandoId)?.UuidsXml.ToList() ?? new(),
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

    private void EliminarAsientoSeleccionado()
    {
        if (_lstAsientos.SelectedItem is not AsientoLista item) return;
        var asiento = item.Asiento;
        var respuesta = MessageBox.Show(this,
            $"¿Eliminar el asiento guardado {asiento.Folio} del {asiento.Fecha}?\n\n" +
            $"{asiento.Concepto}\n\nTambién se eliminarán sus movimientos guardados.",
            "Eliminar asiento", MessageBoxButtons.YesNo, MessageBoxIcon.Warning,
            MessageBoxDefaultButton.Button2);
        if (respuesta != DialogResult.Yes) return;

        try
        {
            DbService.EliminarAsiento(asiento.Id);
            Recargar();
            if (_editandoId == asiento.Id)
            {
                _editandoId = 0;
                _dtLineas.Rows.Clear();
                _txtConcepto.Clear();
                _txtFolio.Text = CopiadoraXmlService.SiguienteFolio(_asientos).ToString();
                ActualizarTotales();
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "No se pudo eliminar el asiento: " + ex.Message,
                "Contabilizador", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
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

    private async void Exportar()
    {
        // Se exporta lo que está a la vista: el periodo elegido (o todos si no hay filtro).
        var lista = AsientosFiltrados;
        if (lista.Count == 0)
        {
            MessageBox.Show(this, "No hay asientos guardados para exportar.", "Contabilizador", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        string etiquetaPeriodo = _periodoSel.Length == 0 ? "todos los periodos" : PeriodoUtil.Etiqueta(_periodoSel);
        string rutaSalida;
        try
        {
            rutaSalida = ConfiguracionRutas.NuevaRutaSalida(
                _periodoSel.Length == 0 ? "asientos_importar" : $"asientos_{_periodoSel}", ".txt");
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.Message, "Carpeta de salida", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        var opcion = MessageBox.Show(this,
            "¿Quieres añadir referencia y observaciones antes de exportar?\n\n" +
            "La referencia del movimiento se escribe en el TXT (máximo 10 caracteres). " +
            "La referencia y observación del visor se guardan en los XML del ADD.\n\n" +
            "Sí: capturar datos. No: exportar sin cambios. Cancelar: detener la exportación.",
            "Referencia y observaciones", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
        if (opcion == DialogResult.Cancel) return;

        if (opcion == DialogResult.Yes)
        {
            var originales = lista.Select(a =>
                (Asiento: a, Observacion: a.Observacion,
                    Referencias: a.Lineas.Select(l => l.Referencia).ToArray())).ToList();
            void Restaurar()
            {
                foreach (var original in originales)
                {
                    original.Asiento.Observacion = original.Observacion;
                    for (int i = 0; i < original.Referencias.Length; i++)
                        original.Asiento.Lineas[i].Referencia = original.Referencias[i];
                }
            }

            using var refDlg = new ReferenciaObservacionesForm(lista);
            if (refDlg.ShowDialog(this) != DialogResult.OK) return;

            var uuids = lista.SelectMany(a => a.UuidsXml)
                .Where(uuid => !string.IsNullOrWhiteSpace(uuid))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .Select(uuid => new AddTrabajo { Uuid = uuid }).ToList();
            if (uuids.Count > 0)
            {
                using var addDlg = new ReferenciaExportForm(uuids);
                var respuestaAdd = addDlg.ShowDialog(this);
                if (respuestaAdd == DialogResult.Cancel) { Restaurar(); return; }
                if (respuestaAdd == DialogResult.OK && addDlg.EscribirEnAdd)
                {
                    var trabajos = uuids.Select(t => new AddTrabajo
                    {
                        Uuid = t.Uuid, Referencia = addDlg.Referencia,
                        Observacion = addDlg.Observacion
                    }).ToList();
                    try
                    {
                        Cursor = Cursors.WaitCursor;
                        var resultados = await AddMetadataService.ProcesarAsync(
                            trabajos, addDlg.EmpresaGuid, transferencia: false, soloLectura: false);
                        int correctosAdd = resultados.Count(r => r.Estado is "ACTUALIZADO" or "SIMULADO" or "SIN_CAMBIOS");
                        int erroresAdd = Math.Max(0, trabajos.Count - correctosAdd);
                        if (erroresAdd > 0)
                        {
                            var continuar = MessageBox.Show(this,
                                $"{erroresAdd} XML no se pudieron actualizar en el ADD.\n\n¿Exportar el TXT de todos modos?",
                                "Referencia del visor", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                            if (continuar != DialogResult.Yes) { Restaurar(); return; }
                        }
                    }
                    catch (Exception ex)
                    {
                        if (MessageBox.Show(this,
                            "No se pudieron actualizar los XML en el ADD:\n" + ex.Message +
                            "\n\n¿Exportar el TXT de todos modos?", "Referencia del visor",
                            MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
                        { Restaurar(); return; }
                    }
                    finally { Cursor = Cursors.Default; }
                }
            }
            if (refDlg.AplicarCambios)
            {
                foreach (var a in lista) DbService.GuardarAsiento(a);
                Recargar();
            }
        }

        var (n, errores) = AppService.GenerarTxtContabilizador(lista, rutaSalida);
        string msg = $"Se exportaron {n} asiento(s) ({etiquetaPeriodo}) a:\n{rutaSalida}";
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


}
