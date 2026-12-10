using System.Data;

namespace XmlToContpaqi;

/// <summary>
/// Captura de montos para generar un asiento sin factura. Carga los movimientos de la
/// plantilla (o permite agregar líneas) y pide el importe de cada uno.
/// </summary>
public sealed class MontosForm : Form
{
    private readonly DataTable _dt = new();
    private readonly DataGridView _grid = new();
    private readonly Label _lblTotales = new();
    private readonly TextBox _txtConcepto = new();

    public List<AsientoLinea> Lineas { get; private set; } = new();
    public string Concepto { get; private set; } = "";

    public MontosForm(PlantillaAsiento plantilla, IReadOnlyList<CuentaCatalogo> catalogo)
    {
        Text = "Montos del asiento" + (plantilla.Nombre.Length > 0 ? $" · {plantilla.Nombre}" : "");
        ClientSize = new Size(760, 480);
        MinimumSize = new Size(700, 420);
        StartPosition = FormStartPosition.CenterParent;
        BackColor = Tema.Superficie;
        Font = Tema.F(9F);

        _dt.Columns.Add("Cuenta");
        _dt.Columns.Add("Nombre");
        _dt.Columns.Add("Movimiento");
        _dt.Columns.Add("Importe");

        Controls.Add(new Label
        {
            Text = "Captura el importe de cada movimiento. La póliza debe cuadrar (cargos = abonos).",
            Location = new Point(24, 16), Size = new Size(700, 20),
            Font = Tema.F(8.5F), ForeColor = Tema.Apagado
        });

        Controls.Add(new Label { Text = "CONCEPTO", Location = new Point(24, 44), AutoSize = true, Font = Tema.FB(8F), ForeColor = Tema.Apagado });
        _txtConcepto.Location = new Point(24, 64);
        _txtConcepto.Width = 712;
        _txtConcepto.Text = plantilla.Descripcion;
        Controls.Add(_txtConcepto);

        _grid.Location = new Point(24, 100);
        _grid.Size = new Size(632, 286);
        _grid.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Bottom;
        _grid.AutoGenerateColumns = false;
        _grid.BackgroundColor = Tema.Papel;
        _grid.RowHeadersVisible = false;
        _grid.AllowUserToAddRows = false;
        _grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        _grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Cuenta", Name = "Cuenta", HeaderText = "Cuenta", Width = 125 });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Nombre", Name = "Nombre", HeaderText = "Nombre", Width = 230, ReadOnly = true });
        var colMov = new DataGridViewComboBoxColumn { DataPropertyName = "Movimiento", Name = "Movimiento", HeaderText = "Cargo/Abono", Width = 110 };
        colMov.Items.AddRange("Cargo", "Abono");
        _grid.Columns.Add(colMov);
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            DataPropertyName = "Importe", Name = "Importe", HeaderText = "Importe", Width = 130,
            DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleRight, Format = "N2" }
        });
        _grid.DataSource = _dt;
        _grid.CellEndEdit += (_, e) =>
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0) return;
            if (_grid.Columns[e.ColumnIndex].Name != "Cuenta") return;
            var row = _grid.Rows[e.RowIndex];
            string cta = CuentasDisponibles.SoloCodigo(row.Cells["Cuenta"].Value?.ToString());
            row.Cells["Cuenta"].Value = cta;
            row.Cells["Nombre"].Value = NombreCuenta(cta);
        };
        _grid.CellValueChanged += (_, _) => ActualizarTotales();
        _grid.CurrentCellDirtyStateChanged += (_, _) =>
        {
            if (_grid.IsCurrentCellDirty) _grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
        };
        CuentasDisponibles.Habilitar(_grid, "Cuenta");
        Controls.Add(_grid);

        var btnAgregar = new Button { Text = "Agregar", Location = new Point(666, 100), Size = new Size(70, 30), FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand };
        Tema.EstilizarBoton(btnAgregar, primario: false);
        btnAgregar.Click += (_, _) => { _dt.Rows.Add("", "", "Cargo", 0m); };
        var btnQuitar = new Button { Text = "Quitar", Location = new Point(666, 136), Size = new Size(70, 30), FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand };
        Tema.EstilizarBoton(btnQuitar, primario: false);
        btnQuitar.Click += (_, _) =>
        {
            if (_grid.CurrentRow != null && _grid.CurrentRow.Index < _dt.Rows.Count)
                _dt.Rows.RemoveAt(_grid.CurrentRow.Index);
        };
        Controls.Add(btnAgregar);
        Controls.Add(btnQuitar);

        _lblTotales.Location = new Point(24, 396);
        _lblTotales.Size = new Size(712, 24);
        _lblTotales.Font = Tema.FB(9F);
        _lblTotales.ForeColor = Tema.Tinta;
        Controls.Add(_lblTotales);

        var btnCancelar = new Button { Text = "Cancelar", Location = new Point(520, 428), Size = new Size(100, 34), FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand };
        Tema.EstilizarBoton(btnCancelar, primario: false);
        btnCancelar.Click += (_, _) => { DialogResult = DialogResult.Cancel; Close(); };
        var btnGenerar = new Button { Text = "Generar movimientos", Location = new Point(626, 428), Size = new Size(110, 34), FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand };
        Tema.EstilizarBoton(btnGenerar, primario: true);
        btnGenerar.Click += (_, _) => Generar();
        Controls.Add(btnCancelar);
        Controls.Add(btnGenerar);
        AcceptButton = btnGenerar;
        CancelButton = btnCancelar;

        CargarDePlantilla(plantilla, catalogo);

        Tema.Aplicar(this);
        ActualizarTotales();
    }

    private void CargarDePlantilla(PlantillaAsiento plantilla, IReadOnlyList<CuentaCatalogo> catalogo)
    {
        if (plantilla.EsPlantillaXml)
        {
            Agregar(plantilla.CuentaCargo, "Cargo");
            if (plantilla.CuentaIva.Length > 0) Agregar(plantilla.CuentaIva, "Cargo");
            string abono = plantilla.CuentaAbono.Length > 0 ? plantilla.CuentaAbono : plantilla.CuentaCuadre;
            Agregar(abono, "Abono");
        }
        else
        {
            foreach (var lin in plantilla.Lineas)
                _dt.Rows.Add(lin.Cuenta, NombreCuenta(lin.Cuenta), lin.TipoMov == 0 ? "Cargo" : "Abono", 0m);
        }
    }

    private void Agregar(string cuenta, string movimiento)
    {
        if (string.IsNullOrWhiteSpace(cuenta)) return;
        _dt.Rows.Add(cuenta, NombreCuenta(cuenta), movimiento, 0m);
    }

    private static string NombreCuenta(string? codigo)
    {
        string cta = CuentasDisponibles.SoloCodigo(codigo);
        if (cta.Length == 0) return "";
        return CuentasDisponibles.Todas
            .FirstOrDefault(c => c.Codigo.Equals(cta, StringComparison.OrdinalIgnoreCase))?.Nombre ?? "";
    }

    private void ActualizarTotales()
    {
        decimal cargos = 0, abonos = 0;
        foreach (DataRow r in _dt.Rows)
        {
            decimal imp = ImporteDe(r["Importe"]);
            if (string.Equals(r["Movimiento"]?.ToString(), "Abono", StringComparison.OrdinalIgnoreCase)) abonos += imp;
            else cargos += imp;
        }

        bool cuadra = cargos == abonos && cargos > 0;
        _lblTotales.Text = $"Cargos {cargos:N2}  ·  Abonos {abonos:N2}  ·  {(cuadra ? "CUADRA ✓" : "NO CUADRA")}";
        _lblTotales.ForeColor = Tema.Tinta;
    }

    private static decimal ImporteDe(object? valor) =>
        decimal.TryParse((valor?.ToString() ?? "").Replace(",", "").Trim(),
            System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out var v)
            ? v : 0m;

    private void Generar()
    {
        _grid.EndEdit();
        var lineas = new List<AsientoLinea>();
        int o = 0;

        foreach (DataRow r in _dt.Rows)
        {
            string cta = CuentasDisponibles.SoloCodigo(r["Cuenta"]?.ToString());
            if (cta.Length == 0) continue;
            bool abono = string.Equals(r["Movimiento"]?.ToString(), "Abono", StringComparison.OrdinalIgnoreCase);
            decimal imp = ImporteDe(r["Importe"]);
            lineas.Add(new AsientoLinea
            {
                Orden = o++,
                Cuenta = cta,
                Concepto = _txtConcepto.Text.Trim(),
                Cargo = abono ? 0m : imp,
                Abono = abono ? imp : 0m
            });
        }

        if (lineas.Count == 0) { Aviso("Agrega al menos una cuenta con importe."); return; }

        decimal c = lineas.Sum(l => l.Cargo), a = lineas.Sum(l => l.Abono);
        if (c != a)
        {
            if (MessageBox.Show(this,
                    $"El asiento no cuadra (C {c:N2} vs A {a:N2}). ¿Generar de todos modos?",
                    "Montos", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
                return;
        }

        Lineas = lineas;
        Concepto = _txtConcepto.Text.Trim();
        DialogResult = DialogResult.OK;
        Close();
    }

    private void Aviso(string mensaje) =>
        MessageBox.Show(this, mensaje, "Montos", MessageBoxButtons.OK, MessageBoxIcon.Warning);
}
