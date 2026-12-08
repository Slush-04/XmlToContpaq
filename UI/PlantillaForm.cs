using System.Data;

namespace XmlToContpaqi;

/// <summary>
/// Crea o edita una plantilla de asiento de cualquier tipo:
///  - MANUAL: líneas libres (cuenta, cargo o abono, concepto, referencia).
///  - XML: provisión desde facturas (cargo gasto + IVA + abono proveedor con detección).
/// En ambos casos se define la cuenta de cuadre para los movimientos sin cuenta.
/// </summary>
public sealed class PlantillaForm : Form
{
    private readonly TextBox _txtNombre = new();
    private readonly TextBox _txtDescripcion = new();
    private readonly ComboBox _cmbTipoPol = new() { DropDownStyle = ComboBoxStyle.DropDownList };
    private readonly RadioButton _rbManual = new() { Text = "Manual (líneas libres)", AutoSize = true };
    private readonly RadioButton _rbXml = new() { Text = "Provisión desde facturas (XML)", AutoSize = true };

    private readonly TextBox _txtCuadre = new();
    private readonly Label _lblCuadre = new();

    // Panel XML
    private readonly Panel _pnlXml = new();
    private readonly TextBox _txtCargo = new();
    private readonly TextBox _txtIva = new();
    private readonly TextBox _txtAbono = new();
    private readonly RadioButton _rbDetectar = new() { Text = "Detectar por nombre del emisor", AutoSize = true };
    private readonly RadioButton _rbFija = new() { Text = "Cuenta fija", AutoSize = true };
    private readonly Label _lblCargo = new(), _lblIva = new(), _lblAbono = new();

    // Panel Manual
    private readonly Panel _pnlManual = new();
    private readonly DataGridView _grid = new();
    private readonly DataTable _dt = new();

    private readonly int _id;

    public PlantillaAsiento Plantilla { get; private set; } = new();

    public PlantillaForm(PlantillaAsiento? existente)
    {
        _id = existente?.Id ?? 0;

        Text = existente == null ? "Nueva plantilla" : "Editar plantilla";
        ClientSize = new Size(860, 640);
        MinimumSize = new Size(820, 600);
        StartPosition = FormStartPosition.CenterParent;
        BackColor = Tema.Superficie;
        Font = Tema.F(9F);

        _dt.Columns.Add("Cuenta");
        _dt.Columns.Add("Nombre");
        _dt.Columns.Add("Movimiento");
        _dt.Columns.Add("Concepto");
        _dt.Columns.Add("Referencia");
        _dt.Columns.Add("ImporteOrigen");
        _dt.Columns.Add("DetectarProveedorXml", typeof(bool));

        // --- Encabezado ---
        Controls.Add(Etiqueta("NOMBRE DE LA PLANTILLA *", 24, 16));
        _txtNombre.Location = new Point(24, 36);
        _txtNombre.Width = 520;
        _txtNombre.Font = Tema.F(9.5F);
        Controls.Add(_txtNombre);

        Controls.Add(Etiqueta("TIPO DE PÓLIZA", 560, 16));
        _cmbTipoPol.Location = new Point(560, 36);
        _cmbTipoPol.Width = 274;
        _cmbTipoPol.Items.AddRange(new object[] { "1 · Ingreso", "2 · Egreso", "3 · Diario" });
        _cmbTipoPol.SelectedIndex = 2;
        Controls.Add(_cmbTipoPol);

        Controls.Add(Etiqueta("DESCRIPCIÓN", 24, 72));
        _txtDescripcion.Location = new Point(24, 92);
        _txtDescripcion.Width = 810;
        Controls.Add(_txtDescripcion);

        Controls.Add(Etiqueta("TIPO DE PLANTILLA", 24, 130));
        _rbManual.Location = new Point(24, 152);
        _rbXml.Location = new Point(220, 152);
        _rbManual.CheckedChanged += (_, _) => ActualizarTipo();
        _rbXml.CheckedChanged += (_, _) => ActualizarTipo();
        Controls.Add(_rbManual);
        Controls.Add(_rbXml);

        // --- Cuenta de cuadre ---
        Controls.Add(Etiqueta("CUENTA DE CUADRE (movimientos sin cuenta)", 24, 182));
        _txtCuadre.Location = new Point(24, 202);
        _txtCuadre.Width = 380;
        CuentasDisponibles.Habilitar(_txtCuadre);
        _txtCuadre.Leave += (_, _) => _lblCuadre.Text = NombreCuenta(_txtCuadre.Text);
        Controls.Add(_txtCuadre);
        _lblCuadre.Location = new Point(414, 204);
        _lblCuadre.Size = new Size(420, 20);
        _lblCuadre.AutoEllipsis = true;
        _lblCuadre.ForeColor = Tema.Apagado;
        Controls.Add(_lblCuadre);

        // --- Panel XML ---
        _pnlXml.Location = new Point(24, 236);
        _pnlXml.Size = new Size(812, 230);
        _pnlXml.BackColor = Tema.Papel;
        Tema.EstilizarTarjeta(_pnlXml);
        _pnlXml.Controls.Add(Etiqueta("CARGO · GASTO *", 14, 12));
        _pnlXml.Controls.Add(Etiqueta("CARGO · IVA ACREDITABLE", 14, 62));
        _pnlXml.Controls.Add(Etiqueta("ABONO · PROVEEDOR", 14, 112));
        foreach (var (tb, lbl, y) in new[] { (_txtCargo, _lblCargo, 34), (_txtIva, _lblIva, 84), (_txtAbono, _lblAbono, 134) })
        {
            tb.Location = new Point(14, y);
            tb.Width = 300;
            CuentasDisponibles.Habilitar(tb);
            _pnlXml.Controls.Add(tb);
            lbl.Location = new Point(324, y + 2);
            lbl.Size = new Size(470, 20);
            lbl.AutoEllipsis = true;
            lbl.ForeColor = Tema.Apagado;
            _pnlXml.Controls.Add(lbl);
        }
        _txtCargo.Leave += (_, _) => _lblCargo.Text = NombreCuenta(_txtCargo.Text);
        _txtIva.Leave += (_, _) => _lblIva.Text = NombreCuenta(_txtIva.Text);
        _txtAbono.Leave += (_, _) => _lblAbono.Text = NombreCuenta(_txtAbono.Text);

        _rbDetectar.Location = new Point(14, 168);
        _rbDetectar.Checked = true;
        _rbFija.Location = new Point(320, 168);
        _rbDetectar.CheckedChanged += (_, _) => ActualizarModoAbono();
        _rbFija.CheckedChanged += (_, _) => ActualizarModoAbono();
        _pnlXml.Controls.Add(_rbDetectar);
        _pnlXml.Controls.Add(_rbFija);
        _pnlXml.Controls.Add(new Label
        {
            Text = "Con «detectar», la cuenta de abono se busca por similitud con el emisor del XML. Si no hay coincidencia, se usa la cuenta de cuadre.",
            Location = new Point(14, 194), Size = new Size(780, 30),
            Font = Tema.F(8.3F), ForeColor = Tema.Apagado
        });
        Controls.Add(_pnlXml);

        // --- Panel Manual ---
        _pnlManual.Location = new Point(24, 236);
        _pnlManual.Size = new Size(812, 320);
        _pnlManual.BackColor = Tema.Papel;
        Tema.EstilizarTarjeta(_pnlManual);

        _grid.Location = new Point(12, 12);
        _grid.Size = new Size(700, 258);
        _grid.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Bottom;
        _grid.AutoGenerateColumns = false;
        _grid.BackgroundColor = Tema.Papel;
        _grid.RowHeadersVisible = false;
        _grid.AllowUserToAddRows = false;
        _grid.ColumnHeadersHeight = 42;
        _grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        _grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Cuenta", Name = "Cuenta", HeaderText = "Cuenta", Width = 120 });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Nombre", Name = "Nombre", HeaderText = "Nombre", Width = 200, ReadOnly = true });
        var colMov = new DataGridViewComboBoxColumn { DataPropertyName = "Movimiento", Name = "Movimiento", HeaderText = "Cargo/Abono", Width = 110 };
        colMov.Items.AddRange("Cargo", "Abono");
        _grid.Columns.Add(colMov);
        var colImporte = new DataGridViewComboBoxColumn { DataPropertyName = "ImporteOrigen", Name = "ImporteOrigen", HeaderText = "Importe a usar", Width = 110 };
        colImporte.Items.AddRange("Sin asignar", "Subtotal", "IVA", "Total");
        _grid.Columns.Add(colImporte);
        _grid.Columns.Add(new DataGridViewCheckBoxColumn { DataPropertyName = "DetectarProveedorXml", HeaderText = "Detectar proveedor XML", Width = 105 });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Concepto", Name = "Concepto", HeaderText = "Concepto", Width = 200 });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Referencia", Name = "Referencia", HeaderText = "Referencia", Width = 120 });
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
        CuentasDisponibles.Habilitar(_grid, "Cuenta");
        _pnlManual.Controls.Add(_grid);

        var btnAgregar = new Button { Text = "Agregar línea", Location = new Point(722, 12), Size = new Size(78, 30), FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand };
        Tema.EstilizarBoton(btnAgregar, primario: false);
        btnAgregar.Click += (_, _) => AgregarLinea();
        var btnQuitar = new Button { Text = "Quitar", Location = new Point(722, 48), Size = new Size(78, 30), FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand };
        Tema.EstilizarBoton(btnQuitar, primario: false);
        btnQuitar.Click += (_, _) => QuitarLinea();
        _pnlManual.Controls.Add(btnAgregar);
        _pnlManual.Controls.Add(btnQuitar);
        _pnlManual.Controls.Add(new Label
        {
            Text = "Para generar desde un total o XML, asigna Total, Subtotal o IVA a cada cuenta. Marca «Detectar proveedor XML» solo en la cuenta que debe buscarse por emisor.",
            Location = new Point(12, 278), Size = new Size(788, 36), Font = Tema.F(8F), ForeColor = Tema.Apagado
        });
        Controls.Add(_pnlManual);

        // --- Botones ---
        var btnCancelar = new Button { Text = "Cancelar", Location = new Point(600, 578), Size = new Size(110, 34), FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand };
        Tema.EstilizarBoton(btnCancelar, primario: false);
        btnCancelar.Click += (_, _) => { DialogResult = DialogResult.Cancel; Close(); };
        var btnGuardar = new Button { Text = "Guardar plantilla", Location = new Point(718, 578), Size = new Size(118, 34), FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand };
        Tema.EstilizarBoton(btnGuardar, primario: true);
        btnGuardar.Click += (_, _) => Guardar();
        Controls.Add(btnCancelar);
        Controls.Add(btnGuardar);
        AcceptButton = btnGuardar;
        CancelButton = btnCancelar;

        if (existente != null)
        {
            _txtNombre.Text = existente.Nombre;
            _txtDescripcion.Text = existente.Descripcion;
            _cmbTipoPol.SelectedIndex = Math.Clamp(existente.TipoPol - 1, 0, 2);
            _txtCuadre.Text = existente.CuentaCuadre;
            _txtCargo.Text = existente.CuentaCargo;
            _txtIva.Text = existente.CuentaIva;
            _txtAbono.Text = existente.CuentaAbono;
            _rbDetectar.Checked = existente.DetectarProveedor;
            _rbFija.Checked = !existente.DetectarProveedor;
            _rbXml.Checked = existente.EsPlantillaXml;
            _rbManual.Checked = !existente.EsPlantillaXml;
            foreach (var lin in existente.Lineas)
                _dt.Rows.Add(lin.Cuenta, NombreCuenta(lin.Cuenta), lin.TipoMov == 0 ? "Cargo" : "Abono", lin.Concepto, lin.Referencia, lin.ImporteOrigen, lin.DetectarProveedorXml);
        }
        else
        {
            _rbManual.Checked = true;
            AgregarLinea();
            AgregarLinea();
        }

        Tema.Aplicar(this);
        ActualizarTipo();
    }

    private static Label Etiqueta(string texto, int x, int y) => new()
    {
        Text = texto, Location = new Point(x, y), AutoSize = true,
        Font = Tema.FB(8F), ForeColor = Tema.Apagado
    };

    private static string NombreCuenta(string? codigo)
    {
        string cta = CuentasDisponibles.SoloCodigo(codigo);
        if (cta.Length == 0) return "";
        return CuentasDisponibles.Todas
            .FirstOrDefault(c => c.Codigo.Equals(cta, StringComparison.OrdinalIgnoreCase))?.Nombre ?? "";
    }

    private void ActualizarTipo()
    {
        bool xml = _rbXml.Checked;
        _pnlXml.Visible = xml;
        _pnlManual.Visible = !xml;
        _pnlXml.BringToFront();
        _pnlManual.BringToFront();
    }

    private void ActualizarModoAbono()
    {
        _txtAbono.Enabled = _rbFija.Checked;
        _lblAbono.Enabled = _rbFija.Checked;
    }

    private void AgregarLinea()
    {
        _dt.Rows.Add("", "", "Cargo", "", "", "Sin asignar", false);
        int idx = _dt.Rows.Count - 1;
        if (_grid.IsHandleCreated && idx >= 0 && idx < _grid.Rows.Count)
            _grid.CurrentCell = _grid.Rows[idx].Cells["Cuenta"];
    }

    private void QuitarLinea()
    {
        if (_grid.CurrentRow == null) return;
        _grid.EndEdit();
        if (_grid.CurrentRow.Index >= 0 && _grid.CurrentRow.Index < _dt.Rows.Count)
            _dt.Rows.RemoveAt(_grid.CurrentRow.Index);
    }

    private void Guardar()
    {
        string nombre = _txtNombre.Text.Trim();
        if (nombre.Length == 0) { Aviso("Escribe el nombre de la plantilla."); _txtNombre.Focus(); return; }

        bool xml = _rbXml.Checked;
        string cargo = CuentasDisponibles.SoloCodigo(_txtCargo.Text);
        string iva = CuentasDisponibles.SoloCodigo(_txtIva.Text);
        string abono = CuentasDisponibles.SoloCodigo(_txtAbono.Text);

        if (xml && cargo.Length == 0)
        {
            Aviso("Captura la cuenta de cargo (gasto) de la provisión.");
            _txtCargo.Focus();
            return;
        }

        if (xml && _rbFija.Checked && abono.Length == 0)
        {
            Aviso("Captura la cuenta de abono fija o elige «detectar por nombre del emisor».");
            _txtAbono.Focus();
            return;
        }

        var plantilla = new PlantillaAsiento
        {
            Id = _id,
            Nombre = nombre,
            Descripcion = _txtDescripcion.Text.Trim(),
            Tipo = xml ? "XML" : "MANUAL",
            TipoPol = _cmbTipoPol.SelectedIndex + 1,
            CuentaCuadre = CuentasDisponibles.SoloCodigo(_txtCuadre.Text),
            CuentaCargo = cargo,
            CuentaIva = iva,
            CuentaAbono = abono,
            DetectarProveedor = xml && _rbDetectar.Checked
        };

        if (!xml)
        {
            _grid.EndEdit();
            int o = 0;
            foreach (DataRow r in _dt.Rows)
            {
                string cta = CuentasDisponibles.SoloCodigo(r["Cuenta"]?.ToString());
                if (cta.Length == 0) continue;
                plantilla.Lineas.Add(new PlantillaLinea
                {
                    Orden = o++,
                    Cuenta = cta,
                    Concepto = r["Concepto"]?.ToString() ?? "",
                    Referencia = r["Referencia"]?.ToString() ?? "",
                    ImporteOrigen = r["ImporteOrigen"]?.ToString() ?? "Sin asignar",
                    DetectarProveedorXml = r["DetectarProveedorXml"] is true,
                    TipoMov = string.Equals(r["Movimiento"]?.ToString(), "Abono", StringComparison.OrdinalIgnoreCase) ? 1 : 0
                });
            }

            if (plantilla.Lineas.Count == 0)
            {
                Aviso("Agrega al menos una línea con cuenta.");
                return;
            }
        }

        Plantilla = plantilla;
        DialogResult = DialogResult.OK;
        Close();
    }

    private void Aviso(string mensaje) =>
        MessageBox.Show(this, mensaje, "Plantilla", MessageBoxButtons.OK, MessageBoxIcon.Warning);
}
