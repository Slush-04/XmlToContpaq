namespace XmlToContpaqi;

/// <summary>
/// Ventana de captura de un movimiento de póliza, al estilo CONTPAQi:
/// cuenta + nombre, cargo/abono, referencia, concepto y sumas iguales.
/// </summary>
public sealed class MovimientoForm : Form
{
    private readonly TextBox _txtCuenta = new();
    private readonly TextBox _txtCargo = new();
    private readonly TextBox _txtAbono = new();
    private readonly TextBox _txtReferencia = new();
    private readonly TextBox _txtConcepto = new();
    private readonly Label _lblNombre = new();
    private readonly Label _lblTotalCargo = new();
    private readonly Label _lblTotalAbono = new();
    private readonly Label _lblDiferencia = new();
    private readonly decimal _otrosCargos;
    private readonly decimal _otrosAbonos;
    private string _nombre = "";

    public string Cuenta => CuentasDisponibles.SoloCodigo(_txtCuenta.Text);
    public string Nombre => _nombre;
    public decimal Cargo { get; private set; }
    public decimal Abono { get; private set; }
    public string Referencia => _txtReferencia.Text.Trim();
    public string Concepto => _txtConcepto.Text.Trim();

    public MovimientoForm(int numero, string cuenta, string nombre, decimal cargo, decimal abono,
        string referencia, string concepto, decimal otrosCargos, decimal otrosAbonos)
    {
        _otrosCargos = otrosCargos;
        _otrosAbonos = otrosAbonos;

        Text = $"Movimiento {numero}";
        ClientSize = new Size(600, 452);
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        BackColor = Tema.Superficie;
        Font = Tema.F(9F);

        Controls.Add(new Label
        {
            Text = "MOVIMIENTO", Location = new Point(20, 12), AutoSize = true,
            Font = Tema.FB(8F), ForeColor = Tema.Apagado
        });
        Controls.Add(new Label
        {
            Text = numero.ToString(), Location = new Point(20, 30), AutoSize = true,
            Font = Tema.FB(13F), ForeColor = Tema.Tinta
        });

        Controls.Add(Etiqueta("CUENTA *", 20, 74));
        _txtCuenta.Location = new Point(20, 94);
        _txtCuenta.Width = 270;
        _txtCuenta.Font = Tema.F(10F);
        _txtCuenta.PlaceholderText = "Código o nombre de la cuenta";
        Controls.Add(_txtCuenta);

        _lblNombre.Location = new Point(20, 126);
        _lblNombre.Size = new Size(560, 24);
        _lblNombre.AutoEllipsis = true;
        _lblNombre.Font = Tema.F(9.5F);
        _lblNombre.ForeColor = Tema.Texto;
        Controls.Add(_lblNombre);

        Controls.Add(Etiqueta("CARGO", 20, 162));
        _txtCargo.Location = new Point(20, 182);
        _txtCargo.Width = 260;
        _txtCargo.TextAlign = HorizontalAlignment.Right;
        _txtCargo.Font = Tema.F(10F);
        Controls.Add(_txtCargo);

        Controls.Add(Etiqueta("ABONO", 320, 162));
        _txtAbono.Location = new Point(320, 182);
        _txtAbono.Width = 260;
        _txtAbono.TextAlign = HorizontalAlignment.Right;
        _txtAbono.Font = Tema.F(10F);
        Controls.Add(_txtAbono);

        Controls.Add(Etiqueta("REFERENCIA", 20, 226));
        _txtReferencia.Location = new Point(20, 246);
        _txtReferencia.Width = 260;
        Controls.Add(_txtReferencia);

        Controls.Add(Etiqueta("CONCEPTO", 320, 226));
        _txtConcepto.Location = new Point(320, 246);
        _txtConcepto.Width = 260;
        Controls.Add(_txtConcepto);

        var pnlTotales = new Panel { Location = new Point(20, 296), Size = new Size(560, 70), BackColor = Tema.Superficie2 };
        Tema.LineaSuperior(pnlTotales);
        pnlTotales.Controls.Add(new Label
        {
            Text = "SUMAS IGUALES", Location = new Point(10, 8), Size = new Size(250, 24),
            Font = Tema.FB(8.5F), ForeColor = Tema.Tinta, TextAlign = ContentAlignment.MiddleRight
        });
        _lblTotalCargo.Location = new Point(270, 8);
        _lblTotalCargo.Size = new Size(130, 24);
        _lblTotalCargo.TextAlign = ContentAlignment.MiddleRight;
        _lblTotalCargo.Font = Tema.FB(9F);
        _lblTotalCargo.ForeColor = Tema.Tinta;
        pnlTotales.Controls.Add(_lblTotalCargo);

        _lblTotalAbono.Location = new Point(410, 8);
        _lblTotalAbono.Size = new Size(130, 24);
        _lblTotalAbono.TextAlign = ContentAlignment.MiddleRight;
        _lblTotalAbono.Font = Tema.FB(9F);
        _lblTotalAbono.ForeColor = Tema.Tinta;
        pnlTotales.Controls.Add(_lblTotalAbono);

        pnlTotales.Controls.Add(new Label
        {
            Text = "DIFERENCIA", Location = new Point(150, 38), Size = new Size(110, 22),
            Font = Tema.F(8F), ForeColor = Tema.Apagado, TextAlign = ContentAlignment.MiddleRight
        });
        _lblDiferencia.Location = new Point(270, 38);
        _lblDiferencia.Size = new Size(270, 22);
        _lblDiferencia.TextAlign = ContentAlignment.MiddleRight;
        _lblDiferencia.Font = Tema.FB(9F);
        _lblDiferencia.ForeColor = Tema.Tinta;
        pnlTotales.Controls.Add(_lblDiferencia);
        Controls.Add(pnlTotales);

        var btnCancelar = new Button
        {
            Text = "Cancelar", Location = new Point(330, 392), Size = new Size(120, 34),
            BackColor = Tema.Papel, ForeColor = Tema.Tinta, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand
        };
        Tema.EstilizarBoton(btnCancelar, primario: false);
        btnCancelar.Click += (_, _) => { DialogResult = DialogResult.Cancel; Close(); };

        var btnAceptar = new Button
        {
            Text = "Aceptar", Location = new Point(460, 392), Size = new Size(120, 34),
            BackColor = Tema.Papel, ForeColor = Tema.Tinta, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand
        };
        Tema.EstilizarBoton(btnAceptar, primario: true);
        btnAceptar.Click += (_, _) => Aceptar();

        Controls.Add(btnCancelar);
        Controls.Add(btnAceptar);
        AcceptButton = btnAceptar;
        CancelButton = btnCancelar;

        _txtCuenta.Text = cuenta;
        _nombre = nombre;
        _lblNombre.Text = nombre;
        if (cargo > 0) _txtCargo.Text = cargo.ToString("N2");
        if (abono > 0) _txtAbono.Text = abono.ToString("N2");
        _txtReferencia.Text = referencia;
        _txtConcepto.Text = concepto;

        _ = CuentasDisponibles.Todas; // asegura el catálogo cargado
        var sugerencias = new AutoCompleteStringCollection();
        var catalogo = CuentasDisponibles.ConstruirSugerencias();
        if (catalogo.Length > 0) sugerencias.AddRange(catalogo);
        _txtCuenta.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
        _txtCuenta.AutoCompleteSource = AutoCompleteSource.CustomSource;
        _txtCuenta.AutoCompleteCustomSource = sugerencias;

        _txtCuenta.Leave += (_, _) => ActualizarNombre();
        _txtCargo.TextChanged += (_, _) => ActualizarTotalesDialogo();
        _txtAbono.TextChanged += (_, _) => ActualizarTotalesDialogo();
        _txtCargo.Leave += (_, _) =>
        {
            if (Importe(_txtCargo.Text) > 0) _txtAbono.Text = "";
            ActualizarTotalesDialogo();
        };
        _txtAbono.Leave += (_, _) =>
        {
            if (Importe(_txtAbono.Text) > 0) _txtCargo.Text = "";
            ActualizarTotalesDialogo();
        };

        Tema.Aplicar(this);
        ActualizarTotalesDialogo();
    }

    private static Label Etiqueta(string texto, int x, int y) => new()
    {
        Text = texto, Location = new Point(x, y), AutoSize = true,
        Font = Tema.FB(8F), ForeColor = Tema.Apagado
    };

    private static decimal Importe(string? texto) =>
        decimal.TryParse((texto ?? "").Replace(",", "").Replace("$", "").Trim(),
            System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out var v)
            ? v : 0m;

    private void ActualizarNombre()
    {
        string cta = Cuenta;
        _txtCuenta.Text = cta;
        _nombre = CuentasDisponibles.Todas
            .FirstOrDefault(c => c.Codigo.Equals(cta, StringComparison.OrdinalIgnoreCase))?.Nombre ?? "";
        _lblNombre.Text = _nombre;
    }

    private void ActualizarTotalesDialogo()
    {
        decimal c = _otrosCargos + Importe(_txtCargo.Text);
        decimal a = _otrosAbonos + Importe(_txtAbono.Text);
        _lblTotalCargo.Text = c.ToString("N2");
        _lblTotalAbono.Text = a.ToString("N2");
        _lblDiferencia.Text = (c - a).ToString("N2");
        _lblDiferencia.ForeColor = c == a ? Tema.Tinta : Tema.Grafito;
    }

    private void Aceptar()
    {
        ActualizarNombre();
        string cta = Cuenta;
        if (cta.Length == 0)
        {
            MessageBox.Show(this, "Captura la cuenta del movimiento.", "Movimiento",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            _txtCuenta.Focus();
            return;
        }

        var catalogo = CuentasDisponibles.Todas;
        if (catalogo.Count > 0 &&
            !catalogo.Any(c => c.Codigo.Equals(cta, StringComparison.OrdinalIgnoreCase)))
        {
            var r = MessageBox.Show(this, $"La cuenta '{cta}' no está en el catálogo.\n¿Guardar de todos modos?",
                "Movimiento", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
            if (r != DialogResult.Yes)
            {
                _txtCuenta.Focus();
                return;
            }
        }

        decimal cargo = Importe(_txtCargo.Text);
        decimal abono = Importe(_txtAbono.Text);
        if (cargo < 0 || abono < 0)
        {
            MessageBox.Show(this, "Los importes no pueden ser negativos.", "Movimiento",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        if (cargo == 0 && abono == 0)
        {
            MessageBox.Show(this, "Captura un cargo o un abono mayor a cero.", "Movimiento",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            _txtCargo.Focus();
            return;
        }
        if (cargo > 0 && abono > 0)
        {
            MessageBox.Show(this, "Un movimiento no puede tener cargo y abono al mismo tiempo.", "Movimiento",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            _txtCargo.Focus();
            return;
        }

        Cargo = cargo;
        Abono = abono;
        DialogResult = DialogResult.OK;
        Close();
    }
}
