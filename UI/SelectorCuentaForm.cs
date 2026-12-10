namespace XmlToContpaqi;

/// <summary>Buscador común del catálogo para elegir una cuenta por código o nombre.</summary>
public sealed class SelectorCuentaForm : Form
{
    private readonly TextBox _buscar = new();
    private readonly ListBox _resultados = new();
    private readonly IReadOnlyList<CuentaCatalogo> _cuentas;

    public CuentaCatalogo? CuentaSeleccionada => _resultados.SelectedItem as CuentaCatalogo;

    public SelectorCuentaForm(string? consultaInicial = null)
    {
        _cuentas = CuentasDisponibles.Todas;
        Text = "Buscar cuenta del catálogo";
        ClientSize = new Size(560, 470);
        MinimumSize = new Size(460, 360);
        StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.Sizable;
        ShowInTaskbar = false;
        BackColor = Tema.Superficie;
        Font = Tema.F(9F);

        Controls.Add(new Label
        {
            Text = "Busca por código o nombre y selecciona una cuenta",
            Location = new Point(18, 16), AutoSize = true,
            ForeColor = Tema.Apagado, Font = Tema.F(9F)
        });

        _buscar.Location = new Point(18, 44);
        _buscar.Size = new Size(524, 28);
        _buscar.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
        _buscar.PlaceholderText = "Código o nombre de la cuenta...";
        _buscar.Font = Tema.F(10F);
        Controls.Add(_buscar);

        _resultados.Location = new Point(18, 82);
        _resultados.Size = new Size(524, 322);
        _resultados.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
        _resultados.IntegralHeight = false;
        _resultados.Font = Tema.F(9.5F);
        Controls.Add(_resultados);

        var btnCancelar = new Button
        {
            Text = "Cancelar", Location = new Point(322, 420), Size = new Size(100, 32),
            Anchor = AnchorStyles.Bottom | AnchorStyles.Right, FlatStyle = FlatStyle.Flat
        };
        Tema.EstilizarBoton(btnCancelar, primario: false);
        btnCancelar.Click += (_, _) => { DialogResult = DialogResult.Cancel; Close(); };

        var btnElegir = new Button
        {
            Text = "Elegir cuenta", Location = new Point(432, 420), Size = new Size(110, 32),
            Anchor = AnchorStyles.Bottom | AnchorStyles.Right, FlatStyle = FlatStyle.Flat
        };
        Tema.EstilizarBoton(btnElegir, primario: true);
        btnElegir.Click += (_, _) => Elegir();
        Controls.Add(btnCancelar);
        Controls.Add(btnElegir);
        AcceptButton = btnElegir;
        CancelButton = btnCancelar;

        _buscar.TextChanged += (_, _) => Filtrar();
        _buscar.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Down && _resultados.Items.Count > 0)
            {
                _resultados.Focus();
                _resultados.SelectedIndex = 0;
                e.Handled = true;
            }
            else if (e.KeyCode == Keys.Enter && _resultados.Items.Count == 1)
            {
                _resultados.SelectedIndex = 0;
                Elegir();
                e.Handled = true;
            }
        };
        _resultados.DoubleClick += (_, _) => Elegir();
        _resultados.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Enter) { Elegir(); e.Handled = true; }
        };

        _buscar.Text = consultaInicial ?? "";
        Filtrar();
        Tema.Aplicar(this);
        Shown += (_, _) => { _buscar.Focus(); _buscar.SelectAll(); };
    }

    public static CuentaCatalogo? Abrir(IWin32Window? owner, string? consultaInicial = null)
    {
        using var dlg = new SelectorCuentaForm(consultaInicial);
        return dlg.ShowDialog(owner) == DialogResult.OK ? dlg.CuentaSeleccionada : null;
    }

    private void Filtrar()
    {
        string consulta = _buscar.Text.Trim();
        IEnumerable<CuentaCatalogo> coincidencias = _cuentas
            .Where(c => !string.IsNullOrWhiteSpace(c.Codigo));
        if (consulta.Length > 0)
            coincidencias = coincidencias.Where(c =>
                c.Codigo.Contains(consulta, StringComparison.OrdinalIgnoreCase) ||
                c.Nombre.Contains(consulta, StringComparison.OrdinalIgnoreCase));

        _resultados.BeginUpdate();
        try
        {
            _resultados.Items.Clear();
            foreach (var cuenta in coincidencias.OrderBy(c => c.Codigo, StringComparer.OrdinalIgnoreCase))
                _resultados.Items.Add(cuenta);
            if (_resultados.Items.Count > 0) _resultados.SelectedIndex = 0;
        }
        finally { _resultados.EndUpdate(); }
    }

    private void Elegir()
    {
        if (CuentaSeleccionada == null) return;
        DialogResult = DialogResult.OK;
        Close();
    }
}
