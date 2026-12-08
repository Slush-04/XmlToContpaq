namespace XmlToContpaqi;

public sealed class SelectorClientesForm : Form
{
    public ClienteInfo? ClienteElegido { get; private set; }

    private ListBox _lst = null!;
    private TextBox _txtBuscar = null!;
    private Label _lblDetalle = null!;
    private Label _lblResultados = null!;
    private Label _lblVacio = null!;
    private Button _btnEntrar = null!;
    private Button _btnEditar = null!;
    private Button _btnEliminar = null!;
    private List<ClienteInfo> _todos = new();

    [System.Runtime.InteropServices.DllImport("user32.dll")]
    private static extern bool SetForegroundWindow(IntPtr hWnd);

    protected override CreateParams CreateParams
    {
        get
        {
            var cp = base.CreateParams;
            cp.ExStyle |= 0x00040000; // WS_EX_APPWINDOW: asegura que aparezca en la barra de tareas
            return cp;
        }
    }

    public SelectorClientesForm()
    {
        Text = "XmlToContpaqi · Seleccionar cliente";
        StartPosition = FormStartPosition.CenterScreen;
        ShowInTaskbar = true;
        Size = new Size(780, 620);
        MinimumSize = new Size(700, 500);
        Font = Tema.F(9.5F);
        BackColor = Tema.Papel;

        var lblT = new Label
        {
            Text = "Tu espacio de trabajo",
            Font = Tema.FB(19F),
            ForeColor = Tema.Tinta,
            Dock = DockStyle.Top, Height = 58, TextAlign = ContentAlignment.MiddleLeft,
            Padding = new Padding(24, 10, 0, 0)
        };
        var lblS = new Label
        {
            Text = "Selecciona un cliente para continuar con sus XML, cuentas y pólizas.\n" +
                   "La información de cada cliente se guarda por separado.",
            Font = Tema.F(9F),
            ForeColor = Tema.Apagado,
            Dock = DockStyle.Top, Height = 50, Padding = new Padding(26, 0, 24, 0)
        };

        _txtBuscar = new TextBox { Dock = DockStyle.Top, Font = Tema.F(11F),
            PlaceholderText = "Buscar por nombre, RFC o carpeta…", AccessibleName = "Buscar cliente", TabIndex = 0 };
        _txtBuscar.TextChanged += (_, _) => Filtrar();
        _txtBuscar.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Escape) { _txtBuscar.Clear(); e.SuppressKeyPress = true; }
            if (e.KeyCode == Keys.Down && _lst.Items.Count > 0) { _lst.Focus(); e.SuppressKeyPress = true; }
        };

        _lst = new ListBox
        {
            Dock = DockStyle.Fill, Font = Tema.F(11F),
            DisplayMember = "Nombre", ValueMember = "Id", BorderStyle = BorderStyle.FixedSingle,
            IntegralHeight = false, AccessibleName = "Clientes disponibles", TabIndex = 1
        };
        _lst.DoubleClick += (_, _) => Entrar();
        _lst.SelectedIndexChanged += (_, _) => MostrarDetalle();

        _lblResultados = new Label { Dock = DockStyle.Top, Height = 34,
            TextAlign = ContentAlignment.MiddleLeft, Font = Tema.FB(8.5F), ForeColor = Tema.Apagado };
        _lblVacio = new Label { Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleCenter,
            Font = Tema.F(11F), ForeColor = Tema.Apagado, Visible = false };
        var listaHost = new Panel { Dock = DockStyle.Fill, Padding = new Padding(1) };
        Tema.EstilizarTarjeta(listaHost);
        listaHost.Controls.Add(_lst);
        listaHost.Controls.Add(_lblVacio);

        _lblDetalle = new Label
        {
            Dock = DockStyle.Bottom,
            Height = 52,
            Padding = new Padding(8, 6, 8, 0),
            Font = Tema.F(8.5F),
            ForeColor = Tema.Apagado,
            AutoEllipsis = true,
            Text = "Sin cliente seleccionado."
        };
        Tema.LineaInferior(_lblDetalle, Tema.Borde);

        var pnlBot = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom, Height = 68, FlowDirection = FlowDirection.RightToLeft,
            WrapContents = false,
            Padding = new Padding(18, 14, 18, 14), BackColor = Tema.Papel
        };
        Tema.LineaSuperior(pnlBot, Tema.Borde);
        var btnEntrar = _btnEntrar = new Button { Text = "Abrir cliente", Width = 118, Height = 36, BackColor = Tema.Papel, ForeColor = Tema.Tinta, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand, Font = Tema.FB(9.5F) };
        Tema.EstilizarBoton(btnEntrar, primario: true);
        btnEntrar.Click += (_, _) => Entrar();

        var btnNuevo = new Button { Text = "Nuevo", Width = 82, Height = 34, BackColor = Tema.Papel, ForeColor = Tema.Tinta, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand };
        Tema.EstilizarBoton(btnNuevo, primario: false);
        btnNuevo.Click += (_, _) => Nuevo();

        var btnEditar = _btnEditar = new Button { Text = "Editar", Width = 82, Height = 34, BackColor = Tema.Papel, ForeColor = Tema.Tinta, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand };
        Tema.EstilizarBoton(btnEditar, primario: false);
        btnEditar.Click += (_, _) => Editar();

        var btnEliminar = _btnEliminar = new Button { Text = "Eliminar", Width = 88, Height = 34, BackColor = Tema.Papel, ForeColor = Tema.Tinta, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand };
        Tema.EstilizarBoton(btnEliminar, primario: false);
        btnEliminar.Click += (_, _) => Eliminar();

        var btnContpaq = new Button { Text = "Empresas CONTPAQi", Width = 148, Height = 34, BackColor = Tema.Papel, ForeColor = Tema.Tinta, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand };
        Tema.EstilizarBoton(btnContpaq, primario: false);
        btnContpaq.Click += (_, _) => ImportarContpaq();

        var btnTema = new Button
        {
            Text = Tema.ModoOscuro ? "☀ Modo claro" : "◐ Modo oscuro",
            Width = 118,
            Height = 34,
            BackColor = Tema.Papel,
            ForeColor = Tema.Tinta,
            FlatStyle = FlatStyle.Flat,
            Cursor = Cursors.Hand
        };
        Tema.EstilizarBoton(btnTema, primario: false);
        btnTema.Click += (_, _) =>
        {
            Tema.AlternarModo();
            TemaPreferencia.Guardar(Tema.ModoOscuro);
            btnTema.Text = Tema.ModoOscuro ? "☀ Modo claro" : "◐ Modo oscuro";
        };

        pnlBot.Controls.Add(btnEntrar);
        pnlBot.Controls.Add(btnEditar);
        pnlBot.Controls.Add(btnTema);

        var pnlGestion = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 48,
            WrapContents = false, Padding = new Padding(0, 6, 0, 0) };
        btnNuevo.Text = "Nuevo cliente";
        btnNuevo.Width = 116;
        pnlGestion.Controls.Add(btnNuevo);
        pnlGestion.Controls.Add(btnContpaq);
        pnlGestion.Controls.Add(btnEliminar);

        var pnlC = new Panel { Dock = DockStyle.Fill, Padding = new Padding(24, 10, 24, 10) };
        pnlC.Controls.Add(listaHost);
        pnlC.Controls.Add(_lblDetalle);
        pnlC.Controls.Add(_lblResultados);
        pnlC.Controls.Add(_txtBuscar);
        pnlC.Controls.Add(pnlGestion);

        Controls.Add(pnlC);
        Controls.Add(pnlBot);
        Controls.Add(lblS);
        Controls.Add(lblT);

        Tema.Aplicar(this);
        foreach (var button in new[] { btnEntrar, btnNuevo, btnEditar, btnEliminar, btnContpaq, btnTema })
        {
            button.AutoSize = true;
            button.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            button.MinimumSize = new Size(0, 36);
        }
        AcceptButton = btnEntrar;

        Shown += (_, _) =>
        {
            TopMost = true;
            BringToFront();
            Activate();
            SetForegroundWindow(Handle);
            TopMost = false;
            _txtBuscar.Focus();
        };

        Recargar();
    }

    private void Recargar()
    {
        string? idPrevio = Sel()?.Id;
        _todos = ClienteService.Listar().OrderBy(c => c.Nombre).ToList();
        Filtrar();
        if (idPrevio != null)
        {
            var item = _lst.Items.Cast<ClienteInfo>()
                .FirstOrDefault(c => c.Id.Equals(idPrevio, StringComparison.OrdinalIgnoreCase));
            if (item != null) _lst.SelectedItem = item;
        }
    }

    private void Filtrar()
    {
        string q = (_txtBuscar.Text ?? "").Trim().ToUpperInvariant();
        _lst.Items.Clear();
        foreach (var c in _todos)
        {
            if (q.Length == 0 ||
                c.Nombre.ToUpperInvariant().Contains(q) ||
                (c.Rfc ?? "").ToUpperInvariant().Contains(q) ||
                (c.CarpetaContpaq ?? "").ToUpperInvariant().Contains(q))
                _lst.Items.Add(c);
        }
        if (_lst.Items.Count > 0 && _lst.SelectedIndex < 0) _lst.SelectedIndex = 0;
        _lblResultados.Text = $"{_lst.Items.Count} de {_todos.Count} clientes";
        _lblVacio.Text = _todos.Count == 0
            ? "Agrega tu primer cliente\nUsa «Nuevo cliente» o importa una empresa de CONTPAQi."
            : "No hay clientes que coincidan\nPrueba con otro nombre o RFC.";
        _lblVacio.Visible = _lst.Items.Count == 0;
        _lst.Visible = _lst.Items.Count > 0;
        MostrarDetalle();
    }

    private ClienteInfo? Sel() => _lst.SelectedItem as ClienteInfo;

    private void MostrarDetalle()
    {
        var c = Sel();
        _btnEntrar.Enabled = _btnEditar.Enabled = _btnEliminar.Enabled = c != null;
        if (c == null)
        {
            _lblDetalle.Text = "Sin cliente seleccionado.";
            return;
        }

        string rfc = string.IsNullOrWhiteSpace(c.Rfc) ? "sin RFC" : c.Rfc;
        _lblDetalle.Text = string.IsNullOrWhiteSpace(c.CarpetaContpaq)
            ? $"{rfc}  ·  Sin empresa de CONTPAQi vinculada. Usa «Editar» o «Empresas CONTPAQi» para enlazarla."
            : $"{rfc}\nCONTPAQi: {c.CarpetaContpaq}";
    }

    private void Entrar()
    {
        var c = Sel();
        if (c == null) { MessageBox.Show(this, "Selecciona o crea un cliente primero.", "Clientes", MessageBoxButtons.OK, MessageBoxIcon.Information); return; }
        ClienteElegido = c;
        DialogResult = DialogResult.OK;
        Close();
    }

    private void Nuevo()
    {
        using var f = new EditarClienteForm(null);
        if (f.ShowDialog(this) == DialogResult.OK) Recargar();
    }

    private void Editar()
    {
        var c = Sel();
        if (c == null) return;
        using var f = new EditarClienteForm(c);
        if (f.ShowDialog(this) == DialogResult.OK) Recargar();
    }

    private void ImportarContpaq()
    {
        using var f = new EmpresasContpaqForm();
        if (f.ShowDialog(this) == DialogResult.OK)
        {
            Recargar();
            _lblDetalle.Text = $"{f.ClientesCreados} empresa(s) de CONTPAQi importada(s).";
        }
    }

    private void Eliminar()
    {
        var c = Sel();
        if (c == null) return;
        string extra = string.IsNullOrWhiteSpace(c.CarpetaContpaq)
            ? ""
            : "\n\nLa carpeta de CONTPAQi NO se borra ni se modifica.";
        var r = MessageBox.Show(this, $"¿Eliminar al cliente '{c.Nombre}'?\n\nSe borrará su base de datos y sus XMLs. Esta acción no se puede deshacer.{extra}",
            "Eliminar cliente", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
        if (r == DialogResult.Yes)
        {
            try { ClienteService.Eliminar(c.Id); Recargar(); }
            catch (Exception ex) { MessageBox.Show(this, ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error); }
        }
    }
}

public sealed class EditarClienteForm : Form
{
    private static readonly ContpaqEmpresa SinEmpresa = new("(Sin empresa de CONTPAQi)", "");

    private readonly ClienteInfo? _original;
    private TextBox _txtNombre = null!;
    private TextBox _txtRfc = null!;
    private TextBox _txtCarpeta = null!;
    private ComboBox _cmbEmpresa = null!;
    private string _carpetaActual = "";
    private List<AddEmpresa>? _catalogoAdd;

    public EditarClienteForm(ClienteInfo? original)
    {
        _original = original;
        _carpetaActual = ContpaqEmpresaService.NormalizarRuta(original?.CarpetaContpaq);

        Text = original == null ? "Nuevo cliente" : "Editar cliente";
        StartPosition = FormStartPosition.CenterParent;
        Size = new Size(478, 408);
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false; MinimizeBox = false;
        Font = Tema.F(9.5F);
        BackColor = Tema.Papel;

        var lblN = new Label { Text = "NOMBRE DEL CLIENTE", Location = new Point(24, 20), AutoSize = true, Font = Tema.FB(8F), ForeColor = Tema.Apagado };
        _txtNombre = new TextBox { Location = new Point(24, 42), Width = 414, Text = original?.Nombre ?? "" };
        var lblR = new Label { Text = "RFC (OPCIONAL)", Location = new Point(24, 76), AutoSize = true, Font = Tema.FB(8F), ForeColor = Tema.Apagado };
        _txtRfc = new TextBox { Location = new Point(24, 98), Width = 414, Text = original?.Rfc ?? "", CharacterCasing = CharacterCasing.Upper };

        var lblE = new Label { Text = "EMPRESA DE CONTPAQI (OPCIONAL)", Location = new Point(24, 132), AutoSize = true, Font = Tema.FB(8F), ForeColor = Tema.Apagado };

        _cmbEmpresa = new ComboBox
        {
            Location = new Point(24, 154),
            Width = 300,
            DropDownStyle = ComboBoxStyle.DropDownList,
            DisplayMember = nameof(ContpaqEmpresa.Nombre),
            ValueMember = nameof(ContpaqEmpresa.Carpeta)
        };
        var btnExaminar = new Button
        {
            Text = "Examinar…",
            Location = new Point(332, 152),
            Width = 106,
            Height = 28,
            FlatStyle = FlatStyle.Flat,
            Cursor = Cursors.Hand
        };
        Tema.EstilizarBoton(btnExaminar, primario: false);
        btnExaminar.Click += (_, _) => ExaminarCarpeta();

        _txtCarpeta = new TextBox
        {
            Location = new Point(24, 188),
            Width = 414,
            ReadOnly = true,
            Text = _carpetaActual
        };

        var lblHint = new Label
        {
            Text = "Solo se guarda el enlace a la carpeta de la empresa. CONTPAQi conserva sus archivos intactos.\n" +
                   "Si eliges una empresa y no tienes RFC, se intentará sugerir con el catálogo del ADD.",
            Location = new Point(24, 216),
            Size = new Size(414, 40),
            Font = Tema.F(8F),
            ForeColor = Tema.Apagado
        };

        var btnOk = new Button { Text = "Guardar", Location = new Point(222, 300), Width = 110, Height = 34, BackColor = Tema.Papel, ForeColor = Tema.Tinta, FlatStyle = FlatStyle.Flat, DialogResult = DialogResult.None };
        Tema.EstilizarBoton(btnOk, primario: true);
        btnOk.Click += (_, _) => Guardar();
        var btnCancel = new Button { Text = "Cancelar", Location = new Point(338, 300), Width = 100, Height = 34, BackColor = Tema.Papel, ForeColor = Tema.Tinta, FlatStyle = FlatStyle.Flat, DialogResult = DialogResult.Cancel };
        Tema.EstilizarBoton(btnCancel, primario: false);

        Controls.Add(lblN); Controls.Add(_txtNombre);
        Controls.Add(lblR); Controls.Add(_txtRfc);
        Controls.Add(lblE); Controls.Add(_cmbEmpresa); Controls.Add(btnExaminar);
        Controls.Add(_txtCarpeta); Controls.Add(lblHint);
        Controls.Add(btnOk); Controls.Add(btnCancel);

        Tema.Aplicar(this);
        AcceptButton = btnOk;
        CancelButton = btnCancel;

        CargarEmpresas();
        _cmbEmpresa.SelectedIndexChanged += (_, _) => EmpresaSeleccionada();
        Shown += async (_, _) => await CargarCatalogoAddAsync();
    }

    private void CargarEmpresas()
    {
        _cmbEmpresa.Items.Clear();
        _cmbEmpresa.Items.Add(SinEmpresa);

        foreach (var empresa in ContpaqEmpresaService.Listar())
            _cmbEmpresa.Items.Add(empresa);

        ContpaqEmpresa seleccion = SinEmpresa;
        if (_carpetaActual.Length > 0)
        {
            var encontrada = _cmbEmpresa.Items.OfType<ContpaqEmpresa>()
                .FirstOrDefault(e => ContpaqEmpresaService.MismaRuta(e.Carpeta, _carpetaActual));
            if (encontrada != null)
            {
                seleccion = encontrada;
            }
            else
            {
                // Carpeta elegida manualmente que no está en la lista detectada.
                var manual = new ContpaqEmpresa(
                    $"{ContpaqEmpresaService.NombreDesdeCarpeta(_carpetaActual)}  (manual)",
                    _carpetaActual);
                _cmbEmpresa.Items.Add(manual);
                seleccion = manual;
            }
        }

        _cmbEmpresa.SelectedItem = seleccion;
    }

    private void EmpresaSeleccionada()
    {
        if (_cmbEmpresa.SelectedItem is not ContpaqEmpresa empresa || empresa.Carpeta.Length == 0)
        {
            _carpetaActual = "";
            _txtCarpeta.Text = "";
            return;
        }

        _carpetaActual = empresa.Carpeta;
        _txtCarpeta.Text = empresa.Carpeta;

        if (string.IsNullOrWhiteSpace(_txtNombre.Text))
            _txtNombre.Text = empresa.Nombre;

        SugerirRfcSiAplica();
    }

    private void SugerirRfcSiAplica()
    {
        if (_catalogoAdd == null || _carpetaActual.Length == 0) return;
        if (!string.IsNullOrWhiteSpace(_txtRfc.Text)) return;

        string rfc = ContpaqEmpresaService.SugerirRfc(_txtNombre.Text, _catalogoAdd);
        if (rfc.Length > 0) _txtRfc.Text = rfc;
    }

    private async Task CargarCatalogoAddAsync()
    {
        try
        {
            var catalogo = await AddMetadataService.ListarEmpresasAsync();
            if (IsDisposed) return;
            _catalogoAdd = catalogo;
            SugerirRfcSiAplica();

            // Si se eligió una empresa manual y aún no hay nombre/RFC, intenta completar.
            if (_carpetaActual.Length > 0 && string.IsNullOrWhiteSpace(_txtRfc.Text))
            {
                string rfc = ContpaqEmpresaService.SugerirRfc(
                    string.IsNullOrWhiteSpace(_txtNombre.Text)
                        ? ContpaqEmpresaService.NombreDesdeCarpeta(_carpetaActual)
                        : _txtNombre.Text,
                    catalogo);
                if (rfc.Length > 0) _txtRfc.Text = rfc;
            }
        }
        catch
        {
            // El catálogo del ADD es opcional: sin él se captura el RFC a mano.
        }
    }

    private void ExaminarCarpeta()
    {
        using var dlg = new FolderBrowserDialog
        {
            Description = "Selecciona la carpeta de la empresa de CONTPAQi.",
            SelectedPath = Directory.Exists(_carpetaActual)
                ? _carpetaActual
                : (Directory.Exists(ContpaqEmpresaService.CarpetaBase)
                    ? ContpaqEmpresaService.CarpetaBase
                    : @"C:\Compac\Empresas"),
            ShowNewFolderButton = false
        };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;

        _carpetaActual = ContpaqEmpresaService.NormalizarRuta(dlg.SelectedPath);
        _txtCarpeta.Text = _carpetaActual;

        var detectada = _cmbEmpresa.Items.OfType<ContpaqEmpresa>()
            .FirstOrDefault(e => ContpaqEmpresaService.MismaRuta(e.Carpeta, _carpetaActual));
        if (detectada != null)
        {
            _cmbEmpresa.SelectedItem = detectada;
        }
        else
        {
            var manual = new ContpaqEmpresa(
                $"{ContpaqEmpresaService.NombreDesdeCarpeta(_carpetaActual)}  (manual)",
                _carpetaActual);
            _cmbEmpresa.Items.Add(manual);
            _cmbEmpresa.SelectedItem = manual;
        }

        if (string.IsNullOrWhiteSpace(_txtNombre.Text))
            _txtNombre.Text = ContpaqEmpresaService.NombreDesdeCarpeta(_carpetaActual);
    }

    private void Guardar()
    {
        try
        {
            if (_original == null)
                ClienteService.Crear(_txtNombre.Text, _txtRfc.Text, _carpetaActual);
            else
                ClienteService.Renombrar(_original, _txtNombre.Text, _txtRfc.Text, _carpetaActual);
            DialogResult = DialogResult.OK;
            Close();
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.Message, "Cliente", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }
}
