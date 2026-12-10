namespace XmlToContpaqi;

/// <summary>
/// Ultimo paso de la exportacion: captura la Referencia/Observacion de los XML que se
/// van a exportar y, si el usuario quiere, las escribe en una empresa del ADD.
///
/// Se muestra despues de confirmar la vista previa de polizas. Si el usuario omite el
/// paso, el TXT se genera igual y no se toca el ADD.
/// </summary>
public sealed class ReferenciaExportForm : Form
{
    private readonly IReadOnlyList<AddTrabajo> _trabajos;

    private CheckBox _chkEscribir = null!;
    private ComboBox _cmbEmpresa = null!;
    private Button _btnCargarEmpresas = null!;
    private TextBox _txtReferencia = null!;
    private TextBox _txtObservacion = null!;
    private Label _lblEstado = null!;

    /// <summary>True si el usuario eligio escribir en el ADD.</summary>
    public bool EscribirEnAdd => _chkEscribir.Checked;

    public string EmpresaGuid { get; private set; } = "";
    public string EmpresaNombre { get; private set; } = "";
    public string Referencia { get; private set; } = AddMetadataService.ReferenciaPorDefecto;
    public string Observacion { get; private set; } = "";

    public ReferenciaExportForm(IReadOnlyList<AddTrabajo> trabajos)
    {
        _trabajos = trabajos ?? Array.Empty<AddTrabajo>();

        Text = "Referencia y observaciones · Exportar";
        ClientSize = new Size(620, 440);
        MinimumSize = new Size(560, 400);
        StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        BackColor = Tema.Superficie;
        Font = Tema.F(9F);

        // -------------------------------------------------------------------
        // Encabezado
        // -------------------------------------------------------------------
        var pnlHeader = new Panel
        {
            Dock = DockStyle.Top,
            Height = 86,
            BackColor = Tema.Papel,
            Padding = new Padding(20, 14, 20, 10)
        };
        Tema.LineaInferior(pnlHeader, Tema.Borde);

        pnlHeader.Controls.Add(new Label
        {
            Text = "Referencia y observaciones del visor ADD",
            Font = Tema.FB(13F),
            ForeColor = Tema.Tinta,
            AutoSize = true,
            Location = new Point(20, 14)
        });
        pnlHeader.Controls.Add(new Label
        {
            Text = $"{_trabajos.Count} XML asociados. Estos campos se muestran en el visor; no cambian la referencia del movimiento TXT.",
            Font = Tema.F(8.7F),
            ForeColor = Tema.Apagado,
            AutoSize = false,
            Size = new Size(575, 34),
            Location = new Point(21, 48)
        });

        // -------------------------------------------------------------------
        // Cuerpo
        // -------------------------------------------------------------------
        var cuerpo = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Tema.Superficie,
            Padding = new Padding(20, 12, 20, 8)
        };

        _chkEscribir = new CheckBox
        {
            Text = "Escribir Referencia del visor y Observaciones en el ADD",
            Checked = true,
            Location = new Point(20, 12),
            AutoSize = true,
            Font = Tema.FB(9F),
            ForeColor = Tema.Texto
        };
        _chkEscribir.CheckedChanged += (_, _) => ActualizarHabilitados();
        cuerpo.Controls.Add(_chkEscribir);

        cuerpo.Controls.Add(Etiqueta("EMPRESA DEL ADD", 20, 46));
        _cmbEmpresa = new ComboBox
        {
            Location = new Point(20, 66),
            Width = 440,
            DropDownStyle = ComboBoxStyle.DropDownList,
            Font = Tema.F(9F)
        };
        cuerpo.Controls.Add(_cmbEmpresa);

        _btnCargarEmpresas = new Button
        {
            Text = "Ver empresas…",
            Location = new Point(470, 64),
            Width = 110,
            Height = 30,
            FlatStyle = FlatStyle.Flat,
            Cursor = Cursors.Hand
        };
        Tema.EstilizarBoton(_btnCargarEmpresas, primario: false);
        _btnCargarEmpresas.Click += async (_, _) => await CargarEmpresasAsync();
        cuerpo.Controls.Add(_btnCargarEmpresas);

        cuerpo.Controls.Add(Etiqueta("REFERENCIA DEL VISOR", 20, 108));
        _txtReferencia = new TextBox
        {
            Location = new Point(20, 128),
            Width = 180,
            Font = Tema.F(9.5F),
            Text = AddMetadataService.ReferenciaPorDefecto,
            PlaceholderText = AddMetadataService.ReferenciaPorDefecto
        };
        cuerpo.Controls.Add(_txtReferencia);

        cuerpo.Controls.Add(Etiqueta("OBSERVACIÓN", 20, 166));
        _txtObservacion = new TextBox
        {
            Location = new Point(20, 186),
            Width = 560,
            Height = 64,
            Multiline = true,
            Font = Tema.F(9.5F),
            PlaceholderText = $"{AddMetadataService.ObservacionProvision} (si se deja vacía)"
        };
        cuerpo.Controls.Add(_txtObservacion);

        _lblEstado = new Label
        {
            Location = new Point(20, 262),
            AutoSize = false,
            Size = new Size(560, 40),
            Font = Tema.F(8.4F),
            ForeColor = Tema.Apagado
        };
        cuerpo.Controls.Add(_lblEstado);

        cuerpo.Controls.Add(new Label
        {
            Text = "Si omites este paso, el TXT se genera igual y el ADD no se modifica.",
            Location = new Point(20, 310),
            AutoSize = true,
            Font = Tema.F(8.3F),
            ForeColor = Tema.Apagado
        });

        // -------------------------------------------------------------------
        // Botones
        // -------------------------------------------------------------------
        var pnlBotones = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            Height = 64,
            FlowDirection = FlowDirection.RightToLeft,
            Padding = new Padding(20, 14, 20, 14),
            BackColor = Tema.Superficie
        };

        var btnOmitir = new Button
        {
            Text = "Omitir y exportar",
            Width = 150,
            Height = 34,
            FlatStyle = FlatStyle.Flat,
            DialogResult = DialogResult.Ignore,
            Cursor = Cursors.Hand
        };
        Tema.EstilizarBoton(btnOmitir, primario: false);

        var btnGuardar = new Button
        {
            Text = "Guardar y exportar",
            Width = 160,
            Height = 34,
            FlatStyle = FlatStyle.Flat,
            Cursor = Cursors.Hand
        };
        Tema.EstilizarBoton(btnGuardar, primario: true);
        btnGuardar.Click += (_, _) => Guardar();

        var btnCancelar = new Button
        {
            Text = "Cancelar",
            Width = 110,
            Height = 34,
            FlatStyle = FlatStyle.Flat,
            DialogResult = DialogResult.Cancel,
            Cursor = Cursors.Hand
        };
        Tema.EstilizarBoton(btnCancelar, primario: false);

        pnlBotones.Controls.Add(btnCancelar);
        pnlBotones.Controls.Add(btnGuardar);
        pnlBotones.Controls.Add(btnOmitir);

        Controls.Add(cuerpo);
        Controls.Add(pnlBotones);
        Controls.Add(pnlHeader);

        Tema.Aplicar(this);
        CargarFavoritas();
        ActualizarHabilitados();
    }

    /// <summary>Carga solo las empresas favoritas (sin consultar el ADD).</summary>
    private void CargarFavoritas()
    {
        _cmbEmpresa.BeginUpdate();
        try
        {
            _cmbEmpresa.Items.Clear();
            foreach (var fav in VisorOrigenConfig.Favoritas)
                _cmbEmpresa.Items.Add(new EmpresaItem(fav));

            string seleccionada = VisorOrigenConfig.EmpresaGuidSeleccionada;
            for (int i = 0; i < _cmbEmpresa.Items.Count; i++)
            {
                if (_cmbEmpresa.Items[i] is EmpresaItem it &&
                    it.Guid.Equals(seleccionada, StringComparison.OrdinalIgnoreCase))
                {
                    _cmbEmpresa.SelectedIndex = i;
                    break;
                }
            }
            if (_cmbEmpresa.SelectedIndex < 0 && _cmbEmpresa.Items.Count > 0)
                _cmbEmpresa.SelectedIndex = 0;
        }
        finally
        {
            _cmbEmpresa.EndUpdate();
        }

        if (_cmbEmpresa.Items.Count == 0)
            _lblEstado.Text = "No hay empresas favoritas. Usa «Ver empresas…» para elegir una del ADD.";
    }

    private async Task CargarEmpresasAsync()
    {
        _btnCargarEmpresas.Enabled = false;
        _cmbEmpresa.Enabled = false;
        Cursor = Cursors.WaitCursor;
        _lblEstado.ForeColor = Tema.Apagado;
        _lblEstado.Text = "Consultando las empresas del ADD…";

        try
        {
            var empresas = await AddMetadataService.ListarEmpresasAsync();
            if (IsDisposed) return;

            string anterior = (_cmbEmpresa.SelectedItem as EmpresaItem)?.Guid ?? "";

            _cmbEmpresa.BeginUpdate();
            try
            {
                _cmbEmpresa.Items.Clear();
                foreach (var e in empresas.OrderBy(e => e.Nombre, StringComparer.OrdinalIgnoreCase))
                    _cmbEmpresa.Items.Add(new EmpresaItem(e));
            }
            finally
            {
                _cmbEmpresa.EndUpdate();
            }

            int idx = -1;
            for (int i = 0; i < _cmbEmpresa.Items.Count; i++)
            {
                if (_cmbEmpresa.Items[i] is EmpresaItem it &&
                    it.Guid.Equals(anterior, StringComparison.OrdinalIgnoreCase))
                { idx = i; break; }
            }
            if (idx < 0) idx = _cmbEmpresa.Items.Count > 0 ? 0 : -1;
            _cmbEmpresa.SelectedIndex = idx;

            _lblEstado.Text = $"Empresas del ADD: {empresas.Count}.";
        }
        catch (Exception ex)
        {
            _lblEstado.ForeColor = Tema.Tinta;
            _lblEstado.Text = "No se pudo consultar el ADD: " + ex.Message;
        }
        finally
        {
            _btnCargarEmpresas.Enabled = true;
            _cmbEmpresa.Enabled = _chkEscribir.Checked;
            Cursor = Cursors.Default;
            ActualizarHabilitados();
        }
    }

    private void ActualizarHabilitados()
    {
        bool escribir = _chkEscribir.Checked;
        _cmbEmpresa.Enabled = escribir;
        _btnCargarEmpresas.Enabled = escribir;
        _txtReferencia.Enabled = escribir;
        _txtObservacion.Enabled = escribir;
    }

    private void Guardar()
    {
        if (!_chkEscribir.Checked)
        {
            DialogResult = DialogResult.Ignore;
            Close();
            return;
        }

        if (_cmbEmpresa.SelectedItem is not EmpresaItem empresa || empresa.Guid.Length == 0)
        {
            MessageBox.Show(this,
                "Elige la empresa del ADD donde se escribirán la Referencia y Observaciones.",
                "Referencia y observaciones", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        EmpresaGuid = empresa.Guid;
        EmpresaNombre = empresa.Nombre;
        Referencia = string.IsNullOrWhiteSpace(_txtReferencia.Text)
            ? AddMetadataService.ReferenciaPorDefecto
            : _txtReferencia.Text.Trim();
        Observacion = _txtObservacion.Text.Trim();

        DialogResult = DialogResult.OK;
        Close();
    }

    private static Label Etiqueta(string texto, int x, int y) => new()
    {
        Text = texto, Location = new Point(x, y), AutoSize = true,
        Font = Tema.FB(8F), ForeColor = Tema.Apagado
    };

    private sealed class EmpresaItem
    {
        public string Guid { get; }
        public string Nombre { get; }
        public string Rfc { get; }

        public EmpresaItem(AddEmpresa e)
        {
            Guid = e.Guid ?? "";
            Nombre = e.Nombre ?? "";
            Rfc = e.Rfc ?? "";
        }

        public override string ToString() =>
            Rfc.Length > 0 ? $"{Nombre} · {Rfc}" : Nombre;
    }
}
