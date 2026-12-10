using System.ComponentModel;

namespace XmlToContpaqi;

/// <summary>
/// Lista las empresas que CONTPAQi tiene en su carpeta de datos y permite
/// darlas de alta como clientes de XmlToContpaqi. Cada cliente queda enlazado
/// a la carpeta de la empresa, sin copiarla ni modificarla.
/// </summary>
public sealed class EmpresasContpaqForm : Form
{
    private sealed class FilaEmpresa : INotifyPropertyChanged
    {
        private bool _incluir;
        private string _nombre = "";
        private string _rfc = "";

        public bool Incluir
        {
            get => _incluir;
            set { if (_incluir == value) return; _incluir = value; Notificar(nameof(Incluir)); }
        }

        public string Nombre
        {
            get => _nombre;
            set { if (_nombre == value) return; _nombre = value ?? ""; Notificar(nameof(Nombre)); }
        }

        public string Rfc
        {
            get => _rfc;
            set { if (_rfc == value) return; _rfc = value ?? ""; Notificar(nameof(Rfc)); }
        }

        public string Carpeta { get; init; } = "";

        /// <summary>Nombre del cliente que ya usa esta carpeta (vacío si está disponible).</summary>
        public string ClienteVinculado { get; init; } = "";

        public string Estado => ClienteVinculado.Length == 0
            ? "Disponible"
            : $"Ya vinculada · {ClienteVinculado}";

        public event PropertyChangedEventHandler? PropertyChanged;

        private void Notificar(string propiedad) =>
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propiedad));
    }

    private readonly BindingList<FilaEmpresa> _filas = new();
    private readonly BindingSource _origen = new();

    private Label _lblResumen = null!;
    private Label _lblAdd = null!;
    private DataGridView _grid = null!;
    private Button _btnImportar = null!;
    private Button _btnOcultar = null!;
    private Button _btnVerOcultas = null!;
    private CancellationTokenSource? _cts;

    public int ClientesCreados { get; private set; }

    public EmpresasContpaqForm()
    {
        Text = "Empresas de CONTPAQi";
        StartPosition = FormStartPosition.CenterParent;
        Size = new Size(980, 620);
        MinimumSize = new Size(900, 500);
        Font = Tema.F(9.5F);
        BackColor = Tema.Papel;

        var lblT = new Label
        {
            Text = "Empresas detectadas en CONTPAQi",
            Font = Tema.FB(17F),
            ForeColor = Tema.Tinta,
            Dock = DockStyle.Top,
            Height = 40,
            TextAlign = ContentAlignment.MiddleLeft,
            Padding = new Padding(24, 8, 0, 0)
        };
        var lblS = new Label
        {
            Text = "XmlToContpaqi lee las mismas carpetas de empresa que CONTPAQi. " +
                   "Al importar solo se crea el cliente y se guarda el enlace: la carpeta original no se copia ni se modifica. " +
                   "Si sobra una carpeta huérfana, usa «Ocultar carpeta»; no se borra nada de CONTPAQi.",
            Font = Tema.F(8.5F),
            ForeColor = Tema.Apagado,
            Dock = DockStyle.Top,
            Height = 38,
            Padding = new Padding(26, 0, 24, 0)
        };

        _lblResumen = new Label
        {
            Dock = DockStyle.Top,
            Height = 24,
            Padding = new Padding(26, 0, 24, 0),
            Font = Tema.FB(8.5F),
            ForeColor = Tema.Tinta,
            AutoEllipsis = true
        };

        _lblAdd = new Label
        {
            Dock = DockStyle.Top,
            Height = 24,
            Padding = new Padding(26, 0, 24, 0),
            Font = Tema.F(8F),
            ForeColor = Tema.Apagado,
            AutoEllipsis = true,
            Text = "Consultando el catálogo del ADD para sugerir RFC…"
        };

        _grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            AutoGenerateColumns = false,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AllowUserToResizeRows = false,
            MultiSelect = false,
            SelectionMode = DataGridViewSelectionMode.CellSelect,
            RowHeadersVisible = false,
            BackgroundColor = Tema.Superficie,
            BorderStyle = BorderStyle.None,
            AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None
        };
        Tema.EstilizarGrid(_grid);

        _grid.Columns.Add(new DataGridViewCheckBoxColumn
        {
            HeaderText = "Incluir",
            DataPropertyName = nameof(FilaEmpresa.Incluir),
            Width = 62,
            SortMode = DataGridViewColumnSortMode.NotSortable
        });
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            HeaderText = "Empresa (editable)",
            DataPropertyName = nameof(FilaEmpresa.Nombre),
            AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
            FillWeight = 34,
            MinimumWidth = 180
        });
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            HeaderText = "RFC (editable)",
            DataPropertyName = nameof(FilaEmpresa.Rfc),
            Width = 130,
            MaxInputLength = 13
        });
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            HeaderText = "Carpeta de CONTPAQi",
            DataPropertyName = nameof(FilaEmpresa.Carpeta),
            ReadOnly = true,
            AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
            FillWeight = 40,
            MinimumWidth = 190
        });
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            HeaderText = "Estado",
            DataPropertyName = nameof(FilaEmpresa.Estado),
            ReadOnly = true,
            AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
            FillWeight = 28,
            MinimumWidth = 150
        });

        _grid.DataBindingComplete += (_, _) =>
        {
            foreach (DataGridViewRow row in _grid.Rows)
            {
                if (row.DataBoundItem is FilaEmpresa f && f.ClienteVinculado.Length > 0)
                {
                    row.ReadOnly = true;
                    row.DefaultCellStyle.ForeColor = Tema.Apagado;
                }
            }
        };
        _grid.CurrentCellDirtyStateChanged += (_, _) =>
        {
            if (_grid.IsCurrentCellDirty && _grid.CurrentCell is DataGridViewCheckBoxCell)
                _grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
        };
        _grid.CellValueChanged += (_, e) =>
        {
            if (e.RowIndex >= 0) ActualizarResumen();
        };
        _grid.SelectionChanged += (_, _) => ActualizarAcciones();
        _grid.CurrentCellChanged += (_, _) => ActualizarAcciones();

        var pnlBot = new Panel
        {
            Dock = DockStyle.Bottom,
            Height = 66,
            Padding = new Padding(24, 14, 24, 14),
            BackColor = Tema.Papel
        };
        Tema.LineaSuperior(pnlBot, Tema.Borde);

        var btnTodas = new Button { Text = "Todas", Width = 90, Height = 34, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand, Location = new Point(24, 16) };
        Tema.EstilizarBoton(btnTodas, primario: false);
        btnTodas.Click += (_, _) => MarcarTodas(true);

        var btnNinguna = new Button { Text = "Ninguna", Width = 100, Height = 34, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand, Location = new Point(122, 16) };
        Tema.EstilizarBoton(btnNinguna, primario: false);
        btnNinguna.Click += (_, _) => MarcarTodas(false);

        _btnOcultar = new Button
        {
            Text = "Ocultar carpeta",
            Width = 135,
            Height = 34,
            FlatStyle = FlatStyle.Flat,
            Cursor = Cursors.Hand,
            Location = new Point(230, 16),
            Enabled = false
        };
        Tema.EstilizarBoton(_btnOcultar, primario: false);
        _btnOcultar.Click += (_, _) => OcultarSeleccionada();

        _btnVerOcultas = new Button
        {
            Text = "Ver ocultas",
            Width = 145,
            Height = 34,
            FlatStyle = FlatStyle.Flat,
            Cursor = Cursors.Hand,
            Location = new Point(373, 16)
        };
        Tema.EstilizarBoton(_btnVerOcultas, primario: false);
        _btnVerOcultas.Click += async (_, _) => await VerOcultasAsync();

        var btnCancelar = new Button
        {
            Text = "Cancelar",
            Width = 100,
            Height = 34,
            FlatStyle = FlatStyle.Flat,
            Cursor = Cursors.Hand,
            DialogResult = DialogResult.Cancel,
            Anchor = AnchorStyles.Top | AnchorStyles.Right
        };
        Tema.EstilizarBoton(btnCancelar, primario: false);

        _btnImportar = new Button
        {
            Text = "Importar seleccionadas",
            Width = 190,
            Height = 34,
            FlatStyle = FlatStyle.Flat,
            Cursor = Cursors.Hand,
            Anchor = AnchorStyles.Top | AnchorStyles.Right
        };
        Tema.EstilizarBoton(_btnImportar, primario: true);
        _btnImportar.Click += (_, _) => Importar();

        pnlBot.Controls.Add(btnTodas);
        pnlBot.Controls.Add(btnNinguna);
        pnlBot.Controls.Add(_btnOcultar);
        pnlBot.Controls.Add(_btnVerOcultas);
        pnlBot.Controls.Add(btnCancelar);
        pnlBot.Controls.Add(_btnImportar);

        Controls.Add(_grid);
        Controls.Add(pnlBot);
        Controls.Add(_lblAdd);
        Controls.Add(_lblResumen);
        Controls.Add(lblS);
        Controls.Add(lblT);

        Tema.Aplicar(this);
        AcceptButton = _btnImportar;
        CancelButton = btnCancelar;

        pnlBot.Resize += (_, _) => AjustarBotones();
        Load += (_, _) => AjustarBotones();

        Shown += async (_, _) => await CargarAsync();
        FormClosed += (_, _) => { try { _cts?.Cancel(); } catch { } };
    }

    private void AjustarBotones()
    {
        var padre = _btnImportar.Parent;
        if (padre == null) return;
        _btnImportar.Left = padre.ClientSize.Width - _btnImportar.Width - 24;
        var cancelar = padre.Controls.OfType<Button>()
            .FirstOrDefault(b => b.DialogResult == DialogResult.Cancel);
        if (cancelar != null) cancelar.Left = _btnImportar.Left - cancelar.Width - 8;
    }

    private async Task CargarAsync()
    {
        _cts?.Cancel();
        _cts = new CancellationTokenSource();
        var ct = _cts.Token;

        _grid.DataSource = null;
        _filas.Clear();


        var existentes = ClienteService.Listar();
        foreach (var empresa in ContpaqEmpresaService.Listar())
        {
            var vinculado = existentes.FirstOrDefault(c =>
                ContpaqEmpresaService.MismaRuta(c.CarpetaContpaq, empresa.Carpeta));

            _filas.Add(new FilaEmpresa
            {
                Incluir = vinculado == null,
                Nombre = vinculado?.Nombre ?? empresa.Nombre,
                Rfc = vinculado?.Rfc ?? "",
                Carpeta = empresa.Carpeta,
                ClienteVinculado = vinculado?.Nombre ?? ""
            });
        }

        _origen.DataSource = _filas;
        _grid.DataSource = _origen;
        ActualizarResumen();
        ActualizarOcultas();
        ActualizarAcciones();

        if (_filas.Count == 0)
        {
            _lblAdd.Text = "No se encontraron empresas. Revisa la carpeta base en Configuración y Base de datos.";
            return;
        }

        _lblAdd.Text = "Consultando el catálogo del ADD para sugerir RFC…";

        try
        {
            var catalogo = await AddMetadataService.ListarEmpresasAsync(ct: ct);
            if (ct.IsCancellationRequested || IsDisposed) return;

            int sugeridos = 0;
            foreach (var fila in _filas)
            {
                if (fila.ClienteVinculado.Length > 0 || fila.Rfc.Length > 0) continue;
                string rfc = ContpaqEmpresaService.SugerirRfc(fila.Nombre, catalogo);
                if (rfc.Length == 0) continue;
                fila.Rfc = rfc;
                sugeridos++;
            }

            _lblAdd.Text = catalogo.Count == 0
                ? "El catálogo del ADD no devolvió empresas. Puedes capturar el RFC manualmente."
                : $"RFC sugeridos con {catalogo.Count} empresa(s) del ADD ({sugeridos} coincidencias). Revísalos antes de importar.";
        }
        catch (OperationCanceledException) { }
        catch
        {
            if (IsDisposed) return;
            _lblAdd.Text = "No se pudo consultar el catálogo del ADD. " +
                           "Las empresas se pueden importar igual; captura el RFC manualmente si lo necesitas.";
        }
    }

    private void ActualizarResumen()
    {
        int total = _filas.Count;
        int vinculadas = _filas.Count(f => f.ClienteVinculado.Length > 0);
        int seleccionadas = _filas.Count(f => f.Incluir && f.ClienteVinculado.Length == 0);

        _lblResumen.Text = total == 0
            ? "Sin empresas detectadas."
            : $"{total} empresa(s) en CONTPAQi · {vinculadas} ya vinculada(s) · {seleccionadas} por importar";
        _btnImportar.Enabled = seleccionadas > 0;
        _btnImportar.Text = seleccionadas > 0
            ? $"Importar {seleccionadas}"
            : "Importar seleccionadas";
    }

    private void ActualizarAcciones()
    {
        if (_btnOcultar is null) return;

        var fila = _grid.CurrentRow?.DataBoundItem as FilaEmpresa;
        _btnOcultar.Enabled = fila != null && fila.ClienteVinculado.Length == 0;
    }

    private void ActualizarOcultas()
    {
        int ocultas = ContpaqEmpresaService.ContarOcultas();
        _btnVerOcultas.Text = ocultas > 0 ? $"Ver ocultas ({ocultas})" : "Ver ocultas";
        _btnVerOcultas.Enabled = ocultas > 0;
    }

    private void OcultarSeleccionada()
    {
        if (_grid.CurrentRow?.DataBoundItem is not FilaEmpresa fila) return;

        if (fila.ClienteVinculado.Length > 0)
        {
            MessageBox.Show(this,
                $"«{fila.Nombre}» ya está vinculada a un cliente y no se oculta.",
                "Empresas CONTPAQi", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        var respuesta = MessageBox.Show(this,
            $"¿Ocultar «{fila.Nombre}» del importador?\n\n" +
            "No se borra nada de CONTPAQi ni de la carpeta: solo dejará de aparecer en esta lista.\n" +
            "Puedes restaurarla con «Ver ocultas».",
            "Empresas CONTPAQi", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

        if (respuesta != DialogResult.Yes) return;

        ContpaqEmpresaService.OcultarCarpeta(fila.Carpeta);
        _filas.Remove(fila);
        ActualizarResumen();
        ActualizarOcultas();
        ActualizarAcciones();
    }

    private async Task VerOcultasAsync()
    {
        var ocultas = ContpaqEmpresaService.Listar(incluirOcultas: true)
            .Where(e => ContpaqEmpresaService.EstaOculta(e.Carpeta))
            .ToList();

        if (ocultas.Count == 0)
        {
            MessageBox.Show(this, "No hay carpetas ocultas.",
                "Empresas CONTPAQi", MessageBoxButtons.OK, MessageBoxIcon.Information);
            ActualizarOcultas();
            return;
        }

        string detalle = string.Join("\n", ocultas.Take(20).Select(e => $"• {e.Nombre}"));
        if (ocultas.Count > 20) detalle += $"\n… y {ocultas.Count - 20} más.";

        var respuesta = MessageBox.Show(this,
            $"Carpetas ocultas ({ocultas.Count}):\n\n{detalle}\n\n¿Quieres volver a mostrarlas todas?",
            "Empresas CONTPAQi", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

        if (respuesta != DialogResult.Yes) return;

        ContpaqEmpresaService.RestaurarCarpetasOcultas();
        await CargarAsync();
    }

    private void MarcarTodas(bool incluir)
    {
        foreach (var fila in _filas)
        {
            if (fila.ClienteVinculado.Length > 0) continue;
            fila.Incluir = incluir;
        }
        _grid.Refresh();
        ActualizarResumen();
    }

    private void Importar()
    {
        _grid.EndEdit();

        var elegidas = _filas
            .Where(f => f.Incluir && f.ClienteVinculado.Length == 0)
            .ToList();

        if (elegidas.Count == 0)
        {
            MessageBox.Show(this, "Marca al menos una empresa para importar.",
                "Empresas CONTPAQi", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        var errores = new List<string>();
        int creados = 0;

        foreach (var fila in elegidas)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(fila.Nombre))
                    throw new InvalidOperationException("El nombre de la empresa está vacío.");

                ClienteService.CrearDesdeContpaq(fila.Nombre, fila.Rfc, fila.Carpeta);
                creados++;
            }
            catch (Exception ex)
            {
                errores.Add($"• {fila.Nombre}: {ex.Message}");
            }
        }

        if (errores.Count > 0)
        {
            MessageBox.Show(this,
                $"Se importaron {creados} empresa(s).\n\nNo se pudieron importar {errores.Count}:\n\n" +
                string.Join("\n", errores.Take(20)) +
                (errores.Count > 20 ? $"\n… y {errores.Count - 20} más." : ""),
                "Empresas CONTPAQi", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        if (creados == 0) return;

        ClientesCreados = creados;
        DialogResult = DialogResult.OK;
        Close();
    }
}
