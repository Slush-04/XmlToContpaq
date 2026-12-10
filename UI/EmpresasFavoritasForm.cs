using System.Data;

namespace XmlToContpaqi;

/// <summary>
/// Selecciona que empresas del ADD aparecen como favoritas en el Visor XML.
/// Consulta el ADD (solo lectura) y guarda las elegidas en la configuracion local.
/// </summary>
public sealed class EmpresasFavoritasForm : Form
{
    private readonly DataTable _dt = new();
    private readonly HashSet<string> _favoritas;
    private DataGridView _grid = null!;
    private TextBox _txtFiltro = null!;
    private Label _lblEstado = null!;
    private Button _btnGuardar = null!, _btnRecargar = null!;
    private bool _cargando;

    /// <summary>Empresas favoritas al cerrar con Guardar.</summary>
    public List<AddEmpresa> Favoritas { get; private set; } = new();

    public EmpresasFavoritasForm()
    {
        _favoritas = new HashSet<string>(
            VisorOrigenConfig.Favoritas.Select(e => e.Guid), StringComparer.OrdinalIgnoreCase);

        Text = "Empresas favoritas del ADD";
        ClientSize = new Size(820, 600);
        MinimumSize = new Size(680, 480);
        StartPosition = FormStartPosition.CenterParent;
        BackColor = Tema.Superficie;
        Font = Tema.F(9F);

        _dt.Columns.Add("Favorita", typeof(bool));
        _dt.Columns.Add("Nombre");
        _dt.Columns.Add("Rfc");
        _dt.Columns.Add("Docs", typeof(int));
        _dt.Columns.Add("Guid");

        var pnlTop = new Panel
        {
            Dock = DockStyle.Top,
            Height = 74,
            BackColor = Tema.Papel,
            Padding = new Padding(16, 12, 16, 10)
        };
        Tema.EstilizarTarjeta(pnlTop);

        pnlTop.Controls.Add(new Label
        {
            Text = "Marca las empresas que quieres ver en el Visor XML",
            Location = new Point(16, 10),
            AutoSize = true,
            Font = Tema.FB(11F),
            ForeColor = Tema.Tinta
        });
        pnlTop.Controls.Add(new Label
        {
            Text = "FILTRAR",
            Location = new Point(16, 40),
            AutoSize = true,
            Font = Tema.FB(7.8F),
            ForeColor = Tema.Apagado
        });

        _txtFiltro = new TextBox { Location = new Point(76, 37), Width = 430, Font = Tema.F(9F) };
        _txtFiltro.TextChanged += (_, _) => AplicarFiltro();
        pnlTop.Controls.Add(_txtFiltro);

        _btnRecargar = new Button { Text = "Recargar ADD", Location = new Point(520, 35), Width = 120, Height = 28, FlatStyle = FlatStyle.Flat };
        Tema.EstilizarBoton(_btnRecargar, primario: false);
        _btnRecargar.Click += async (_, _) => await CargarAsync(refrescar: true);
        pnlTop.Controls.Add(_btnRecargar);

        _grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            AutoGenerateColumns = false,
            BackgroundColor = Tema.Papel,
            RowHeadersVisible = false,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            SelectionMode = DataGridViewSelectionMode.CellSelect,
            MultiSelect = false,
            EditMode = DataGridViewEditMode.EditOnEnter
        };

        _grid.Columns.Add(new DataGridViewCheckBoxColumn
        {
            DataPropertyName = "Favorita", Name = "Favorita", HeaderText = "★", Width = 36
        });
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            DataPropertyName = "Nombre", Name = "Nombre", HeaderText = "Empresa", ReadOnly = true,
            AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill
        });
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            DataPropertyName = "Rfc", Name = "Rfc", HeaderText = "RFC", ReadOnly = true, Width = 120
        });
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            DataPropertyName = "Docs", Name = "Docs", HeaderText = "Docs", ReadOnly = true, Width = 70,
            DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleRight }
        });
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            DataPropertyName = "Guid", Name = "Guid", HeaderText = "GUID", ReadOnly = true, Width = 240,
            DefaultCellStyle = new DataGridViewCellStyle { ForeColor = Tema.Apagado, Font = Tema.FM(7.5F) }
        });
        _grid.DataSource = _dt;
        _grid.CellValueChanged += (_, e) =>
        {
            if (e.RowIndex < 0 || _grid.Columns[e.ColumnIndex].Name != "Favorita") return;
            string guid = _grid.Rows[e.RowIndex].Cells["Guid"].Value?.ToString() ?? "";
            if (guid.Length == 0) return;
            if (_grid.Rows[e.RowIndex].Cells["Favorita"].Value is bool b && b) _favoritas.Add(guid);
            else _favoritas.Remove(guid);
        };
        _grid.CurrentCellDirtyStateChanged += (_, _) =>
        {
            if (_grid.IsCurrentCellDirty && _grid.CurrentCell is DataGridViewCheckBoxCell)
                _grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
        };

        var pnlBottom = new Panel { Dock = DockStyle.Bottom, Height = 62, BackColor = Tema.Superficie, Padding = new Padding(16, 14, 16, 10) };
        _lblEstado = new Label
        {
            Dock = DockStyle.Fill,
            Text = "Consultando las empresas del ADD…",
            TextAlign = ContentAlignment.MiddleLeft,
            Font = Tema.F(8.5F),
            ForeColor = Tema.Apagado,
            AutoEllipsis = true
        };

        var flujo = new FlowLayoutPanel
        {
            Dock = DockStyle.Right,
            AutoSize = true,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            BackColor = Tema.Superficie
        };
        var btnCancelar = new Button { Text = "Cancelar", Width = 100, Height = 32, FlatStyle = FlatStyle.Flat };
        Tema.EstilizarBoton(btnCancelar, primario: false);
        btnCancelar.Click += (_, _) => { DialogResult = DialogResult.Cancel; Close(); };

        _btnGuardar = new Button { Text = "Guardar favoritas", Width = 150, Height = 32, FlatStyle = FlatStyle.Flat };
        Tema.EstilizarBoton(_btnGuardar, primario: true);
        _btnGuardar.Click += (_, _) => Guardar();

        flujo.Controls.Add(btnCancelar);
        flujo.Controls.Add(_btnGuardar);
        pnlBottom.Controls.Add(_lblEstado);
        pnlBottom.Controls.Add(flujo);

        Controls.Add(_grid);
        Controls.Add(pnlTop);
        Controls.Add(pnlBottom);

        Tema.Aplicar(this);
        Shown += async (_, _) => await CargarAsync();
    }

    private async Task CargarAsync(bool refrescar = false)
    {
        if (_cargando) return;
        _cargando = true;
        _btnGuardar.Enabled = false;
        _btnRecargar.Enabled = false;
        Cursor = Cursors.WaitCursor;
        _lblEstado.Text = "Consultando las empresas del ADD…";
        try
        {
            var lista = await VisorOrigenConfig.CatalogoAddAsync(refrescar);
            _dt.Rows.Clear();

            var agregadas = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var e in lista.OrderBy(e => e.Nombre, StringComparer.OrdinalIgnoreCase))
            {
                if (!agregadas.Add(e.Guid)) continue;
                _dt.Rows.Add(_favoritas.Contains(e.Guid), e.Nombre, e.Rfc, e.Docs, e.Guid);
            }

            // Conserva favoritas que el ADD ya no reporte (por si el servidor no responde).
            foreach (var fav in VisorOrigenConfig.Favoritas)
            {
                if (!agregadas.Add(fav.Guid)) continue;
                _dt.Rows.Add(true, fav.Nombre, fav.Rfc, 0, fav.Guid);
            }

            AplicarFiltro();
            _lblEstado.Text = $"Empresas del ADD: {lista.Count}. Favoritas: {_favoritas.Count}.";
            _lblEstado.ForeColor = Tema.Apagado;
        }
        catch (Exception ex)
        {
            _lblEstado.Text = ex.Message;
            _lblEstado.ForeColor = Tema.Tinta;
        }
        finally
        {
            _cargando = false;
            _btnGuardar.Enabled = true;
            _btnRecargar.Enabled = true;
            Cursor = Cursors.Default;
        }
    }

    private void AplicarFiltro()
    {
        string q = _txtFiltro.Text.Trim().Replace("'", "''");
        try
        {
            _dt.DefaultView.RowFilter = q.Length == 0
                ? ""
                : $"[Nombre] LIKE '%{q}%' OR [Rfc] LIKE '%{q}%' OR [Guid] LIKE '%{q}%'";
        }
        catch { _dt.DefaultView.RowFilter = ""; }
    }

    private void Guardar()
    {
        _grid.EndEdit();
        Favoritas = _dt.Rows.Cast<DataRow>()
            .Where(r => r.Field<bool>("Favorita"))
            .Select(r => new AddEmpresa
            {
                Guid = r["Guid"]?.ToString() ?? "",
                Nombre = r["Nombre"]?.ToString() ?? "",
                Rfc = r["Rfc"]?.ToString() ?? "",
                Docs = r["Docs"] is int d ? d : 0
            })
            .Where(e => e.Guid.Length > 0)
            .ToList();

        VisorOrigenConfig.GuardarFavoritas(Favoritas);
        DialogResult = DialogResult.OK;
        Close();
    }
}
