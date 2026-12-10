using System.Data;

namespace XmlToContpaqi;

/// <summary>
/// Antes de exportar: captura referencia y observaciones. Puede aplicarlas a todos
/// los asientos o una por una.
/// </summary>
public sealed class ReferenciaObservacionesForm : Form
{
    private readonly RadioButton _rbTodos = new() { Text = "Aplicar la misma referencia y observación a todos", AutoSize = true };
    private readonly RadioButton _rbUno = new() { Text = "Capturar una referencia y observación por asiento", AutoSize = true };
    private readonly TextBox _txtReferencia = new();
    private readonly TextBox _txtObservacion = new();
    private readonly DataGridView _grid = new();
    private readonly DataTable _dt = new();
    private readonly List<AsientoManual> _asientos;

    public bool AplicarCambios { get; private set; }

    public ReferenciaObservacionesForm(IReadOnlyList<AsientoManual> asientos)
    {
        _asientos = asientos.ToList();
        Text = "Referencia y observaciones de movimientos TXT";
        ClientSize = new Size(920, 560);
        MinimumSize = new Size(760, 460);
        StartPosition = FormStartPosition.CenterParent;
        BackColor = Tema.Superficie;
        Font = Tema.F(9F);

        Controls.Add(new Label
        {
            Text = "REFERENCIA Y OBSERVACIONES", Location = new Point(24, 16), AutoSize = true,
            Font = Tema.FB(8F), ForeColor = Tema.Apagado
        });
        Controls.Add(new Label
        {
            Text = "Solo afecta el TXT: la referencia va al movimiento (máx. 10) y la observación se agrega al concepto. " +
                   "La referencia que muestra el visor del ADD se captura en el siguiente paso cuando hay XML.",
            Location = new Point(24, 36), Size = new Size(860, 36),
            Font = Tema.F(8.5F), ForeColor = Tema.Apagado
        });

        _rbTodos.Location = new Point(24, 78);
        _rbTodos.Checked = true;
        _rbUno.Location = new Point(24, 102);
        _rbTodos.CheckedChanged += (_, _) => ActualizarModo();
        _rbUno.CheckedChanged += (_, _) => ActualizarModo();
        Controls.Add(_rbTodos);
        Controls.Add(_rbUno);

        Controls.Add(new Label { Text = "REFERENCIA", Location = new Point(24, 138), AutoSize = true, Font = Tema.FB(8F), ForeColor = Tema.Apagado });
        _txtReferencia.Location = new Point(24, 158);
        _txtReferencia.Width = 240;
        _txtReferencia.MaxLength = 10;
        _txtReferencia.PlaceholderText = "Ej. PROV-2026";
        Controls.Add(_txtReferencia);

        Controls.Add(new Label { Text = "OBSERVACIONES", Location = new Point(284, 138), AutoSize = true, Font = Tema.FB(8F), ForeColor = Tema.Apagado });
        _txtObservacion.Location = new Point(284, 158);
        _txtObservacion.Width = 600;
        _txtObservacion.MaxLength = 100;
        _txtObservacion.PlaceholderText = "Ej. Provisión de facturas de septiembre";
        Controls.Add(_txtObservacion);

        _dt.Columns.Add("Asiento", typeof(string));
        _dt.Columns.Add("Referencia", typeof(string));
        _dt.Columns.Add("Observacion", typeof(string));
        foreach (var a in _asientos)
        {
            string referencia = a.Lineas.FirstOrDefault()?.Referencia ?? "";
            _dt.Rows.Add($"{a.Folio} · {a.Concepto}", referencia, a.Observacion);
        }

        _grid.Location = new Point(24, 206);
        _grid.Size = new Size(860, 290);
        _grid.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Bottom;
        _grid.AutoGenerateColumns = false;
        _grid.BackgroundColor = Tema.Papel;
        _grid.RowHeadersVisible = false;
        _grid.AllowUserToAddRows = false;
        _grid.AllowUserToDeleteRows = false;
        _grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        _grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Asiento", HeaderText = "Asiento", Width = 330, ReadOnly = true });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Referencia", HeaderText = "Referencia", Width = 150, MaxInputLength = 10 });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Observacion", HeaderText = "Observación", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill, MaxInputLength = 100 });
        _grid.DataSource = _dt;
        Controls.Add(_grid);

        var btnCancelar = new Button { Text = "Cancelar", Location = new Point(620, 512), Size = new Size(120, 34), FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand };
        Tema.EstilizarBoton(btnCancelar, primario: false);
        btnCancelar.Click += (_, _) => { DialogResult = DialogResult.Cancel; Close(); };
        var btnSinCambios = new Button { Text = "Continuar sin cambiar TXT", Location = new Point(400, 512), Size = new Size(205, 34), FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand };
        Tema.EstilizarBoton(btnSinCambios, primario: false);
        btnSinCambios.Click += (_, _) => { AplicarCambios = false; DialogResult = DialogResult.OK; Close(); };
        var btnAplicar = new Button { Text = "Aplicar y continuar", Location = new Point(724, 512), Size = new Size(160, 34), FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand };
        Tema.EstilizarBoton(btnAplicar, primario: true);
        btnAplicar.Click += (_, _) => Aplicar();
        Controls.Add(btnCancelar);
        Controls.Add(btnSinCambios);
        Controls.Add(btnAplicar);
        AcceptButton = btnAplicar;
        CancelButton = btnCancelar;

        Tema.Aplicar(this);
        ActualizarModo();
    }

    private void ActualizarModo()
    {
        bool todos = _rbTodos.Checked;
        _txtReferencia.Enabled = todos;
        _txtObservacion.Enabled = todos;
        _grid.ReadOnly = todos;
        _grid.DefaultCellStyle.BackColor = todos ? Tema.Superficie2 : Tema.Papel;
    }

    private void Aplicar()
    {
        _grid.EndEdit();
        if (_rbTodos.Checked)
        {
            string referencia = _txtReferencia.Text.Trim();
            string observacion = _txtObservacion.Text.Trim();
            foreach (var a in _asientos)
            {
                if (referencia.Length > 0)
                    foreach (var lin in a.Lineas) lin.Referencia = referencia;
                a.Observacion = observacion;
            }
        }
        else
        {
            for (int i = 0; i < _asientos.Count && i < _dt.Rows.Count; i++)
            {
                string referencia = (_dt.Rows[i]["Referencia"]?.ToString() ?? "").Trim();
                string observacion = (_dt.Rows[i]["Observacion"]?.ToString() ?? "").Trim();
                if (referencia.Length > 10) referencia = referencia[..10];
                if (observacion.Length > 100) observacion = observacion[..100];
                if (referencia.Length > 0)
                    foreach (var lin in _asientos[i].Lineas) lin.Referencia = referencia;
                _asientos[i].Observacion = observacion;
            }
        }

        AplicarCambios = true;
        DialogResult = DialogResult.OK;
        Close();
    }
}
