using System.Data;

namespace XmlToContpaqi;

/// <summary>
/// Diálogo para importar el catálogo de cuentas exportado desde CONTPAQi
/// (CSV/TXT/TSV o pegado directamente desde Excel), con vista previa.
/// </summary>
public sealed class ImportarCatalogoForm : Form
{
    private readonly TextBox _txtDatos;
    private readonly DataGridView _grid;
    private readonly DataTable _dt;
    private readonly CheckBox _chkReemplazar;
    private readonly Label _lblResumen;
    private readonly Label _lblAdvertencias;
    private readonly Button _btnImportar;
    private readonly System.Windows.Forms.Timer _timer;

    private ResultadoImportacionCatalogo _resultado = new();

    public ImportarCatalogoForm()
    {
        Text = "Importar catálogo de cuentas desde CONTPAQi";
        StartPosition = FormStartPosition.CenterParent;
        Size = new Size(1020, 760);
        MinimumSize = new Size(860, 620);
        BackColor = Tema.Superficie;
        Font = Tema.F(9.5F);
        ShowIcon = false;

        _dt = new DataTable();
        _dt.Columns.Add("Incluir", typeof(bool));
        _dt.Columns.Add("Codigo");
        _dt.Columns.Add("Nombre");
        _dt.Columns.Add("Naturaleza");
        _dt.Columns.Add("Nivel", typeof(int));
        _dt.Columns.Add("Padre");

        _timer = new System.Windows.Forms.Timer { Interval = 400 };
        _timer.Tick += (_, _) => { _timer.Stop(); Analizar(); };

        // ---------- Encabezado y captura ----------
        var pnlTop = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Tema.Papel,
            Padding = new Padding(16)
        };
        Tema.EstilizarTarjeta(pnlTop);

        var lblTitulo = new Label
        {
            Text = "IMPORTAR CATÁLOGO DE CUENTAS DESDE CONTPAQi",
            Font = Tema.FB(11F),
            ForeColor = Tema.Tinta,
            AutoSize = true,
            Location = new Point(16, 12)
        };

        var lblAyuda = new Label
        {
            Text = "Exporta el catálogo de CONTPAQi a CSV/TXT, o copia las columnas desde Excel y pégalas aquí con Ctrl+V. " +
                   "También puedes abrir el archivo o arrastrarlo, incluido el exporte nativo de CONTPAQi (cuentas.txt). " +
                   "Se detectan código, nombre, naturaleza, nivel y jerarquía.",
            Font = Tema.F(8.5F),
            ForeColor = Tema.Apagado,
            Location = new Point(16, 38),
            AutoSize = true,
            MaximumSize = new Size(760, 0)
        };

        var btnArchivo = new Button { Text = "Abrir archivo…", Width = 150, Height = 32, Location = new Point(16, 86) };
        Tema.EstilizarBoton(btnArchivo, primario: false);
        btnArchivo.Click += (_, _) => AbrirArchivo();

        var btnLimpiar = new Button { Text = "Limpiar", Width = 100, Height = 32, Location = new Point(174, 86) };
        Tema.EstilizarBoton(btnLimpiar, primario: false);
        btnLimpiar.Click += (_, _) => LimpiarCaptura();

        var lblFormatos = new Label
        {
            Text = "Formatos aceptados: CSV, TXT, TSV, exporte nativo de CONTPAQi o pegado desde Excel.",
            Font = Tema.F(8F),
            ForeColor = Tema.Tenue,
            AutoSize = true,
            Location = new Point(286, 94)
        };

        _txtDatos = new TextBox
        {
            Multiline = true,
            ScrollBars = ScrollBars.Vertical,
            AcceptsReturn = true,
            WordWrap = false,
            Location = new Point(16, 126),
            Size = new Size(930, 76),
            Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
            PlaceholderText = "Pega aquí las cuentas (Ctrl+V)…"
        };
        _txtDatos.TextChanged += (_, _) =>
        {
            _timer.Stop();
            if (string.IsNullOrWhiteSpace(_txtDatos.Text)) { _timer.Stop(); Analizar(); return; }
            _timer.Start();
        };
        _txtDatos.AllowDrop = true;
        _txtDatos.DragEnter += (_, e) =>
        {
            if (e.Data?.GetDataPresent(DataFormats.FileDrop) == true) e.Effect = DragDropEffects.Copy;
        };
        _txtDatos.DragDrop += (_, e) =>
        {
            if (e.Data?.GetData(DataFormats.FileDrop) is string[] rutas && rutas.Length > 0)
                CargarArchivo(rutas[0]);
        };

        _chkReemplazar = new CheckBox
        {
            Text = "Reemplazar todo el catálogo actual con lo que se importe (recomendado)",
            Checked = true,
            AutoSize = true,
            Location = new Point(16, 212),
            ForeColor = Tema.Texto
        };

        _lblResumen = new Label
        {
            Text = "Pega las cuentas o abre un archivo para comenzar.",
            Font = Tema.F(8.5F),
            ForeColor = Tema.Apagado,
            AutoSize = true,
            Location = new Point(16, 238)
        };

        pnlTop.Controls.Add(lblTitulo);
        pnlTop.Controls.Add(lblAyuda);
        pnlTop.Controls.Add(btnArchivo);
        pnlTop.Controls.Add(btnLimpiar);
        pnlTop.Controls.Add(lblFormatos);
        pnlTop.Controls.Add(_txtDatos);
        pnlTop.Controls.Add(_chkReemplazar);
        pnlTop.Controls.Add(_lblResumen);

        // ---------- Vista previa ----------
        var pnlGrid = new Panel { Dock = DockStyle.Fill, BackColor = Tema.Papel, Padding = new Padding(0, 8, 0, 0) };
        Tema.EstilizarTarjeta(pnlGrid);

        _lblAdvertencias = new Label
        {
            Dock = DockStyle.Bottom,
            Height = 26,
            Padding = new Padding(10, 5, 10, 0),
            Font = Tema.F(8F),
            ForeColor = Tema.Apagado,
            AutoEllipsis = true,
            Text = ""
        };

        _grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            AutoGenerateColumns = false,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            RowHeadersVisible = false,
            BackgroundColor = Tema.Papel,
            BorderStyle = BorderStyle.None,
            SelectionMode = DataGridViewSelectionMode.CellSelect,
            MultiSelect = true
        };

        var colIncluir = new DataGridViewCheckBoxColumn
        {
            DataPropertyName = "Incluir",
            Name = "Incluir",
            HeaderText = "Incluir",
            Width = 58,
            SortMode = DataGridViewColumnSortMode.NotSortable
        };
        _grid.Columns.Add(colIncluir);
        _grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Codigo", Name = "Codigo", HeaderText = "Código", Width = 150, ReadOnly = true });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Nombre", Name = "Nombre", HeaderText = "Nombre", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill, ReadOnly = true });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Naturaleza", Name = "Naturaleza", HeaderText = "Naturaleza", Width = 110, ReadOnly = true });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Nivel", Name = "Nivel", HeaderText = "Nivel", Width = 65, ReadOnly = true });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Padre", Name = "Padre", HeaderText = "Cuenta mayor", Width = 150, ReadOnly = true });

        _grid.DataSource = _dt;
        _grid.CurrentCellDirtyStateChanged += (_, _) =>
        {
            if (_grid.IsCurrentCellDirty)
                _grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
        };

        pnlGrid.Controls.Add(_grid);
        pnlGrid.Controls.Add(_lblAdvertencias);

        // ---------- Botones ----------
        var pnlBottom = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.RightToLeft,
            WrapContents = false,
            Padding = new Padding(0, 10, 0, 0)
        };

        _btnImportar = new Button { Text = "Importar cuentas", Width = 165, Height = 34, Enabled = false, Margin = new Padding(8, 0, 0, 0) };
        Tema.EstilizarBoton(_btnImportar, primario: true);
        _btnImportar.Click += (_, _) => Importar();

        var btnCancelar = new Button { Text = "Cancelar", Width = 110, Height = 34, DialogResult = DialogResult.Cancel };
        Tema.EstilizarBoton(btnCancelar, primario: false);

        pnlBottom.Controls.Add(_btnImportar);
        pnlBottom.Controls.Add(btnCancelar);

        // ---------- Raíz ----------
        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            Padding = new Padding(18),
            BackColor = Tema.Superficie
        };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 268));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 54));

        root.Controls.Add(pnlTop, 0, 0);
        root.Controls.Add(pnlGrid, 0, 1);
        root.Controls.Add(pnlBottom, 0, 2);
        Controls.Add(root);

        CancelButton = btnCancelar;
        AcceptButton = _btnImportar;

        Tema.Aplicar(this);
    }

    private void LimpiarCaptura()
    {
        _txtDatos.Clear();
        _lblResumen.Text = "Pega las cuentas o abre un archivo para comenzar.";
        _lblResumen.ForeColor = Tema.Apagado;
        _lblAdvertencias.Text = "";
        _btnImportar.Enabled = false;
    }

    private void AbrirArchivo()
    {        using var dlg = new OpenFileDialog
        {
            Filter = "Catálogos (*.csv;*.txt;*.tsv)|*.csv;*.txt;*.tsv|Todos los archivos (*.*)|*.*",
            Title = "Selecciona el catálogo exportado de CONTPAQi"
        };
        if (dlg.ShowDialog(this) == DialogResult.OK)
            CargarArchivo(dlg.FileName);
    }

    private void CargarArchivo(string ruta)
    {
        try
        {
            _txtDatos.Text = CatalogoImportService.LeerArchivo(ruta);
            _txtDatos.SelectionStart = 0;
            _txtDatos.SelectionLength = 0;
            Analizar();
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"No se pudo leer el archivo:\n{ex.Message}", "Importar catálogo", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void Analizar()
    {
        _resultado = CatalogoImportService.Parsear(_txtDatos.Text);

        _dt.Rows.Clear();
        foreach (var c in _resultado.Cuentas)
            _dt.Rows.Add(true, c.Codigo, c.Nombre, c.Naturaleza, c.Nivel, c.Padre);

        int n = _resultado.Cuentas.Count;
        if (string.IsNullOrWhiteSpace(_txtDatos.Text))
        {
            _lblResumen.Text = "Pega las cuentas o abre un archivo para comenzar.";
            _lblResumen.ForeColor = Tema.Apagado;
        }
        else if (n == 0)
        {
            _lblResumen.Text = "No se detectaron cuentas. Revisa que el archivo tenga una columna con el código de cuenta.";
            _lblResumen.ForeColor = Tema.Tinta;
        }
        else
        {
            _lblResumen.Text = $"{n} cuentas detectadas: {_resultado.Mayores} mayor(es) y {_resultado.Subcuentas} subcuenta(s). " +
                               $"Columnas: {_resultado.ColumnasDetectadas}.";
            _lblResumen.ForeColor = Tema.Texto;
        }

        _lblAdvertencias.Text = string.Join("  ·  ", _resultado.Advertencias);
        _btnImportar.Enabled = n > 0;
    }

    private void Importar()
    {
        var seleccion = new List<CuentaCatalogo>();
        foreach (DataRow r in _dt.Rows)
        {
            if (r.RowState == DataRowState.Deleted) continue;
            if (r["Incluir"] is not bool incluir || !incluir) continue;

            string codigo = (r["Codigo"]?.ToString() ?? "").Trim();
            if (codigo.Length == 0) continue;

            seleccion.Add(new CuentaCatalogo
            {
                Codigo = codigo,
                Nombre = (r["Nombre"]?.ToString() ?? "").Trim(),
                Naturaleza = (r["Naturaleza"]?.ToString() ?? "Deudora").Trim(),
                Nivel = r["Nivel"] == DBNull.Value ? 1 : Convert.ToInt32(r["Nivel"]),
                Padre = (r["Padre"]?.ToString() ?? "").Trim()
            });
        }

        if (seleccion.Count == 0)
        {
            MessageBox.Show(this, "No hay cuentas seleccionadas para importar.", "Importar catálogo", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        bool reemplazar = _chkReemplazar.Checked;
        string detalle = reemplazar
            ? $"Se REEMPLAZARÁ todo el catálogo actual por {seleccion.Count} cuenta(s)."
            : $"Se agregarán/actualizarán {seleccion.Count} cuenta(s), conservando las existentes.";

        if (MessageBox.Show(this, detalle + "\n\n¿Continuar?", "Importar catálogo",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
            return;

        try
        {
            if (reemplazar) DbService.ReemplazarCatalogo(seleccion);
            else DbService.GuardarCatalogoLote(seleccion);

            CuentasDisponibles.Recargar();

            MessageBox.Show(this,
                $"Catálogo importado: {seleccion.Count} cuenta(s).\n\nYa están disponibles en el autocompletado de pólizas, reglas y cuentas por RFC.",
                "Importación completada", MessageBoxButtons.OK, MessageBoxIcon.Information);

            DialogResult = DialogResult.OK;
            Close();
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"No se pudo guardar el catálogo:\n{ex.Message}", "Importar catálogo", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
}
