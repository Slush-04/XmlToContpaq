namespace XmlToContpaqi;

/// <summary>
/// Mantiene en memoria el catálogo de cuentas importado desde CONTPAQi y lo
/// ofrece como autocompletado en las columnas de cuenta de toda la aplicación.
/// </summary>
public static class CuentasDisponibles
{
    private static List<CuentaCatalogo> _cuentas = new();
    private static readonly List<AutoCompleteStringCollection> _fuentes = new();
    private static bool _cargado;

    public static IReadOnlyList<CuentaCatalogo> Todas
    {
        get
        {
            if (!_cargado) Recargar();
            return _cuentas;
        }
    }

    /// <summary>Vuelve a leer el catálogo desde SQLite y refresca los autocompletados.</summary>
    public static void Recargar()
    {
        try
        {
            _cuentas = DbService.ObtenerCatalogo();
        }
        catch
        {
            _cuentas = new List<CuentaCatalogo>();
        }
        _cargado = true;

        var sugerencias = ConstruirSugerencias();
        lock (_fuentes)
        {
            foreach (var fuente in _fuentes)
            {
                fuente.Clear();
                if (sugerencias.Length > 0) fuente.AddRange(sugerencias);
            }
        }
    }

    /// <summary>Texto sugerido para una cuenta: "código · nombre".</summary>
    public static string Etiqueta(CuentaCatalogo c) =>
        string.IsNullOrWhiteSpace(c.Nombre) ? c.Codigo : $"{c.Codigo} · {c.Nombre}";

    public static string[] ConstruirSugerencias() =>
        _cuentas
            .Where(c => !string.IsNullOrWhiteSpace(c.Codigo))
            .OrderBy(c => c.Codigo, StringComparer.OrdinalIgnoreCase)
            .Select(Etiqueta)
            .ToArray();

    /// <summary>Abre el buscador común con F4 o doble clic sobre un campo de cuenta.</summary>
    public static void Habilitar(TextBox textBox)
    {
        _ = Todas;
        var fuente = new AutoCompleteStringCollection();
        lock (_fuentes) _fuentes.Add(fuente);
        textBox.Disposed += (_, _) =>
        {
            lock (_fuentes) _fuentes.Remove(fuente);
        };
        var inicial = ConstruirSugerencias();
        if (inicial.Length > 0) fuente.AddRange(inicial);
        textBox.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
        textBox.AutoCompleteSource = AutoCompleteSource.CustomSource;
        textBox.AutoCompleteCustomSource = fuente;
        if (string.IsNullOrWhiteSpace(textBox.PlaceholderText))
            textBox.PlaceholderText = "Cuenta · F4 o doble clic para buscar";

        void Buscar()
        {
            var seleccionada = SelectorCuentaForm.Abrir(textBox.FindForm(), textBox.Text);
            if (seleccionada == null) return;
            textBox.Text = seleccionada.Codigo;
            textBox.SelectionStart = textBox.TextLength;
        }

        textBox.KeyDown += (_, e) =>
        {
            if (e.KeyCode != Keys.F4) return;
            Buscar();
            e.Handled = true;
            e.SuppressKeyPress = true;
        };
        textBox.MouseDoubleClick += (_, _) => Buscar();
    }

    /// <summary>
    /// Activa el autocompletado del catálogo en una o varias columnas de texto de un grid.
    /// Al confirmar la celda se guarda únicamente el código (sin " · nombre").
    /// </summary>
    public static void Habilitar(DataGridView grid, params string[] columnas)
    {
        if (columnas.Length == 0) return;

        var objetivo = new HashSet<string>(columnas, StringComparer.OrdinalIgnoreCase);
        foreach (var columna in grid.Columns.Cast<DataGridViewColumn>())
            if (objetivo.Contains(columna.Name))
                columna.HeaderCell.ToolTipText = "Doble clic o F4 para buscar una cuenta del catálogo";
        var fuente = new AutoCompleteStringCollection();

        lock (_fuentes)
        {
            _fuentes.Add(fuente);
        }

        grid.Disposed += (_, _) =>
        {
            lock (_fuentes)
            {
                _fuentes.Remove(fuente);
            }
        };

        if (!_cargado) Recargar();
        var inicial = ConstruirSugerencias();
        if (inicial.Length > 0) fuente.AddRange(inicial);

        grid.EditingControlShowing += (_, e) =>
        {
            if (grid.CurrentCell == null) return;
            string col = grid.Columns[grid.CurrentCell.ColumnIndex].Name;
            if (!objetivo.Contains(col)) return;

            if (e.Control is TextBox tb)
            {
                tb.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                tb.AutoCompleteSource = AutoCompleteSource.CustomSource;
                tb.AutoCompleteCustomSource = fuente;
            }
        };

        grid.CellParsing += (_, e) =>
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0) return;
            string col = grid.Columns[e.ColumnIndex].Name;
            if (!objetivo.Contains(col)) return;
            if (e.Value is string s && s.Contains(" · ", StringComparison.Ordinal))
            {
                e.Value = s[..s.IndexOf(" · ", StringComparison.Ordinal)].Trim();
                e.ParsingApplied = true;
            }
            else if (e.Value is string t)
            {
                e.Value = t.Trim();
                e.ParsingApplied = true;
            }
        };

        grid.CellDoubleClick += (_, e) =>
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0 ||
                !objetivo.Contains(grid.Columns[e.ColumnIndex].Name)) return;
            ElegirCuentaEnCelda(grid);
        };

        grid.KeyDown += (_, e) =>
        {
            if (e.KeyCode != Keys.F4 || grid.CurrentCell == null ||
                !objetivo.Contains(grid.Columns[grid.CurrentCell.ColumnIndex].Name)) return;
            ElegirCuentaEnCelda(grid);
            e.Handled = true;
        };

        grid.EditingControlShowing += (_, e) =>
        {
            if (grid.CurrentCell == null ||
                !objetivo.Contains(grid.Columns[grid.CurrentCell.ColumnIndex].Name) ||
                e.Control is not TextBox tb) return;

            KeyEventHandler buscar = (_, args) =>
            {
                if (args.KeyCode != Keys.F4) return;
                ElegirCuentaEnCelda(grid);
                args.Handled = true;
                args.SuppressKeyPress = true;
            };
            if (tb.Tag is KeyEventHandler anterior) tb.KeyDown -= anterior;
            tb.Tag = buscar;
            tb.KeyDown += buscar;
        };
    }

    private static void ElegirCuentaEnCelda(DataGridView grid)
    {
        var celda = grid.CurrentCell;
        if (celda == null || celda.RowIndex < 0) return;
        string actual = celda.EditedFormattedValue?.ToString() ?? celda.Value?.ToString() ?? "";
        var cuenta = SelectorCuentaForm.Abrir(grid.FindForm(), actual);
        if (cuenta == null) return;

        grid.EndEdit();
        grid.CurrentCell = celda;
        if (grid.BeginEdit(true) && grid.EditingControl is TextBox editor)
        {
            editor.Text = cuenta.Codigo;
            grid.EndEdit(); // dispara CellEndEdit para las pantallas que guardan al terminar la edición
        }
        else
        {
            celda.Value = cuenta.Codigo;
        }
        foreach (string columnaNombre in new[] { "Nombre", "NombreCuenta" })
        {
            if (grid.Columns.Contains(columnaNombre))
                grid.Rows[celda.RowIndex].Cells[columnaNombre].Value = cuenta.Nombre;
        }
    }

    /// <summary>Devuelve el código limpio si el usuario escribió/pegó "código · nombre".</summary>
    public static string SoloCodigo(string? valor)
    {
        string s = (valor ?? "").Trim();
        int sep = s.IndexOf(" · ", StringComparison.Ordinal);
        return sep > 0 ? s[..sep].Trim() : s;
    }
}
