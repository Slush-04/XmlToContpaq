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

    /// <summary>
    /// Activa el autocompletado del catálogo en una o varias columnas de texto de un grid.
    /// Al confirmar la celda se guarda únicamente el código (sin " · nombre").
    /// </summary>
    public static void Habilitar(DataGridView grid, params string[] columnas)
    {
        if (columnas.Length == 0) return;

        var objetivo = new HashSet<string>(columnas, StringComparer.OrdinalIgnoreCase);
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
    }

    /// <summary>Devuelve el código limpio si el usuario escribió/pegó "código · nombre".</summary>
    public static string SoloCodigo(string? valor)
    {
        string s = (valor ?? "").Trim();
        int sep = s.IndexOf(" · ", StringComparison.Ordinal);
        return sep > 0 ? s[..sep].Trim() : s;
    }
}
