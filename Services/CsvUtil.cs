namespace XmlToContpaqi;

public static class CsvUtil
{
    public static string[] SplitLine(string linea)
    {
        bool inQ = false;
        bool tienePuntoYComa = false;
        foreach (char c in linea)
        {
            if (c == '"') inQ = !inQ;
            else if (!inQ && c == ';') tienePuntoYComa = true;
        }

        char delim = tienePuntoYComa ? ';' : ',';
        var campos = new List<string>();
        var actual = new System.Text.StringBuilder();
        inQ = false;

        for (int i = 0; i < linea.Length; i++)
        {
            char c = linea[i];
            if (inQ)
            {
                if (c == '"')
                {
                    if (i + 1 < linea.Length && linea[i + 1] == '"') { actual.Append('"'); i++; }
                    else inQ = false;
                }
                else actual.Append(c);
            }
            else if (c == '"' && actual.Length == 0) inQ = true;
            else if (c == delim) { campos.Add(actual.ToString()); actual.Clear(); }
            else actual.Append(c);
        }

        campos.Add(actual.ToString());
        return campos.ToArray();
    }

    public static string Escapar(string? campo)
    {
        campo ??= "";
        bool requiere = campo.Contains(',') || campo.Contains(';') || campo.Contains('"') ||
                        campo.Contains('\n') || campo.Contains('\r');
        return requiere ? "\"" + campo.Replace("\"", "\"\"") + "\"" : campo;
    }

    public static string UnirComas(IEnumerable<string?> campos) => string.Join(",", campos.Select(Escapar));

    public static string UnirPuntosYComa(IEnumerable<string?> campos) => string.Join(";", campos.Select(Escapar));
}
