using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace XmlToContpaqi;

/// <summary>
/// Una carpeta de empresa de CONTPAQi tal como la ve el sistema contable.
/// </summary>
public sealed record ContpaqEmpresa(string Nombre, string Carpeta)
{
    public string NombreCarpeta => Path.GetFileName(Carpeta.TrimEnd(
        Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar));

    public override string ToString() => $"{Nombre}  ·  {Carpeta}";
}

/// <summary>
/// Detecta y describe las empresas de CONTPAQi a partir de su carpeta de datos
/// (por omisión C:\Compac\Empresas). No abre la base de datos ni requiere el SDK:
/// usa exactamente las mismas carpetas que CONTPAQi lee para cada empresa.
/// </summary>
public static class ContpaqEmpresaService
{
    private static string? _carpetaBase;

    private static readonly string[] CarpetasSistema =
    {
        "CACDD", "Esquemas", "Idiomas", "Reportes", "ReportesUsuario", "TemplatesReporPAQ",
        "FormasPreimpresas", "Predeterminada", "Visor", "Plantillas", "Templates", "Sistema",
        "Respaldos", "Backup", "Actualizaciones", "Logs", "Temp", "Temporal"
    };

    private static readonly string[] SufijosSocietarios =
    {
        "sa", "s", "a", "sc", "s c", "cv", "rl", "de", "sapi", "sas", "sofom", "enr", "nc",
        "sabr", "s de rl de cv", "s de rl", "sa de cv"
    };

    /// <summary>Carpeta raíz donde CONTPAQi guarda las carpetas de sus empresas.</summary>
    public static string CarpetaBase
    {
        get => _carpetaBase ??= CargarCarpetaBase();
        private set => _carpetaBase = value;
    }

    private static string ArchivoPreferencia => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "XmlToContpaqi", "contpaq_base.txt");

    private static string ArchivoOcultas => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "XmlToContpaqi", "contpaq_empresas_ocultas.txt");

    /// <summary>Guarda una carpeta base distinta para esta instalación.</summary>
    public static void GuardarCarpetaBase(string ruta)
    {
        try
        {
            string limpia = NormalizarRuta(ruta);
            if (limpia.Length == 0) return;
            Directory.CreateDirectory(Path.GetDirectoryName(ArchivoPreferencia)!);
            File.WriteAllText(ArchivoPreferencia, limpia);
            CarpetaBase = limpia;
        }
        catch
        {
            // La detección automática es suficiente si no se puede guardar la preferencia.
        }
    }

    private static string CargarCarpetaBase()
    {
        try
        {
            if (File.Exists(ArchivoPreferencia))
            {
                string guardada = NormalizarRuta(File.ReadAllText(ArchivoPreferencia));
                if (guardada.Length > 0 && Directory.Exists(guardada)) return guardada;
            }
        }
        catch { }

        string? detectada = LeerDirectorioBaseContpaq();
        if (!string.IsNullOrWhiteSpace(detectada) && Directory.Exists(detectada))
            return detectada!;

        string clasica = @"C:\Compac\Empresas";
        if (Directory.Exists(clasica)) return clasica;

        // Ruta relativa a Program Files (algunas instalaciones usan Program Files\Compac).
        foreach (var pf in new[]
                 {
                     Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86),
                     Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles)
                 })
        {
            if (string.IsNullOrWhiteSpace(pf)) continue;
            string cand = Path.Combine(pf, "Compac", "Empresas");
            if (Directory.Exists(cand)) return cand;
        }

        return clasica;
    }

    /// <summary>Carpetas que el usuario decidió ocultar del importador.</summary>
    public static List<string> CarpetasOcultas => CargarOcultas();

    /// <summary>
    /// Oculta una carpeta del listado sin tocar CONTPAQi. Sirve para carpetas
    /// huérfanas que CONTPAQi ya no muestra pero que siguen en disco.
    /// </summary>
    public static void OcultarCarpeta(string ruta)
    {
        string limpia = NormalizarRuta(ruta);
        if (limpia.Length == 0) return;

        var ocultas = CargarOcultas();
        if (ocultas.Any(o => MismaRuta(o, limpia))) return;

        ocultas.Add(limpia);
        GuardarOcultas(ocultas);
    }

    /// <summary>Vuelve a mostrar una carpeta que estaba oculta.</summary>
    public static void MostrarCarpeta(string ruta)
    {
        string limpia = NormalizarRuta(ruta);
        if (limpia.Length == 0) return;

        GuardarOcultas(CargarOcultas().Where(o => !MismaRuta(o, limpia)).ToList());
    }

    /// <summary>Vuelve a mostrar todas las carpetas ocultas.</summary>
    public static void RestaurarCarpetasOcultas() => GuardarOcultas(new List<string>());

    public static bool EstaOculta(string? ruta) =>
        CargarOcultas().Any(oculta => MismaRuta(oculta, ruta));

    /// <summary>Carpetas ocultas que todavía existen en la carpeta base.</summary>
    public static int ContarOcultas(string? carpetaBase = null) =>
        Listar(carpetaBase, incluirOcultas: true).Count(e => EstaOculta(e.Carpeta));

    private static List<string> CargarOcultas()
    {
        try
        {
            if (!File.Exists(ArchivoOcultas)) return new List<string>();

            return File.ReadAllLines(ArchivoOcultas)
                .Select(NormalizarRuta)
                .Where(ruta => ruta.Length > 0)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
        }
        catch
        {
            return new List<string>();
        }
    }

    private static void GuardarOcultas(List<string> rutas)
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(ArchivoOcultas)!);
            File.WriteAllLines(ArchivoOcultas, rutas);
        }
        catch
        {
            // Si no se puede guardar, se conserva el listado completo.
        }
    }

    /// <summary>
    /// Lee directorio.base desde Contpaq.properties (Contabilidad o SDK). Es la
    /// misma ruta que CONTPAQi usa para colocar las carpetas de las empresas.
    /// </summary>
    private static string? LeerDirectorioBaseContpaq()
    {
        foreach (var propiedades in RutasPropiedades())
        {
            try
            {
                if (!File.Exists(propiedades)) continue;
                foreach (string linea in File.ReadLines(propiedades))
                {
                    if (!linea.TrimStart().StartsWith("directorio.base", StringComparison.OrdinalIgnoreCase))
                        continue;

                    int igual = linea.IndexOf('=');
                    if (igual < 0) continue;

                    string valor = linea[(igual + 1)..].Trim().Trim('"');
                    // El archivo escapa las barras invertidas: C:\\Compac\\Empresas\\
                    valor = valor.Replace(@"\\", @"\");
                    valor = NormalizarRuta(valor);
                    if (valor.Length > 0) return valor;
                }
            }
            catch { }
        }
        return null;
    }

    private static IEnumerable<string> RutasPropiedades()
    {
        string pf86 = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86);
        string pf = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);

        foreach (string baseDir in new[] { pf86, pf })
        {
            if (string.IsNullOrWhiteSpace(baseDir)) continue;
            yield return Path.Combine(baseDir, "Compac", "Contabilidad", "Contpaq.properties");
            yield return Path.Combine(baseDir, "Compac", "SDK", "Contpaq.properties");
            yield return Path.Combine(baseDir, "Compac", "Empresas", "Contpaq.properties");
        }
    }

    /// <summary>
    /// Lista las carpetas de empresa encontradas en la carpeta base indicada.
    /// Por omisión excluye las carpetas que el usuario ocultó del importador.
    /// </summary>
    public static List<ContpaqEmpresa> Listar(string? carpetaBase = null, bool incluirOcultas = false)
    {
        string baseDir = NormalizarRuta(string.IsNullOrWhiteSpace(carpetaBase) ? CarpetaBase : carpetaBase);
        var lista = new List<ContpaqEmpresa>();
        if (baseDir.Length == 0 || !Directory.Exists(baseDir)) return lista;

        string[] carpetas;
        try { carpetas = Directory.GetDirectories(baseDir); }
        catch { return lista; }

        var ocultas = incluirOcultas ? new List<string>() : CargarOcultas();
        bool EstaOcultaAhora(string ruta) => ocultas.Any(o => MismaRuta(o, ruta));

        foreach (string dir in carpetas)
        {
            string nombreCarpeta = Path.GetFileName(dir);
            if (EsCarpetaSistema(nombreCarpeta)) continue;
            if (!PareceEmpresa(dir, nombreCarpeta)) continue;
            if (!incluirOcultas && EstaOcultaAhora(dir)) continue;

            lista.Add(new ContpaqEmpresa(NombreDesdeCarpeta(dir), dir));
        }

        // Si una instalación no usa el prefijo "ct", no dejes la lista vacía:
        // muestra las carpetas no sistémicas para que el usuario pueda elegir.
        if (lista.Count == 0)
        {
            foreach (string dir in carpetas)
            {
                string nombreCarpeta = Path.GetFileName(dir);
                if (EsCarpetaSistema(nombreCarpeta)) continue;
                if (!incluirOcultas && EstaOcultaAhora(dir)) continue;
                lista.Add(new ContpaqEmpresa(NombreDesdeCarpeta(dir), dir));
            }
        }

        return lista
            .OrderBy(e => e.Nombre, StringComparer.CurrentCultureIgnoreCase)
            .ThenBy(e => e.Carpeta, StringComparer.CurrentCultureIgnoreCase)
            .ToList();
    }

    /// <summary>Convierte el nombre de la carpeta (ctSOLCOM_DEL_SURESTE) en una etiqueta legible.</summary>
    public static string NombreDesdeCarpeta(string carpeta)
    {
        string nombre = Path.GetFileName(NormalizarRuta(carpeta));
        if (nombre.StartsWith("ct", StringComparison.OrdinalIgnoreCase) && nombre.Length > 2)
            nombre = nombre[2..];

        nombre = nombre.Replace('_', ' ').Trim();
        nombre = Regex.Replace(nombre, @"\s+", " ");
        return nombre.Length == 0 ? Path.GetFileName(carpeta) : nombre;
    }

    /// <summary>Indica si la ruta parece una empresa de CONTPAQi (para avisos y validaciones).</summary>
    public static bool PareceCarpetaEmpresa(string? ruta)
    {
        string limpia = NormalizarRuta(ruta);
        if (limpia.Length == 0 || !Directory.Exists(limpia)) return false;

        string nombre = Path.GetFileName(limpia);
        if (nombre.StartsWith("ct", StringComparison.OrdinalIgnoreCase)) return true;

        return File.Exists(Path.Combine(limpia, "CAC.ini"))
               || File.Exists(Path.Combine(limpia, "MGW10000.dbf"))
               || File.Exists(Path.Combine(limpia, "formula.txt"))
               || Directory.Exists(Path.Combine(limpia, "Emision"));
    }

    /// <summary>Normaliza una ruta para comparar carpetas (soporta rutas UNC).</summary>
    public static string NormalizarRuta(string? ruta)
    {
        if (string.IsNullOrWhiteSpace(ruta)) return "";
        string limpia = ruta.Trim().Trim('"');
        try
        {
            limpia = Path.GetFullPath(limpia);
        }
        catch
        {
            // En rutas de red desconectadas GetFullPath puede fallar; se conserva el texto.
        }

        return limpia.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
    }

    public static bool MismaRuta(string? a, string? b)
    {
        string na = NormalizarRuta(a);
        string nb = NormalizarRuta(b);
        if (na.Length == 0 || nb.Length == 0) return false;
        return string.Equals(na, nb, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Sugiere el RFC de una empresa cruzando su nombre con el catálogo del ADD.
    /// Devuelve vacío cuando no hay una coincidencia razonable.
    /// </summary>
    public static string SugerirRfc(string nombreEmpresa, IEnumerable<AddEmpresa> catalogoAdd)
    {
        AddEmpresa? mejor = null;
        int mejorPuntaje = 0;

        foreach (var add in catalogoAdd)
        {
            if (string.IsNullOrWhiteSpace(add.Rfc)) continue;
            int puntaje = PuntajeCoincidencia(nombreEmpresa, add.Nombre);
            if (puntaje == 0) continue;

            // A igualdad de nombre, prefiere el índice con más documentos (el que
            // realmente se usa) para no enlazar una copia vacía del ADD.
            if (puntaje > mejorPuntaje ||
                (puntaje == mejorPuntaje && mejor != null && add.Docs > mejor.Docs))
            {
                mejor = add;
                mejorPuntaje = puntaje;
            }
        }

        return mejorPuntaje > 0 ? (mejor?.Rfc ?? "").Trim().ToUpperInvariant() : "";
    }

    /// <summary>Puntaje de coincidencia tolerante a truncamiento, acentos y sufijos societarios.</summary>
    public static int PuntajeCoincidencia(string nombreCarpeta, string nombreAdd)
    {
        string a = SinSufijos(Normalizar(nombreCarpeta));
        string b = SinSufijos(Normalizar(nombreAdd));
        if (a.Length == 0 || b.Length == 0) return 0;
        if (a == b) return 1000;

        if (b.StartsWith(a, StringComparison.Ordinal) || a.StartsWith(b, StringComparison.Ordinal))
            return 900 + Math.Min(a.Length, b.Length);

        int min = Math.Min(a.Length, b.Length);
        int i = 0;
        while (i < min && a[i] == b[i]) i++;

        double ratio = min == 0 ? 0 : (double)i / min;
        if (i >= 5 && ratio >= 0.70)
            return 700 + (int)Math.Round(ratio * 100) + i;

        return 0;
    }

    private static bool EsCarpetaSistema(string nombre) =>
        CarpetasSistema.Any(s => s.Equals(nombre, StringComparison.OrdinalIgnoreCase));

    private static bool PareceEmpresa(string ruta, string nombreCarpeta)
    {
        if (nombreCarpeta.StartsWith("ct", StringComparison.OrdinalIgnoreCase) && nombreCarpeta.Length > 2)
            return true;

        try
        {
            if (File.Exists(Path.Combine(ruta, "CAC.ini"))) return true;
            if (File.Exists(Path.Combine(ruta, "MGW10000.dbf"))) return true;
            if (File.Exists(Path.Combine(ruta, "formula.txt"))) return true;
            if (Directory.Exists(Path.Combine(ruta, "Emision"))) return true;
        }
        catch { }

        return false;
    }

    private static string Normalizar(string texto)
    {
        if (string.IsNullOrWhiteSpace(texto)) return "";

        string formD = texto.Normalize(NormalizationForm.FormD);
        var sb = new StringBuilder(formD.Length);
        foreach (char ch in formD)
        {
            if (CharUnicodeInfo.GetUnicodeCategory(ch) == UnicodeCategory.NonSpacingMark) continue;
            sb.Append(char.IsLetterOrDigit(ch) ? char.ToLowerInvariant(ch) : ' ');
        }

        return Regex.Replace(sb.ToString(), @"\s+", " ").Trim();
    }

    private static string SinSufijos(string normalizado)
    {
        var tokens = normalizado.Split(' ', StringSplitOptions.RemoveEmptyEntries).ToList();
        while (tokens.Count > 1 && SufijosSocietarios.Contains(tokens[^1]))
            tokens.RemoveAt(tokens.Count - 1);
        return string.Join(' ', tokens);
    }
}
