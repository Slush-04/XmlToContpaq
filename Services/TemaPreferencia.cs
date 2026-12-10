using Microsoft.Win32;

namespace XmlToContpaqi;

/// <summary>
/// Persistencia de la preferencia de tema. Se guarda en LocalAppData para que
/// funcione aunque el ejecutable esté en una carpeta de solo lectura.
/// Si no hay preferencia guardada se respeta el modo de Windows.
/// </summary>
public static class TemaPreferencia
{
    private const string ArchivoNombre = "tema.txt";
    private const string ArchivoBarra = "barra_lateral.txt";

    public static string Carpeta => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "XmlToContpaqi");

    public static string Archivo => Path.Combine(Carpeta, ArchivoNombre);

    public static bool CargarModoOscuro()
    {
        try
        {
            if (File.Exists(Archivo))
            {
                string valor = File.ReadAllText(Archivo).Trim();
                if (valor.Equals("oscuro", StringComparison.OrdinalIgnoreCase)) return true;
                if (valor.Equals("claro", StringComparison.OrdinalIgnoreCase)) return false;
            }
        }
        catch
        {
            // Si no se puede leer, se usa la preferencia del sistema.
        }

        return SistemaUsaModoOscuro();
    }

    public static void Guardar(bool oscuro)
    {
        try
        {
            Directory.CreateDirectory(Carpeta);
            File.WriteAllText(Archivo, oscuro ? "oscuro" : "claro");
        }
        catch
        {
            // La preferencia es cosmética: un fallo de escritura no debe romper la app.
        }
    }

    /// <summary>
    /// Preferencia de la barra lateral: true = fijada (siempre visible),
    /// false = auto-ocultable (se muestra al pasar el cursor por el riel).
    /// </summary>
    public static bool CargarBarraFijada()
    {
        try
        {
            string ruta = Path.Combine(Carpeta, ArchivoBarra);
            if (File.Exists(ruta))
            {
                string valor = File.ReadAllText(ruta).Trim();
                if (valor.Equals("fija", StringComparison.OrdinalIgnoreCase)) return true;
                if (valor.Equals("auto", StringComparison.OrdinalIgnoreCase)) return false;
            }
        }
        catch
        {
            // Sin preferencia se usa el comportamiento fijo, el más predecible.
        }

        return true;
    }

    public static void GuardarBarraFijada(bool fijada)
    {
        try
        {
            Directory.CreateDirectory(Carpeta);
            File.WriteAllText(Path.Combine(Carpeta, ArchivoBarra), fijada ? "fija" : "auto");
        }
        catch
        {
            // Preferencia cosmética: si no se puede guardar, la barra sigue funcionando.
        }
    }

    private static bool SistemaUsaModoOscuro()
    {
        try
        {
            object? valor = Registry.GetValue(
                @"HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize",
                "AppsUseLightTheme", 1);
            return valor is int i && i == 0;
        }
        catch
        {
            return false;
        }
    }
}
