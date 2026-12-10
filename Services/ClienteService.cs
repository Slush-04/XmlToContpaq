using System.Text.Json;

namespace XmlToContpaqi;

/// <summary>
/// Sesión del cliente activo. Define dónde vive su .db y sus XMLs.
/// </summary>
public static class SesionCliente
{
    public static ClienteInfo? Actual { get; private set; }

    public static bool HayCliente => Actual != null;

    public static string CarpetaDatos =>
        Actual != null ? ClienteService.CarpetaDatosDe(Actual.Id)
                       : AppDomain.CurrentDomain.BaseDirectory;

    public static string DbPath =>
        Actual != null ? Path.Combine(CarpetaDatos, "XmlToContpaqi.db")
                       : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "XmlToContpaqi.db");

    public static string CarpetaXmlDefecto => Path.Combine(CarpetaDatos, "XMLs");

    /// <summary>Carpeta de la empresa CONTPAQi vinculada al cliente (vacía si no hay).</summary>
    public static string CarpetaContpaq => Actual?.CarpetaContpaq ?? "";

    public static bool TieneEmpresaContpaq =>
        CarpetaContpaq.Length > 0 && Directory.Exists(CarpetaContpaq);

    /// <summary>Carpeta donde conviene guardar los TXT de importación.</summary>
    public static string CarpetaSalidaSugerida =>
        TieneEmpresaContpaq ? CarpetaContpaq : CarpetaDatos;

    public static void Establecer(ClienteInfo c)
    {
        Actual = c;
        try { Directory.CreateDirectory(CarpetaDatos); } catch { }
    }

    public static void Limpiar() => Actual = null;
}

public static class ClienteService
{
    /// <summary>
    /// Carpeta estable de clientes: anclada a la raíz del proyecto (donde está el .csproj),
    /// para que entrar por .exe (publish/), por runtime (bin/) o desde la raíz usen los mismos clientes.
    /// En despliegue fuera del código fuente, usa la carpeta del ejecutable.
    /// </summary>
    public static string CarpetaRaiz
    {
        get
        {
            var dir = new DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory);
            while (dir != null)
            {
                if (dir.GetFiles("*.csproj").Length > 0)
                    return Path.Combine(dir.FullName, "Clientes");
                dir = dir.Parent;
            }
            return Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Clientes");
        }
    }

    private static string ArchivoIndice => Path.Combine(CarpetaRaiz, "clientes.json");

    public static string CarpetaDatosDe(string id) => Path.Combine(CarpetaRaiz, id);

    public static List<ClienteInfo> Listar()
    {
        try
        {
            if (!File.Exists(ArchivoIndice)) return new List<ClienteInfo>();
            var json = File.ReadAllText(ArchivoIndice);
            return JsonSerializer.Deserialize<List<ClienteInfo>>(json) ?? new List<ClienteInfo>();
        }
        catch { return new List<ClienteInfo>(); }
    }

    private static void GuardarIndice(List<ClienteInfo> lista)
    {
        Directory.CreateDirectory(CarpetaRaiz);
        var json = JsonSerializer.Serialize(lista, new JsonSerializerOptions { WriteIndented = true });
        File.WriteAllText(ArchivoIndice, json);
    }

    private static string NuevoId(string nombre)
    {
        string baseId = new string(nombre.Where(c => char.IsLetterOrDigit(c) || c == '_' || c == '-').ToArray());
        if (string.IsNullOrWhiteSpace(baseId)) baseId = "cliente";
        baseId = baseId.Trim().Replace(" ", "_");
        if (baseId.Length > 40) baseId = baseId[..40];
        string id = baseId;
        int n = 2;
        while (Directory.Exists(CarpetaDatosDe(id)))
            id = $"{baseId}_{n++}";
        return id;
    }

    public static ClienteInfo Crear(string nombre, string rfc, string carpetaContpaq = "")
    {
        nombre = nombre.Trim();
        if (nombre.Length == 0) throw new ArgumentException("El nombre del cliente es obligatorio.");
        var lista = Listar();
        if (lista.Any(c => c.Nombre.Equals(nombre, StringComparison.OrdinalIgnoreCase)))
            throw new InvalidOperationException("Ya existe un cliente con ese nombre.");

        string carpeta = ValidarCarpeta(carpetaContpaq);
        ValidarCarpetaDisponible(carpeta, null, lista);

        string id = NuevoId(nombre);
        var c = new ClienteInfo
        {
            Id = id,
            Nombre = nombre,
            Rfc = rfc.Trim().ToUpperInvariant(),
            Creado = DateTime.Now.ToString("dd/MM/yyyy HH:mm"),
            CarpetaContpaq = carpeta
        };
        Directory.CreateDirectory(CarpetaDatosDe(id));
        Directory.CreateDirectory(Path.Combine(CarpetaDatosDe(id), "XMLs"));
        lista.Add(c);
        GuardarIndice(lista);

        MigrarDatosLegacySiAplica(id);
        return c;
    }

    /// <summary>
    /// Da de alta un cliente tomando una empresa detectada en CONTPAQi.
    /// La carpeta de CONTPAQi solo se enlaza: no se copia ni se modifica.
    /// </summary>
    public static ClienteInfo CrearDesdeContpaq(string nombre, string rfc, string carpeta)
    {
        if (string.IsNullOrWhiteSpace(carpeta))
            throw new ArgumentException("Selecciona la carpeta de la empresa de CONTPAQi.");
        return Crear(nombre, rfc, carpeta);
    }

    /// <summary>Enlaza (o desenlaza) la empresa CONTPAQi de un cliente existente.</summary>
    public static void VincularContpaq(ClienteInfo c, string? carpeta)
    {
        string limpia = ValidarCarpeta(carpeta);
        var lista = Listar();
        ValidarCarpetaDisponible(limpia, c.Id, lista);

        var item = lista.FirstOrDefault(x => x.Id == c.Id);
        if (item == null) return;
        item.CarpetaContpaq = limpia;
        GuardarIndice(lista);
        c.CarpetaContpaq = limpia;
    }

    /// <summary>Cliente que ya tiene enlazada la carpeta de CONTPAQi indicada.</summary>
    public static ClienteInfo? ClientePorCarpeta(string? carpeta)
    {
        string buscada = ContpaqEmpresaService.NormalizarRuta(carpeta);
        if (buscada.Length == 0) return null;
        return Listar().FirstOrDefault(c =>
            ContpaqEmpresaService.MismaRuta(c.CarpetaContpaq, buscada));
    }

    private static string ValidarCarpeta(string? carpeta)
    {
        string limpia = ContpaqEmpresaService.NormalizarRuta(carpeta);
        if (limpia.Length == 0) return "";
        if (!Directory.Exists(limpia))
            throw new InvalidOperationException($"La carpeta de CONTPAQi no existe:\n{limpia}");
        return limpia;
    }

    private static void ValidarCarpetaDisponible(string carpeta, string? idCliente, List<ClienteInfo> lista)
    {
        if (carpeta.Length == 0) return;
        var otro = lista.FirstOrDefault(c =>
            !string.Equals(c.Id, idCliente, StringComparison.OrdinalIgnoreCase) &&
            ContpaqEmpresaService.MismaRuta(c.CarpetaContpaq, carpeta));
        if (otro != null)
            throw new InvalidOperationException(
                $"Esa empresa de CONTPAQi ya está vinculada al cliente '{otro.Nombre}'.");
    }

    public static void Renombrar(ClienteInfo c, string nuevoNombre, string nuevoRfc, string? nuevaCarpeta = null)
    {
        nuevoNombre = nuevoNombre.Trim();
        if (nuevoNombre.Length == 0) throw new ArgumentException("El nombre es obligatorio.");
        var lista = Listar();
        if (lista.Any(x => !x.Id.Equals(c.Id, StringComparison.OrdinalIgnoreCase) &&
                           x.Nombre.Equals(nuevoNombre, StringComparison.OrdinalIgnoreCase)))
            throw new InvalidOperationException("Ya existe otro cliente con ese nombre.");

        string carpetaActual = ContpaqEmpresaService.NormalizarRuta(c.CarpetaContpaq);
        string carpeta = (nuevaCarpeta == null ||
                          ContpaqEmpresaService.MismaRuta(nuevaCarpeta, carpetaActual))
            ? carpetaActual
            : ValidarCarpeta(nuevaCarpeta);
        ValidarCarpetaDisponible(carpeta, c.Id, lista);

        var item = lista.FirstOrDefault(x => x.Id == c.Id);
        if (item == null) return;
        item.Nombre = nuevoNombre;
        item.Rfc = nuevoRfc.Trim().ToUpperInvariant();
        item.CarpetaContpaq = carpeta;
        GuardarIndice(lista);
        c.Nombre = item.Nombre;
        c.Rfc = item.Rfc;
        c.CarpetaContpaq = item.CarpetaContpaq;
    }

    public static void Eliminar(string id)
    {
        var lista = Listar();
        var cliente = lista.FirstOrDefault(x => x.Id.Equals(id, StringComparison.OrdinalIgnoreCase));
        lista.RemoveAll(x => x.Id.Equals(id, StringComparison.OrdinalIgnoreCase));
        GuardarIndice(lista);
        string carpeta = CarpetaDatosDe(id);

        // Por seguridad: la carpeta de la empresa de CONTPAQi nunca se borra,
        // ni siquiera si por un error de configuración coincidiera con la interna.
        if (cliente != null && ContpaqEmpresaService.MismaRuta(cliente.CarpetaContpaq, carpeta))
            return;

        if (Directory.Exists(carpeta))
            Directory.Delete(carpeta, true);
    }

    /// <summary>
    /// Primera ejecución: si hay XmlToContpaqi.db / XMLs sueltos en la raíz (versión sin clientes),
    /// se copian al primer cliente creado para no perder información.
    /// </summary>
    private static void MigrarDatosLegacySiAplica(string idNuevo)
    {
        try
        {
            var lista = Listar();
            if (lista.Count != 1) return; // solo migrar al primer cliente
            string baseDir = AppDomain.CurrentDomain.BaseDirectory;
            string dbViejo = Path.Combine(baseDir, "XmlToContpaqi.db");
            string dbNuevo = Path.Combine(CarpetaDatosDe(idNuevo), "XmlToContpaqi.db");
            if (File.Exists(dbViejo) && !File.Exists(dbNuevo))
                File.Copy(dbViejo, dbNuevo);

            foreach (string csv in new[] { "cuentas.csv", "reglas.csv", "polizas.csv" })
            {
                string o = Path.Combine(baseDir, csv), d = Path.Combine(CarpetaDatosDe(idNuevo), csv);
                if (File.Exists(o) && !File.Exists(d)) File.Copy(o, d);
            }

            string xmlsViejo = Path.Combine(baseDir, "XMLs");
            string xmlsNuevo = Path.Combine(CarpetaDatosDe(idNuevo), "XMLs");
            if (Directory.Exists(xmlsViejo) && Directory.GetFiles(xmlsViejo, "*.xml").Length > 0 &&
                Directory.GetFiles(xmlsNuevo, "*.xml").Length == 0)
            {
                foreach (string f in Directory.GetFiles(xmlsViejo, "*.xml"))
                    File.Copy(f, Path.Combine(xmlsNuevo, Path.GetFileName(f)), true);
            }
        }
        catch { }
    }
}
