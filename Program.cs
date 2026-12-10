namespace XmlToContpaqi;

internal static class Program
{
    [STAThread]
    private static void Main(string[] args)
    {
        ApplicationConfiguration.Initialize();

        // El tema se decide antes de construir cualquier ventana para evitar
        // parpadeos y que los controles nazcan con la paleta correcta.
        Tema.CambiarModo(TemaPreferencia.CargarModoOscuro());

        Application.ThreadException += (_, e) => MostrarErrorFatal(e.Exception);
        AppDomain.CurrentDomain.UnhandledException += (_, e) => MostrarErrorFatal(e.ExceptionObject as Exception);

        // Apertura directa: XmlToContpaqi.exe --cliente SOLCOM
        string? autoCliente = null;
        bool diagnostico = false;
        int? tabInicial = null;
        for (int i = 0; i + 1 < args.Length; i++)
        {
            if (args[i].Equals("--cliente", StringComparison.OrdinalIgnoreCase))
                autoCliente = args[i + 1];
            if (args[i].Equals("--tab", StringComparison.OrdinalIgnoreCase) && int.TryParse(args[i + 1], out int t))
                tabInicial = t;
        }
        diagnostico = args.Any(a => a.Equals("--diagnostico", StringComparison.OrdinalIgnoreCase));
        DiagOn = diagnostico;
        if (diagnostico) Diag("inicio, args=" + string.Join(" ", args));

        while (true)
        {
            try
            {
                ClienteInfo? elegido = null;
                if (!string.IsNullOrWhiteSpace(autoCliente))
                {
                    elegido = ClienteService.Listar().FirstOrDefault(c =>
                        c.Id.Equals(autoCliente, StringComparison.OrdinalIgnoreCase) ||
                        c.Nombre.Equals(autoCliente, StringComparison.OrdinalIgnoreCase));
                    if (elegido == null)
                        MessageBox.Show($"No se encontró el cliente '{autoCliente}'. Elige manualmente.",
                            "Cliente", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    autoCliente = null; // solo auto-entra la primera vez
                }
                if (elegido == null)
                {
                    using var sel = new SelectorClientesForm();
                    if (diagnostico) Diag("mostrando selector");
                    var dr = sel.ShowDialog();
                    if (diagnostico) Diag("selector cerrado: " + dr);
                    if (dr != DialogResult.OK || sel.ClienteElegido == null)
                        return;
                    elegido = sel.ClienteElegido;
                }
                if (diagnostico) Diag("cliente=" + elegido.Nombre);

                SesionCliente.Establecer(elegido);
                AppPaths.CarpetaPersonalizada = null;
                AppPaths.ResetCarpetaXml();

                using var main = new MainForm();
                if (diagnostico) Diag("MainForm construido OK");
                // Mantener los índices históricos de --tab: 0 era Dashboard, 1 Pólizas.
                if (tabInicial.HasValue) main.IrAPestana(Math.Max(0, tabInicial.Value - 1));
                Application.Run(main);
                if (diagnostico) Diag("Application.Run terminó");

                if (!main.SolicitoCambioCliente)
                    return;
            }
            catch (Exception ex)
            {
                MostrarErrorFatal(ex);
                return;
            }
            SesionCliente.Limpiar();
            AppPaths.CarpetaPersonalizada = null;
            AppPaths.ResetCarpetaXml();
        }
    }

    internal static void Diag(string paso)
    {
        if (!DiagOn) return;
        try
        {
            string ruta = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "diagnostico.log");
            File.AppendAllText(ruta, $"[{DateTime.Now:HH:mm:ss}] {paso}\n");
        }
        catch { }
    }

    internal static bool DiagOn = false;

    private static void MostrarErrorFatal(Exception? ex)    {
        try
        {
            string ruta = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "error_fatal.log");
            File.AppendAllText(ruta, $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] {ex}\n\n");
            MessageBox.Show($"No se pudo abrir la ventana principal.\n\nError:\n{ex?.Message}\n\nDetalle en:\n{ruta}",
                "Error fatal", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        catch { }
    }
}
