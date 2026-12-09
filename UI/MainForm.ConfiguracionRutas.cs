namespace XmlToContpaqi;

public sealed partial class MainForm
{
    private void AgregarTarjetasRutas(FlowLayoutPanel ubicaciones, FlowLayoutPanel archivos, FlowLayoutPanel datos)
    {
        var visor = CrearPanelCard("Carpetas adicionales del visor XML", 470, 218);
        var listaVisor = new ListBox { Location = new Point(22, 44), Size = new Size(426, 112), IntegralHeight = false };
        Tema.EstilizarLista(listaVisor);
        void RefrescarCarpetas()
        {
            listaVisor.Items.Clear();
            foreach (string ruta in ConfiguracionRutas.CarpetasVisor) listaVisor.Items.Add(ruta);
        }
        RefrescarCarpetas();
        var agregar = CrearBotonAccion("Agregar carpeta…", Tema.Papel, Tema.Tinta);
        agregar.Location = new Point(22, 165);
        agregar.Click += (_, _) =>
        {
            using var dlg = new FolderBrowserDialog
            {
                Description = "Carpeta adicional con XML para el visor",
                SelectedPath = AppPaths.CarpetaXml
            };
            if (dlg.ShowDialog(this) != DialogResult.OK) return;
            var rutas = ConfiguracionRutas.CarpetasVisor;
            if (!rutas.Contains(dlg.SelectedPath, StringComparer.OrdinalIgnoreCase)) rutas.Add(dlg.SelectedPath);
            ConfiguracionRutas.GuardarCarpetasVisor(rutas);
            RefrescarCarpetas();
        };
        var quitar = CrearBotonAccion("Quitar seleccionada", Tema.Papel, Tema.Tinta);
        quitar.Location = new Point(173, 165);
        quitar.Click += (_, _) =>
        {
            if (listaVisor.SelectedItem is not string seleccionada) return;
            ConfiguracionRutas.GuardarCarpetasVisor(ConfiguracionRutas.CarpetasVisor
                .Where(r => !r.Equals(seleccionada, StringComparison.OrdinalIgnoreCase)));
            RefrescarCarpetas();
        };
        visor.Controls.AddRange(new Control[] { listaVisor, agregar, quitar });
        ubicaciones.Controls.Add(visor);

        var salida = CrearPanelCard("Carpeta de salida para TXT y CSV", 470, 132);
        var txtSalida = new TextBox { Location = new Point(22, 45), Width = 426, ReadOnly = true, Text = ConfiguracionRutas.CarpetaSalida };
        var btnSalida = CrearBotonAccion("Elegir carpeta…", Tema.Papel, Tema.Tinta);
        btnSalida.Location = new Point(22, 82);
        btnSalida.Click += (_, _) =>
        {
            using var dlg = new FolderBrowserDialog
            {
                Description = "Carpeta donde se guardarán los TXT y CSV exportados",
                SelectedPath = Directory.Exists(ConfiguracionRutas.CarpetaSalida)
                    ? ConfiguracionRutas.CarpetaSalida : SesionCliente.CarpetaDatos
            };
            if (dlg.ShowDialog(this) != DialogResult.OK) return;
            ConfiguracionRutas.GuardarCarpetaSalida(dlg.SelectedPath);
            txtSalida.Text = ConfiguracionRutas.CarpetaSalida;
        };
        salida.Controls.AddRange(new Control[] { txtSalida, btnSalida });
        ubicaciones.Controls.Add(salida);

        var baseContpaq = CrearPanelCard("Carpeta base de empresas CONTPAQi", 470, 132);
        var txtBase = new TextBox { Location = new Point(22, 45), Width = 426, ReadOnly = true, Text = ContpaqEmpresaService.CarpetaBase };
        var btnBase = CrearBotonAccion("Elegir carpeta…", Tema.Papel, Tema.Tinta);
        btnBase.Location = new Point(22, 82);
        btnBase.Click += (_, _) =>
        {
            using var dlg = new FolderBrowserDialog
            {
                Description = "Carpeta base donde CONTPAQi guarda sus empresas",
                SelectedPath = Directory.Exists(ContpaqEmpresaService.CarpetaBase)
                    ? ContpaqEmpresaService.CarpetaBase : SesionCliente.CarpetaDatos,
                ShowNewFolderButton = false
            };
            if (dlg.ShowDialog(this) != DialogResult.OK) return;
            ContpaqEmpresaService.GuardarCarpetaBase(dlg.SelectedPath);
            txtBase.Text = ContpaqEmpresaService.CarpetaBase;
        };
        baseContpaq.Controls.AddRange(new Control[] { txtBase, btnBase });
        ubicaciones.Controls.Add(baseContpaq);

        var archivosConciliacion = CrearPanelCard("Archivos para conciliación bancaria", 470, 190);
        var txtPdf = new TextBox { Location = new Point(22, 43), Width = 426, ReadOnly = true,
            Text = ConfiguracionRutas.PdfBanco, PlaceholderText = "Estado bancario PDF" };
        var btnPdf = CrearBotonAccion("Seleccionar PDF…", Tema.Papel, Tema.Tinta);
        btnPdf.Location = new Point(22, 76);
        btnPdf.Click += (_, _) =>
        {
            using var dlg = new OpenFileDialog { Title = "Estado de cuenta bancario", Filter = "PDF (*.pdf)|*.pdf" };
            if (dlg.ShowDialog(this) != DialogResult.OK) return;
            ConfiguracionRutas.GuardarPdfBanco(dlg.FileName);
            txtPdf.Text = dlg.FileName;
        };
        var quitarPdf = CrearBotonAccion("Quitar", Tema.Papel, Tema.Tinta);
        quitarPdf.Location = new Point(180, 76);
        quitarPdf.Click += (_, _) => { ConfiguracionRutas.GuardarPdfBanco(""); txtPdf.Clear(); };
        var txtAux = new TextBox { Location = new Point(22, 111), Width = 426, ReadOnly = true,
            Text = ConfiguracionRutas.Auxiliar, PlaceholderText = "Auxiliar CONTPAQi Excel, CSV o TXT" };
        var btnAux = CrearBotonAccion("Seleccionar auxiliar…", Tema.Papel, Tema.Tinta);
        btnAux.Location = new Point(22, 144);
        btnAux.Click += (_, _) =>
        {
            using var dlg = new OpenFileDialog { Title = "Auxiliar CONTPAQi",
                Filter = "Excel, CSV o TXT (*.xlsx;*.csv;*.txt)|*.xlsx;*.csv;*.txt" };
            if (dlg.ShowDialog(this) != DialogResult.OK) return;
            ConfiguracionRutas.GuardarAuxiliar(dlg.FileName);
            txtAux.Text = dlg.FileName;
        };
        var quitarAux = CrearBotonAccion("Quitar", Tema.Papel, Tema.Tinta);
        quitarAux.Location = new Point(204, 144);
        quitarAux.Click += (_, _) => { ConfiguracionRutas.GuardarAuxiliar(""); txtAux.Clear(); };
        archivosConciliacion.Controls.AddRange(new Control[] { txtPdf, btnPdf, quitarPdf, txtAux, btnAux, quitarAux });
        archivos.Controls.Add(archivosConciliacion);

        var plantillaXml = CrearPanelCard("XML para repeticiones de plantilla", 470, 130);
        var lblXml = new Label { Location = new Point(22, 44), Size = new Size(426, 25),
            ForeColor = Tema.Apagado };
        void ActualizarXml() => lblXml.Text = $"{ConfiguracionRutas.XmlPlantilla.Count} XML seleccionados para el próximo uso.";
        ActualizarXml();
        var btnXml = CrearBotonAccion("Seleccionar XML…", Tema.Papel, Tema.Tinta);
        btnXml.Location = new Point(22, 80);
        btnXml.Click += (_, _) =>
        {
            using var dlg = new OpenFileDialog { Title = "XML para repeticiones de plantilla",
                Filter = "CFDI XML (*.xml)|*.xml", Multiselect = true };
            if (dlg.ShowDialog(this) != DialogResult.OK) return;
            ConfiguracionRutas.GuardarXmlPlantilla(dlg.FileNames);
            ActualizarXml();
        };
        var quitarXml = CrearBotonAccion("Quitar selección", Tema.Papel, Tema.Tinta);
        quitarXml.Location = new Point(185, 80);
        quitarXml.Click += (_, _) => { ConfiguracionRutas.GuardarXmlPlantilla(Array.Empty<string>()); ActualizarXml(); };
        plantillaXml.Controls.AddRange(new Control[] { lblXml, btnXml, quitarXml });
        archivos.Controls.Add(plantillaXml);

        var importaciones = CrearPanelCard("Importar datos desde archivos", 470, 182);
        var btnCuentas = CrearBotonAccion("Cuentas CSV…", Tema.Papel, Tema.Tinta);
        btnCuentas.Location = new Point(22, 46);
        btnCuentas.Click += (_, _) => ImportarCsvCuentas();
        var btnReglas = CrearBotonAccion("Reglas CSV…", Tema.Papel, Tema.Tinta);
        btnReglas.Location = new Point(175, 46);
        btnReglas.Click += (_, _) => { ImportarCsvReglas(); ActualizarSimuladorReglas(); };
        var btnCatalogo = CrearBotonAccion("Catálogo CONTPAQi…", Tema.Papel, Tema.Tinta);
        btnCatalogo.Location = new Point(22, 91);
        btnCatalogo.Click += (_, _) => AbrirImportarCatalogo();
        var btnSeries = CrearBotonAccion("Series y folios…", Tema.Papel, Tema.Tinta);
        btnSeries.Location = new Point(225, 91);
        btnSeries.Click += (_, _) => MostrarDialogoImportarSeries();
        importaciones.Controls.AddRange(new Control[] { btnCuentas, btnReglas, btnCatalogo, btnSeries });
        datos.Controls.Add(importaciones);
    }
}
