using System.Data;
using System.Diagnostics;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;

namespace XmlToContpaqi;

public sealed partial class MainForm
{
    private TabPage CrearPaginaDashboard()
    {
        var page = new TabPage { BackColor = Tema.Superficie, Padding = new Padding(24) };

        // Card Container Top
        var pnlKpis = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            Height = 112,
            ColumnCount = 4,
            RowCount = 1,
            Margin = new Padding(0, 0, 0, 18)
        };
        pnlKpis.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
        pnlKpis.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
        pnlKpis.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
        pnlKpis.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));

        _lblKpiTotalXmls = CrearCardKpi(pnlKpis, 0, "CFDIs Indexados", "0 XMLs", Tema.Tinta);
        _lblKpiMontoTotal = CrearCardKpi(pnlKpis, 1, "Monto Total Facturado", "$0.00 MXN", Tema.Tinta);
        _lblKpiPolizasListas = CrearCardKpi(pnlKpis, 2, "Pólizas Listas", "0 Pólizas", Tema.Tinta);
        _lblKpiRfcsCount = CrearCardKpi(pnlKpis, 3, "RFCs en Catálogo", "0 Registros", Tema.Tinta);

        var pnlFolder = new Panel
        {
            Dock = DockStyle.Top,
            Height = 56,
            BackColor = Tema.Papel,
            Margin = new Padding(0),
            Padding = new Padding(16, 8, 16, 8)
        };
        Tema.EstilizarTarjeta(pnlFolder);

        var lblFolderTit = new Label
        {
            Text = "CARPETA XMLS",
            Font = Tema.FB(8F),
            ForeColor = Tema.Apagado,
            Location = new Point(18, 22),
            AutoSize = true
        };

        _txtDashboardXmlPath = new TextBox
        {
            Location = new Point(140, 17),
            Width = 500,
            ReadOnly = true,
            BackColor = Tema.Papel,
            BorderStyle = BorderStyle.FixedSingle,
            Font = Tema.F(9F)
        };

        var btnFolderBrowse = CrearBotonAccion("Seleccionar carpeta", Tema.Papel, Tema.Tinta);
        btnFolderBrowse.Location = new Point(652, 13);
        btnFolderBrowse.Click += (_, _) =>
        {
            using var dlg = new FolderBrowserDialog { SelectedPath = AppPaths.CarpetaXml, Description = "Selecciona la carpeta donde se leerán los archivos CFDI (.xml)" };
            if (dlg.ShowDialog(this) == DialogResult.OK)
            {
                AppPaths.EstablecerCarpeta(dlg.SelectedPath);
                DbService.GuardarConfig("CarpetaXml", dlg.SelectedPath);
                _txtDashboardXmlPath.Text = dlg.SelectedPath;
                CargarDatosYEscaneo();
            }
        };

        pnlFolder.Controls.Add(lblFolderTit);
        pnlFolder.Controls.Add(_txtDashboardXmlPath);
        pnlFolder.Controls.Add(btnFolderBrowse);
        void AjustarCarpeta()
        {
            btnFolderBrowse.Left = pnlFolder.ClientSize.Width - btnFolderBrowse.Width - 16;
            _txtDashboardXmlPath.Width = Math.Max(100, btnFolderBrowse.Left - _txtDashboardXmlPath.Left - 12);
        }
        pnlFolder.Resize += (_, _) => AjustarCarpeta();
        btnFolderBrowse.SizeChanged += (_, _) => AjustarCarpeta();

        var pnlGridHost = new Panel { Dock = DockStyle.Fill, Padding = new Padding(0, 18, 0, 0) };
        pnlGridHost.Controls.Add(_gridXmls);

        page.Controls.Add(pnlGridHost);
        page.Controls.Add(pnlFolder);
        page.Controls.Add(pnlKpis);
        return page;
    }

    private static Label CrearCardKpi(TableLayoutPanel parent, int col, string titulo, string valorInicial, Color accentColor)
    {
        var card = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Tema.Papel,
            Margin = new Padding(0, 0, col == 3 ? 0 : 12, 16),
            Padding = new Padding(16, 12, 16, 10)
        };
        Tema.EstilizarTarjeta(card);

        var lblTit = new Label
        {
            Text = titulo,
            Font = Tema.F(9F),
            ForeColor = Tema.Apagado,
            Dock = DockStyle.Top,
            Height = 24,
            AutoEllipsis = true
        };

        var lblVal = new Label
        {
            Text = valorInicial,
            Font = Tema.FB(col == 1 ? 14F : 18F),
            ForeColor = col == 0 ? Tema.Acento : Tema.Tinta,
            Dock = DockStyle.Fill,
            AutoEllipsis = true,
            TextAlign = ContentAlignment.MiddleLeft
        };

        card.Controls.Add(lblVal);
        card.Controls.Add(lblTit);
        var tipValor = new ToolTip();
        lblVal.TextChanged += (_, _) => tipValor.SetToolTip(lblVal, lblVal.Text);
        tipValor.SetToolTip(lblVal, valorInicial);
        card.Disposed += (_, _) => tipValor.Dispose();

        parent.Controls.Add(card, col, 0);
        return lblVal;
    }

    private TabPage CrearPaginaPolizas()
    {
        var page = new TabPage { BackColor = Tema.Superficie, Padding = new Padding(24) };

        var pnlBar = new Panel
        {
            Dock = DockStyle.Top,
            Height = 46,
            BackColor = Tema.Superficie
        };

        var pnlBarIzq = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            Padding = new Padding(0, 4, 0, 0),
            BackColor = Tema.Superficie
        };

        var btnAdd = CrearBotonAccion("Agregar Póliza", Tema.Papel, Tema.Tinta);
        btnAdd.Click += (_, _) =>
        {
            _dtPolizas.Rows.Add("", 0, DateTime.Today.ToString("dd/MM/yyyy"), (_dtPolizas.Rows.Count + 1).ToString(), "", 0, "", "", "", "", "", "", "", "", "");
            GuardarTodoEnDb();
        };

        var btnImportarSeries = CrearBotonAccion("Importar Series", Tema.Papel, Tema.Tinta);
        btnImportarSeries.Click += (_, _) => MostrarDialogoImportarSeries();

        var btnAuto = CrearBotonAccion("Auto-completar", Tema.Papel, Tema.Tinta);
        btnAuto.Click += (_, _) => AutoCompletarConceptos();

        var btnDel = CrearBotonAccion("Eliminar", Tema.Papel, Tema.Tinta);
        btnDel.Click += (_, _) =>
        {
            if (_gridPolizas.CurrentRow != null && !_gridPolizas.CurrentRow.IsNewRow)
            {
                string sf = _gridPolizas.CurrentRow.Cells["SerieFolio"].Value?.ToString() ?? "";
                _gridPolizas.Rows.Remove(_gridPolizas.CurrentRow);
                if (!string.IsNullOrEmpty(sf)) DbService.EliminarPoliza(sf);
                RefrescarCalculadosYMetricas();
            }
        };

        var btnSync = CrearBotonAccion("Sincronizar XMLs", Tema.Papel, Tema.Tinta);
        btnSync.Click += (_, _) => SincronizarPolizasDesdeXmls();

        // Control Global de Tipo de Póliza
        var pnlTipo = new Panel { AutoSize = true, Height = 36, Margin = new Padding(4, 2, 10, 2) };
        var lblTipo = new Label
        {
            Text = "TIPO GLOBAL",
            Font = Tema.FB(8F),
            ForeColor = Tema.Apagado,
            AutoSize = true,
            Location = new Point(0, 11)
        };
        _cmbTipoGlobal = new ComboBox
        {
            DropDownStyle = ComboBoxStyle.DropDownList,
            Font = Tema.F(9F),
            Width = 130,
            Location = new Point(92, 6),
            FlatStyle = FlatStyle.Flat
        };
        _cmbTipoGlobal.Items.AddRange(new object[] { "1 · Ingreso", "2 · Egreso", "3 · Diario" });
        _cmbTipoGlobal.SelectedIndex = (_tipoPolGlobal is >= 1 and <= 3) ? _tipoPolGlobal - 1 : 0;
        _cmbTipoGlobal.SelectedIndexChanged += (_, _) =>
        {
            _tipoPolGlobal = _cmbTipoGlobal.SelectedIndex + 1;
            DbService.GuardarTipoPolGlobal(_tipoPolGlobal);
            RefrescarCalculadosYMetricas();
        };
        pnlTipo.Controls.Add(lblTipo);
        pnlTipo.Controls.Add(_cmbTipoGlobal);

        pnlBarIzq.Controls.Add(btnAdd);
        pnlBarIzq.Controls.Add(btnImportarSeries);
        pnlBarIzq.Controls.Add(btnAuto);
        pnlBarIzq.Controls.Add(btnSync);
        pnlBarIzq.Controls.Add(btnDel);

        var pnlBarDer = new FlowLayoutPanel
        {
            Dock = DockStyle.Right,
            AutoSize = true,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            Padding = new Padding(0, 4, 0, 0),
            BackColor = Tema.Superficie
        };
        pnlBarDer.Controls.Add(pnlTipo);

        pnlBar.Controls.Add(pnlBarIzq);
        pnlBar.Controls.Add(pnlBarDer);

        var pnlConceptoBanner = new Panel
        {
            Dock = DockStyle.Top,
            Height = 80,
            BackColor = Tema.Papel,
            Padding = new Padding(18, 8, 18, 10),
            Margin = new Padding(0, 0, 0, 8)
        };
        Tema.EstilizarTarjeta(pnlConceptoBanner);

        _lblPolizaConceptoHeader = new Label
        {
            Text = "CONCEPTO DEL MOVIMIENTO (EXTRAÍDO DEL CFDI XML SELECCIONADO)",
            Font = Tema.FB(8F),
            ForeColor = Tema.Apagado,
            Dock = DockStyle.Top,
            Height = 20,
            AutoSize = false
        };

        _txtPolizaConceptoMov = new TextBox
        {
            Dock = DockStyle.Fill,
            Font = Tema.F(9.5F),
            BackColor = Tema.Papel,
            ForeColor = Tema.Texto,
            BorderStyle = BorderStyle.FixedSingle,
            Multiline = true,
            ScrollBars = ScrollBars.Vertical
        };

        _txtPolizaConceptoMov.TextChanged += (_, _) =>
        {
            if (_suspendido) return;
            if (_gridPolizas.CurrentRow != null && !_gridPolizas.CurrentRow.IsNewRow)
            {
                var drv = _gridPolizas.CurrentRow.DataBoundItem as DataRowView;
                if (drv != null && drv["ConceptoMov"]?.ToString() != _txtPolizaConceptoMov.Text)
                {
                    drv["ConceptoMov"] = _txtPolizaConceptoMov.Text;
                    GuardarTodoEnDb();
                }
            }
        };

        pnlConceptoBanner.Controls.Add(_txtPolizaConceptoMov);
        pnlConceptoBanner.Controls.Add(_lblPolizaConceptoHeader);

        page.Controls.Add(_gridPolizas);
        page.Controls.Add(new Panel { Dock = DockStyle.Top, Height = 8 });
        page.Controls.Add(pnlConceptoBanner);
        page.Controls.Add(pnlBar);
        return page;
    }

    private TabPage CrearPaginaCuentas()
    {
        var page = new TabPage { BackColor = Tema.Superficie, Padding = new Padding(24) };

        var pnlBar = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 42, FlowDirection = FlowDirection.LeftToRight };
        var btnAdd = CrearBotonAccion("Nuevo RFC", Tema.Papel, Tema.Tinta);
        btnAdd.Click += (_, _) => _dtCuentas.Rows.Add("NUEVO_RFC", "", "", "", "", "", "");

        var btnImp = CrearBotonAccion("Importar CSV", Tema.Papel, Tema.Tinta);
        btnImp.Click += (_, _) => ImportarCsvCuentas();

        var btnCat = CrearBotonAccion("Importar catálogo CONTPAQi", Tema.Papel, Tema.Tinta);
        btnCat.Click += (_, _) => AbrirImportarCatalogo();

        var btnExp = CrearBotonAccion("Exportar CSV", Tema.Papel, Tema.Tinta);
        btnExp.Click += (_, _) => AppService.GuardarCuentas(AppPaths.ArchivoCuentasCsv, LeerCuentas());

        var btnDel = CrearBotonAccion("Eliminar RFC", Tema.Papel, Tema.Tinta);
        btnDel.Click += (_, _) =>
        {
            if (_gridCuentas.CurrentRow != null && !_gridCuentas.CurrentRow.IsNewRow)
            {
                string rfc = _gridCuentas.CurrentRow.Cells["RFC"].Value?.ToString() ?? "";
                _gridCuentas.Rows.Remove(_gridCuentas.CurrentRow);
                if (!string.IsNullOrEmpty(rfc)) DbService.EliminarCuenta(rfc);
                GuardarTodoEnDb();
            }
        };

        pnlBar.Controls.Add(btnAdd);
        pnlBar.Controls.Add(btnImp);
        pnlBar.Controls.Add(btnCat);
        pnlBar.Controls.Add(btnExp);
        pnlBar.Controls.Add(btnDel);

        page.Controls.Add(_gridCuentas);
        page.Controls.Add(pnlBar);
        return page;
    }

    private TabPage CrearPaginaReglas()
    {
        var page = new TabPage { BackColor = Tema.Superficie, Padding = new Padding(24) };

        var pnlBar = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 42, FlowDirection = FlowDirection.LeftToRight };
        var btnAdd = CrearBotonAccion("Nueva Regla", Tema.Papel, Tema.Tinta);
        btnAdd.Click += (_, _) =>
        {
            int maxOrden = 0;
            foreach (DataRow r in _dtReglas.Rows)
            {
                if (r.RowState != DataRowState.Deleted && int.TryParse(r["Orden"]?.ToString(), out int o))
                    maxOrden = Math.Max(maxOrden, o);
            }
            _dtReglas.Rows.Add(0, "PALABRA", "400-0001", "CONCEPTO", "", "", maxOrden + 1);
        };

        var btnSave = CrearBotonAccion("Guardar Reglas", Tema.Tinta, Tema.Papel);
        btnSave.Font = Tema.FB(9.5F);
        btnSave.Click += (_, _) =>
        {
            try
            {
                _gridReglas.EndEdit();
                BindingContext![_dtReglas].EndCurrentEdit();

                bool hayReglas = _dtReglas.Rows.Cast<DataRow>().Any(r =>
                    r.RowState != DataRowState.Deleted &&
                    (r["PalabrasClave"]?.ToString() ?? "").Trim().Length > 0);

                if (!hayReglas)
                {
                    MessageBox.Show(this, "No hay reglas para guardar. Captura al menos una regla con palabras clave.", "Guardar Reglas", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                GuardarReglasDesdeGrid();
                ActualizarSimuladorReglas();
                _lblStatusText.Text = $"Reglas guardadas: {_reglas.Count} regla(s) almacenadas en la base de datos.";
                MessageBox.Show(this,
                    $"Se guardaron {_reglas.Count} regla(s) correctamente.\n\nEl algoritmo de scoring evaluará estas reglas para clasificar automáticamente las pólizas.",
                    "Reglas guardadas", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, $"Error al guardar reglas:\n{ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        };

        var btnImp = CrearBotonAccion("Importar CSV", Tema.Papel, Tema.Tinta);
        btnImp.Click += (_, _) => { ImportarCsvReglas(); ActualizarSimuladorReglas(); };

        var btnExp = CrearBotonAccion("Exportar CSV", Tema.Papel, Tema.Tinta);
        btnExp.Click += (_, _) => AppService.GuardarReglas(AppPaths.ArchivoReglasCsv, LeerReglas());

        var btnDel = CrearBotonAccion("Eliminar Regla", Tema.Papel, Tema.Tinta);
        btnDel.Click += (_, _) =>
        {
            if (_gridReglas.CurrentRow != null && !_gridReglas.CurrentRow.IsNewRow)
            {
                if (int.TryParse(_gridReglas.CurrentRow.Cells["Id"].Value?.ToString(), out int id) && id > 0)
                    DbService.EliminarRegla(id);
                _gridReglas.Rows.Remove(_gridReglas.CurrentRow);
                GuardarTodoEnDb();
                ActualizarSimuladorReglas();
            }
        };

        pnlBar.Controls.Add(btnAdd);
        pnlBar.Controls.Add(btnSave);
        pnlBar.Controls.Add(btnImp);
        pnlBar.Controls.Add(btnExp);
        pnlBar.Controls.Add(btnDel);

        // --- PANEL DEL SIMULADOR / PROBADOR DE REGLAS ---
        var pnlTester = new Panel
        {
            Dock = DockStyle.Top,
            Height = 158,
            BackColor = Tema.Papel,
            Padding = new Padding(18, 12, 18, 12),
            Margin = new Padding(0, 0, 0, 10)
        };
        Tema.EstilizarTarjeta(pnlTester);

        var lblTesterTitle = new Label
        {
            Text = "PROBADOR & SIMULADOR DE REGLAS EN TIEMPO REAL",
            Font = Tema.FB(8.5F),
            ForeColor = Tema.Apagado,
            Dock = DockStyle.Top,
            Height = 22
        };

        var splitTester = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            Padding = new Padding(0, 4, 0, 0)
        };
        splitTester.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 44F));
        splitTester.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 56F));

        // Columna Izquierda: Input de prueba
        var pnlInputHost = new Panel { Dock = DockStyle.Fill, Padding = new Padding(0, 0, 8, 0) };
        var lblInputPrompt = new Label
        {
            Text = "Pega o escribe la descripción de un CFDI XML:",
            Font = Tema.F(8.5F),
            ForeColor = Tema.Apagado,
            Dock = DockStyle.Top,
            Height = 18
        };
        _txtSimuladorConcepto = new TextBox
        {
            Dock = DockStyle.Fill,
            Multiline = true,
            ScrollBars = ScrollBars.Vertical,
            Font = Tema.F(9.5F),
            BackColor = Tema.Papel,
            ForeColor = Tema.Texto,
            BorderStyle = BorderStyle.FixedSingle,
            PlaceholderText = "Ej: CURSO INTEGRACION DEL SBC: CASOS PRACTICOS ESPECIALES, CUOTA NORMAL, ASOCIADA DE OTRA FEDERADA..."
        };
        _txtSimuladorConcepto.TextChanged += (_, _) => ActualizarSimuladorReglas();
        pnlInputHost.Controls.Add(_txtSimuladorConcepto);
        pnlInputHost.Controls.Add(lblInputPrompt);

        // Columna Derecha: Card de Resultado
        _cardSimuladorResultado = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Tema.Papel,
            Padding = new Padding(14, 10, 14, 10)
        };
        Tema.EstilizarTarjeta(_cardSimuladorResultado);

        _lblSimuladorGanador = new Label
        {
            Text = "Escribe un concepto a la izquierda para simular el matching.",
            Font = Tema.FB(9.5F),
            ForeColor = Tema.Apagado,
            Dock = DockStyle.Top,
            Height = 22,
            AutoEllipsis = true
        };

        _lblSimuladorDetalle = new Label
        {
            Text = "El algoritmo de scoring evaluará todas las reglas y mostrará la ganadora y competidoras.",
            Font = Tema.F(8.5F),
            ForeColor = Tema.Apagado,
            Dock = DockStyle.Top,
            Height = 20,
            AutoEllipsis = true
        };

        _pnlSimuladorKeywords = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            Height = 26,
            FlowDirection = FlowDirection.LeftToRight,
            AutoScroll = false,
            WrapContents = false,
            Padding = new Padding(0, 1, 0, 1)
        };

        _lblSimuladorRunnerUps = new Label
        {
            Text = "",
            Font = Tema.FI(8F),
            ForeColor = Tema.Apagado,
            Dock = DockStyle.Fill,
            AutoEllipsis = true
        };

        _cardSimuladorResultado.Controls.Add(_lblSimuladorRunnerUps);
        _cardSimuladorResultado.Controls.Add(_pnlSimuladorKeywords);
        _cardSimuladorResultado.Controls.Add(_lblSimuladorDetalle);
        _cardSimuladorResultado.Controls.Add(_lblSimuladorGanador);

        splitTester.Controls.Add(pnlInputHost, 0, 0);
        splitTester.Controls.Add(_cardSimuladorResultado, 1, 0);

        pnlTester.Controls.Add(splitTester);
        pnlTester.Controls.Add(lblTesterTitle);

        page.Controls.Add(_gridReglas);
        page.Controls.Add(new Panel { Dock = DockStyle.Top, Height = 10 });
        page.Controls.Add(pnlTester);
        page.Controls.Add(pnlBar);
        return page;
    }

    private TabPage CrearPaginaConfiguracion()
    {
        var page = new TabPage { BackColor = Tema.Superficie, Padding = new Padding(24) };

        var columnas = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            BackColor = Tema.Superficie
        };
        columnas.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
        columnas.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));

        var colIzq = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoScroll = true,
            FlowDirection = FlowDirection.TopDown,
            WrapContents = false,
            Padding = new Padding(0, 0, 12, 0),
            BackColor = Tema.Superficie
        };

        var colDer = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoScroll = true,
            FlowDirection = FlowDirection.TopDown,
            WrapContents = false,
            Padding = new Padding(12, 0, 0, 0),
            BackColor = Tema.Superficie
        };

        // Group 1: Carpeta XMLs
        var pnlXml = CrearPanelCard("Carpeta con Archivos CFDI (.xml)", 470, 110);
        var txtPathXml = new TextBox
        {
            Text = AppPaths.CarpetaXml,
            Width = 300,
            Location = new Point(22, 52),
            ReadOnly = true
        };
        var btnExaXml = CrearBotonAccion("Examinar...", Tema.Papel, Tema.Tinta);
        btnExaXml.Location = new Point(332, 49);
        btnExaXml.Click += (_, _) =>
        {
            using var dlg = new FolderBrowserDialog { SelectedPath = AppPaths.CarpetaXml };
            if (dlg.ShowDialog(this) == DialogResult.OK)
            {
                AppPaths.EstablecerCarpeta(dlg.SelectedPath);
                DbService.GuardarConfig("CarpetaXml", dlg.SelectedPath);
                txtPathXml.Text = dlg.SelectedPath;
                CargarDatosYEscaneo();
            }
        };
        pnlXml.Controls.Add(txtPathXml);
        pnlXml.Controls.Add(btnExaXml);

        // Group 2: Base de Datos Interna
        var pnlDb = CrearPanelCard("Base de Datos Interna SQLite", 470, 140);
        var lblDbInfo = new Label
        {
            Text = "Los datos de cuentas, reglas y pólizas están almacenados internamente en la base de datos de la aplicación.",
            Location = new Point(22, 46),
            Size = new Size(426, 38),
            ForeColor = Tema.Apagado
        };
        var btnReImp = CrearBotonAccion("Re-importar desde CSVs locales", Tema.Papel, Tema.Tinta);
        btnReImp.Location = new Point(22, 90);
        btnReImp.Click += (_, _) =>
        {
            DbService.InicializarBaseDatos();
            CargarDatosYEscaneo();
            MessageBox.Show(this, "Datos re-importados desde archivos CSV si existían.", "Éxito", MessageBoxButtons.OK, MessageBoxIcon.Information);
        };
        pnlDb.Controls.Add(lblDbInfo);
        pnlDb.Controls.Add(btnReImp);

        // Group: Origen de los XML del Visor (carpeta del proyecto o empresa del ADD)
        var pnlOrigenVisor = CrearPanelCard("Origen de los XML del Visor", 470, 196);
        pnlOrigenVisor.Controls.Add(new Label
        {
            Text = "Elige de dónde toma los comprobantes el Visor XML: la carpeta del proyecto o una empresa del ADD.",
            Location = new Point(22, 44),
            Size = new Size(426, 34),
            ForeColor = Tema.Apagado,
            Font = Tema.F(8.5F)
        });

        var cmbOrigenVisor = new ComboBox
        {
            Location = new Point(22, 84),
            Width = 300,
            DropDownStyle = ComboBoxStyle.DropDownList,
            Font = Tema.F(9F)
        };

        var btnFavoritasAdd = CrearBotonAccion("Favoritas…", Tema.Papel, Tema.Tinta);
        btnFavoritasAdd.Location = new Point(330, 82);

        var lblOrigenVisorInfo = new Label
        {
            Text = "",
            Location = new Point(22, 120),
            Size = new Size(426, 40),
            ForeColor = Tema.Apagado,
            Font = Tema.F(8F)
        };

        void LlenarOrigenVisor(IReadOnlyList<AddEmpresa> empresas, string actual, bool sinFavoritas)
        {
            cmbOrigenVisor.SelectedIndexChanged -= OrigenVisorCambiado;
            cmbOrigenVisor.BeginUpdate();
            try
            {
                cmbOrigenVisor.Items.Clear();
                cmbOrigenVisor.Items.Add(new OrigenVisorItem
                {
                    Guid = "",
                    Texto = "Carpeta del proyecto"
                });

                foreach (var emp in empresas.OrderBy(e => e.Nombre, StringComparer.OrdinalIgnoreCase))
                {
                    cmbOrigenVisor.Items.Add(new OrigenVisorItem
                    {
                        Guid = emp.Guid,
                        Texto = string.IsNullOrWhiteSpace(emp.Rfc) ? emp.Nombre : $"{emp.Nombre} · {emp.Rfc}"
                    });
                }

                int idx = 0;
                for (int i = 0; i < cmbOrigenVisor.Items.Count; i++)
                {
                    if (cmbOrigenVisor.Items[i] is OrigenVisorItem it &&
                        it.Guid.Equals(actual, StringComparison.OrdinalIgnoreCase))
                    { idx = i; break; }
                }
                cmbOrigenVisor.SelectedIndex = idx;
            }
            finally
            {
                cmbOrigenVisor.EndUpdate();
                cmbOrigenVisor.SelectedIndexChanged += OrigenVisorCambiado;
            }

            lblOrigenVisorInfo.Text = sinFavoritas
                ? "Sin favoritas: se listan todas las empresas del ADD. Usa «Favoritas…» para dejar solo las que usas."
                : "Solo se listan las empresas marcadas como favoritas.";
        }

        void RefrescarOrigenVisor()
        {
            string actual = VisorOrigenConfig.Origen;
            var favoritas = VisorOrigenConfig.Favoritas;

            LlenarOrigenVisor(favoritas, actual, favoritas.Count == 0);

            if (favoritas.Count == 0)
                _ = CargarOrigenVisorAddAsync(actual);
        }

        async Task CargarOrigenVisorAddAsync(string actual)
        {
            try
            {
                var empresas = await VisorOrigenConfig.CatalogoAddAsync();
                if (IsDisposed) return;

                // Si mientras tanto se marcaron favoritas, esa lista manda.
                if (VisorOrigenConfig.Favoritas.Count > 0) return;

                if (empresas.Count == 0)
                {
                    lblOrigenVisorInfo.Text = "El ADD no devolvió empresas con documentos.";
                    return;
                }

                LlenarOrigenVisor(empresas, actual, true);
            }
            catch (Exception ex)
            {
                if (!IsDisposed)
                    lblOrigenVisorInfo.Text = "No se pudieron leer las empresas del ADD: " + ex.Message;
            }
        }

        void OrigenVisorCambiado(object? sender, EventArgs e)
        {
            if (cmbOrigenVisor.SelectedItem is not OrigenVisorItem item) return;
            VisorOrigenConfig.GuardarOrigen(item.Guid.Length == 0
                ? VisorOrigenConfig.OrigenCarpeta
                : item.Guid);
            _lblStatusText.Text = item.Guid.Length == 0
                ? "Visor XML: usará la carpeta del proyecto."
                : $"Visor XML: usará la empresa del ADD {item.Texto}.";
        }

        btnFavoritasAdd.Click += (_, _) =>
        {
            using var favoritas = new EmpresasFavoritasForm();
            favoritas.ShowDialog(this);
            RefrescarOrigenVisor();
        };

        RefrescarOrigenVisor();

        pnlOrigenVisor.Controls.Add(cmbOrigenVisor);
        pnlOrigenVisor.Controls.Add(btnFavoritasAdd);
        pnlOrigenVisor.Controls.Add(lblOrigenVisorInfo);

        // Group 3: Modalidad de Registro Multi-Concepto
        var pnlModo = CrearPanelCard("Facturas con Varios Conceptos / Movimientos", 470, 208);
        var lblModoDesc = new Label
        {
            Text = "Define cómo se estructurarán los movimientos contables cuando un XML contenga 2 o más conceptos:",
            Location = new Point(22, 44),
            Size = new Size(426, 34),
            ForeColor = Tema.Grafito,
            Font = Tema.FB(8.5F)
        };

        var rdoModo1 = new RadioButton
        {
            Text = "Opción 1: Cargo global a Cta. Banco por el total del CFDI\n             Abono a Cta. Ingreso por cada concepto (Mov. 1, 2, ...)",
            Location = new Point(22, 82),
            Size = new Size(426, 42),
            Checked = _modoMultiConcepto == 1,
            Font = Tema.F(8.5F)
        };

        var rdoModo2 = new RadioButton
        {
            Text = "Opción 2: Cargo a Banco y Abono a Ingreso en parejas por concepto\n             (Cargo Mov 1 - Abono Mov 1, Cargo Mov 2 - Abono Mov 2)",
            Location = new Point(22, 132),
            Size = new Size(426, 42),
            Checked = _modoMultiConcepto == 2,
            Font = Tema.F(8.5F)
        };

        rdoModo1.CheckedChanged += (_, _) =>
        {
            if (rdoModo1.Checked)
            {
                _modoMultiConcepto = 1;
                DbService.GuardarModoMultiConcepto(1);
            }
        };

        rdoModo2.CheckedChanged += (_, _) =>
        {
            if (rdoModo2.Checked)
            {
                _modoMultiConcepto = 2;
                DbService.GuardarModoMultiConcepto(2);
            }
        };

        pnlModo.Controls.Add(lblModoDesc);
        pnlModo.Controls.Add(rdoModo1);
        pnlModo.Controls.Add(rdoModo2);

        // Group: Referencia y concepto para los movimientos del Contabilizador.
        var pnlCamposContabilizador = CrearPanelCard("Referencia y concepto de movimientos", 470, 344);
        var lblReferenciaModo = new Label
        {
            Text = "REFERENCIA",
            Location = new Point(22, 43),
            AutoSize = true,
            Font = Tema.FB(8F),
            ForeColor = Tema.Apagado
        };
        var cmbReferenciaModo = new ComboBox
        {
            Location = new Point(22, 62),
            Width = 426,
            DropDownStyle = ComboBoxStyle.DropDownList,
            Font = Tema.F(8.7F)
        };
        cmbReferenciaModo.Items.AddRange(new object[]
        {
            "Folio del XML",
            "Referencia escrita + folio del XML",
            "Manual por selección de movimientos"
        });
        string modoReferencia = PreferenciasContabilizador.ModoReferencia;
        cmbReferenciaModo.SelectedIndex = modoReferencia switch
        {
            PreferenciasContabilizador.ReferenciaPrefijoFolio => 1,
            PreferenciasContabilizador.ReferenciaManual => 2,
            _ => 0
        };
        var lblPrefijoReferencia = new Label
        {
            Text = "TEXTO DE REFERENCIA (opcional)",
            Location = new Point(22, 92),
            AutoSize = true,
            Font = Tema.FB(7.5F),
            ForeColor = Tema.Apagado
        };
        var txtPrefijoReferencia = new TextBox
        {
            Location = new Point(22, 110),
            Width = 426,
            Text = PreferenciasContabilizador.PrefijoReferencia,
            PlaceholderText = "Ejemplo: FAC"
        };
        var lblAyudaReferencia = new Label
        {
            Text = "La referencia exportada admite hasta 10 caracteres; el prefijo se ajusta para conservar el folio.",
            Location = new Point(22, 139),
            Size = new Size(426, 35),
            Font = Tema.F(7.8F),
            ForeColor = Tema.Apagado
        };

        void ActualizarPrefijoReferencia() =>
            txtPrefijoReferencia.Enabled = cmbReferenciaModo.SelectedIndex == 1;

        cmbReferenciaModo.SelectedIndexChanged += (_, _) =>
        {
            string valor = cmbReferenciaModo.SelectedIndex switch
            {
                1 => PreferenciasContabilizador.ReferenciaPrefijoFolio,
                2 => PreferenciasContabilizador.ReferenciaManual,
                _ => PreferenciasContabilizador.ReferenciaFolioXml
            };
            DbService.GuardarConfig("conta_referencia_modo", valor);
            ActualizarPrefijoReferencia();
        };
        txtPrefijoReferencia.Leave += (_, _) => DbService.GuardarConfig("conta_referencia_prefijo", txtPrefijoReferencia.Text.Trim());
        ActualizarPrefijoReferencia();

        var lblConceptoModo = new Label
        {
            Text = "CONCEPTO",
            Location = new Point(22, 180),
            AutoSize = true,
            Font = Tema.FB(8F),
            ForeColor = Tema.Apagado
        };
        var cmbConceptoModo = new ComboBox
        {
            Location = new Point(22, 199),
            Width = 426,
            DropDownStyle = ComboBoxStyle.DropDownList,
            Font = Tema.F(8.7F)
        };
        cmbConceptoModo.Items.AddRange(new object[]
        {
            "Descripción del XML",
            "Texto escrito + descripción del XML",
            "Proveedor + folio (actual)",
            "Manual por selección de movimientos"
        });
        string modoConcepto = PreferenciasContabilizador.ModoConcepto;
        cmbConceptoModo.SelectedIndex = modoConcepto switch
        {
            PreferenciasContabilizador.ConceptoXml => 0,
            PreferenciasContabilizador.ConceptoPrefijoXml => 1,
            PreferenciasContabilizador.ConceptoManual => 3,
            _ => 2
        };
        var lblPrefijoConcepto = new Label
        {
            Text = "TEXTO PARA ANTEPONER (opcional)",
            Location = new Point(22, 229),
            AutoSize = true,
            Font = Tema.FB(7.5F),
            ForeColor = Tema.Apagado
        };
        var txtPrefijoConcepto = new TextBox
        {
            Location = new Point(22, 247),
            Width = 426,
            Text = PreferenciasContabilizador.PrefijoConcepto,
            PlaceholderText = "Ejemplo: GASTO"
        };
        var lblAyudaConcepto = new Label
        {
            Text = "La descripción se toma del concepto del CFDI. La opción actual conserva el concepto de provisión que ya genera el sistema.",
            Location = new Point(22, 276),
            Size = new Size(426, 42),
            Font = Tema.F(7.8F),
            ForeColor = Tema.Apagado
        };

        void ActualizarPrefijoConcepto() =>
            txtPrefijoConcepto.Enabled = cmbConceptoModo.SelectedIndex == 1;

        cmbConceptoModo.SelectedIndexChanged += (_, _) =>
        {
            string valor = cmbConceptoModo.SelectedIndex switch
            {
                0 => PreferenciasContabilizador.ConceptoXml,
                1 => PreferenciasContabilizador.ConceptoPrefijoXml,
                3 => PreferenciasContabilizador.ConceptoManual,
                _ => PreferenciasContabilizador.ConceptoProveedorFolio
            };
            DbService.GuardarConfig("conta_concepto_modo", valor);
            ActualizarPrefijoConcepto();
        };
        txtPrefijoConcepto.Leave += (_, _) => DbService.GuardarConfig("conta_concepto_prefijo", txtPrefijoConcepto.Text.Trim());
        ActualizarPrefijoConcepto();

        pnlCamposContabilizador.Controls.Add(lblReferenciaModo);
        pnlCamposContabilizador.Controls.Add(cmbReferenciaModo);
        pnlCamposContabilizador.Controls.Add(lblPrefijoReferencia);
        pnlCamposContabilizador.Controls.Add(txtPrefijoReferencia);
        pnlCamposContabilizador.Controls.Add(lblAyudaReferencia);
        pnlCamposContabilizador.Controls.Add(lblConceptoModo);
        pnlCamposContabilizador.Controls.Add(cmbConceptoModo);
        pnlCamposContabilizador.Controls.Add(lblPrefijoConcepto);
        pnlCamposContabilizador.Controls.Add(txtPrefijoConcepto);
        pnlCamposContabilizador.Controls.Add(lblAyudaConcepto);

        // Group 4: Historial de Exportaciones (Detector de Duplicados)
        var pnlHistorial = CrearPanelCard("Historial de Exportaciones (Duplicados)", 470, 140);
        int totalHistorial = DbService.ObtenerHistorialExportaciones().Count;
        var lblHistorialInfo = new Label
        {
            Text = $"Se tienen {totalHistorial} comprobante(s) UUID registrados en el historial para prevenir duplicados en CONTPAQi®.",
            Location = new Point(22, 46),
            Size = new Size(426, 38),
            ForeColor = Tema.Apagado
        };
        var btnLimpiarHist = CrearBotonAccion("Limpiar Historial de Exportaciones", Tema.Papel, Tema.Tinta);
        btnLimpiarHist.Location = new Point(22, 90);
        btnLimpiarHist.Click += (_, _) =>
        {
            var r = MessageBox.Show(this,
                "¿Estás seguro de que deseas limpiar el historial de exportaciones?\n\nAl limpiarlo, el sistema no recordará qué facturas ya fueron exportadas anteriormente.",
                "Limpiar Historial", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            if (r == DialogResult.Yes)
            {
                DbService.LimpiarHistorialExportaciones();
                _mapaHistorialExportaciones.Clear();
                CargarDatosYEscaneo();
                MessageBox.Show(this, "Historial de exportaciones limpiado correctamente.", "Historial Limpiado", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        };
        pnlHistorial.Controls.Add(lblHistorialInfo);
        pnlHistorial.Controls.Add(btnLimpiarHist);

        // Group 5: Guía de Importación CONTPAQi
        var pnlGuia = CrearPanelCard("Instrucciones de Importación en CONTPAQi®", 470, 210);
        var lblGuia = new Label
        {
            Text = "1. Abre CONTPAQi® Contabilidad y selecciona tu empresa.\n" +
                   "2. Ve al menú: Pólizas  >  Cargar Pólizas.\n" +
                   "3. En 'Datos de Entrada': selecciona el archivo 'polizas_importar.txt'.\n" +
                   "4. En 'Configuración de Datos': elige la plantilla estándar 'CT_EST_Poliza_NG.xls'.\n" +
                   "5. Haz clic en 'Cargar' y revisa la bitácora resultante.",
            Location = new Point(22, 46),
            Size = new Size(426, 140),
            Font = Tema.F(8.5F),
            ForeColor = Tema.Texto
        };
        pnlGuia.Controls.Add(lblGuia);

        colIzq.Controls.Add(pnlXml);
        colIzq.Controls.Add(pnlDb);
        colIzq.Controls.Add(pnlHistorial);

        // Group 0: Empresa de CONTPAQi vinculada al cliente actual
        var pnlEmpresa = CrearPanelCard("Empresa de CONTPAQi vinculada", 470, 196);

        var lblEmpNombre = new Label
        {
            Location = new Point(22, 42),
            Size = new Size(426, 22),
            Font = Tema.FB(10F),
            ForeColor = Tema.Tinta,
            AutoEllipsis = true
        };
        var lblEmpCarpeta = new Label
        {
            Location = new Point(22, 66),
            Size = new Size(426, 40),
            ForeColor = Tema.Apagado,
            AutoEllipsis = true
        };
        var btnVincular = CrearBotonAccion("Vincular / cambiar…", Tema.Papel, Tema.Tinta);
        btnVincular.Location = new Point(22, 116);
        btnVincular.Click += (_, _) =>
        {
            if (SesionCliente.Actual == null) return;
            using var f = new EditarClienteForm(SesionCliente.Actual);
            if (f.ShowDialog(this) != DialogResult.OK) return;
            ActualizarDatosClienteSidebar();
            ActualizarResumenEmpresaCard();
            _lblStatusText.Text = string.IsNullOrWhiteSpace(SesionCliente.CarpetaContpaq)
                ? "El cliente quedó sin empresa de CONTPAQi vinculada."
                : $"Empresa de CONTPAQi vinculada: {SesionCliente.CarpetaContpaq}";
        };
        var btnAbrirEmpresa = CrearBotonAccion("Abrir carpeta", Tema.Papel, Tema.Tinta);
        btnAbrirEmpresa.Location = new Point(176, 116);
        btnAbrirEmpresa.Click += (_, _) => AbrirCarpetaContpaq();
        var btnDetectar = CrearBotonAccion("Detectar empresas…", Tema.Papel, Tema.Tinta);
        btnDetectar.Location = new Point(290, 116);
        btnDetectar.Click += (_, _) =>
        {
            using var f = new EmpresasContpaqForm();
            if (f.ShowDialog(this) != DialogResult.OK) return;
            ActualizarResumenEmpresaCard();
            _lblStatusText.Text = $"{f.ClientesCreados} empresa(s) de CONTPAQi importada(s). " +
                                  "Vincúlalas a un cliente desde «Vincular / cambiar…».";
        };

        pnlEmpresa.Controls.Add(lblEmpNombre);
        pnlEmpresa.Controls.Add(lblEmpCarpeta);
        pnlEmpresa.Controls.Add(btnVincular);
        pnlEmpresa.Controls.Add(btnAbrirEmpresa);
        pnlEmpresa.Controls.Add(btnDetectar);

        // Refresca las etiquetas de la tarjeta con el cliente actual.
        void RefrescarEmpresaContpaq()
        {
            var c = SesionCliente.Actual;
            if (c == null)
            {
                lblEmpNombre.Text = "Sin cliente activo";
                lblEmpCarpeta.Text = "";
                return;
            }

            if (string.IsNullOrWhiteSpace(c.CarpetaContpaq))
            {
                lblEmpNombre.Text = "Sin empresa vinculada";
                lblEmpCarpeta.Text = "El TXT se guardará en la carpeta de datos del cliente. " +
                                     "Vincula la empresa para abrir el diálogo directamente en su carpeta.";
                return;
            }

            bool existe = Directory.Exists(c.CarpetaContpaq);
            lblEmpNombre.Text = $"CONTPAQi · {ContpaqEmpresaService.NombreDesdeCarpeta(c.CarpetaContpaq)}";
            lblEmpCarpeta.Text = c.CarpetaContpaq + (existe ? "" : "\n(La carpeta no está disponible)");
        }
        _actualizarTarjetaEmpresa = RefrescarEmpresaContpaq;
        RefrescarEmpresaContpaq();

        colDer.Controls.Add(pnlEmpresa);
        colDer.Controls.Add(pnlOrigenVisor);
        colDer.Controls.Add(pnlModo);
        colDer.Controls.Add(pnlCamposContabilizador);
        colDer.Controls.Add(pnlGuia);

        columnas.Controls.Add(colIzq, 0, 0);
        columnas.Controls.Add(colDer, 1, 0);

        page.Controls.Add(columnas);
        return page;
    }

    private static Panel CrearPanelCard(string titulo, int ancho, int alto)
    {
        var pnl = new Panel
        {
            Width = ancho,
            Height = alto,
            BackColor = Tema.Papel,
            Margin = new Padding(0, 0, 0, 16),
            Padding = new Padding(22)
        };
        Tema.EstilizarTarjeta(pnl);
        var lbl = new Label
        {
            Text = titulo.Trim().ToUpperInvariant(),
            Font = Tema.FB(8.5F),
            ForeColor = Tema.Apagado,
            AutoSize = true,
            Location = new Point(22, 16)
        };
        pnl.Controls.Add(lbl);
        return pnl;
    }

}
