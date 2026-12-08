using System.Data;

namespace XmlToContpaqi;

public sealed class PreviewPolizasForm : Form
{
    public bool Confirmado { get; private set; }

    /// <summary>True si el usuario pidio abrir la captura de metadatos del ADD.</summary>
    public bool AbrirMetadatosAdd { get; private set; }

    /// <summary>UUIDs de los XML incluidos en esta vista previa, sin repetir.</summary>
    public IReadOnlyList<AddTrabajo> UuidsMetadatos { get; private set; } = Array.Empty<AddTrabajo>();

    public PreviewPolizasForm(
        IReadOnlyList<PolizaRow> filas,
        Dictionary<string, CfdiInfo> xmlIndice,
        List<ReglaConfig> reglas,
        string rutaTemporalTxt,
        string rutaFinalTxt,
        Dictionary<string, RegistroExportacion>? mapaHistorial = null,
        int? tipoPolGlobal = null)
    {
        Text = "Vista previa · Pólizas a exportar";
        StartPosition = FormStartPosition.CenterParent;
        Size = new Size(1100, 720);
        MinimumSize = new Size(880, 580);
        Font = Tema.F(9.5F);
        BackColor = Tema.Papel;

        mapaHistorial ??= new Dictionary<string, RegistroExportacion>(StringComparer.OrdinalIgnoreCase);

        // Documentos de esta vista previa, para capturar su Referencia/Observacion en el ADD.
        var uuidsVistos = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var uuidsMetadatos = new List<AddTrabajo>();
        foreach (var f in filas)
        {
            if (!xmlIndice.TryGetValue(f.SerieFolio, out var info)) continue;

            string uuid = (info.Uuid ?? "").Trim();
            if (uuid.Length == 0 || !uuidsVistos.Add(uuid)) continue;

            uuidsMetadatos.Add(new AddTrabajo
            {
                Uuid = uuid,
                SerieFolio = f.SerieFolio,
                Referencia = AddMetadataService.ReferenciaPorDefecto
            });
        }
        UuidsMetadatos = uuidsMetadatos;

        var pnlHeader = new Panel
        {
            Dock = DockStyle.Top,
            Height = 78,
            BackColor = Tema.Papel,
            Padding = new Padding(24, 14, 24, 12)
        };
        Tema.LineaInferior(pnlHeader, Tema.Borde);

        var lblTitulo = new Label
        {
            Text = "Así quedarán tus pólizas antes de generar el archivo",
            Font = Tema.FB(16F),
            ForeColor = Tema.Tinta,
            AutoSize = true,
            Location = new Point(24, 14)
        };

        var lblRuta = new Label
        {
            Text = $"Se exportará en: {rutaFinalTxt}",
            Font = Tema.F(8.5F),
            ForeColor = Tema.Apagado,
            AutoSize = true,
            Location = new Point(25, 44)
        };

        pnlHeader.Controls.Add(lblTitulo);
        pnlHeader.Controls.Add(lblRuta);

        var dtResumen = new DataTable();
        foreach (string c in new[] { "Folio", "Tipo", "Fecha", "Serie-Folio", "Receptor", "Total", "IVA", "Diario aplicado", "Concepto Movimiento", "Concepto Póliza", "Historial" })
            dtResumen.Columns.Add(c);

        int duplicadosContador = 0;

        foreach (var f in filas)
        {
            if (!xmlIndice.TryGetValue(f.SerieFolio, out var info)) continue;
            int diario = AppService.ResolverDiario(f, info, reglas);
            int tFinal = tipoPolGlobal ?? f.TipoPol;
            string tipo = tFinal switch { 1 => "Ingreso", 2 => "Egreso", _ => "Diario" };
            string concPol = !string.IsNullOrWhiteSpace(f.ConceptoPol) ? f.ConceptoPol : (AppService.ResolverRegla(info, reglas)?.ConceptoPoliza ?? "");
            string concMov = !string.IsNullOrWhiteSpace(f.ConceptoMov) ? f.ConceptoMov : info.Descripcion;
            
            decimal importeConcepto = info.SubTotal;
            if (info.Conceptos.Count > 1 && f.ConceptoIdx < info.Conceptos.Count)
            {
                importeConcepto = info.Conceptos[f.ConceptoIdx].Importe;
                concMov = $"[Mov {f.ConceptoIdx + 1}/{info.Conceptos.Count}] {concMov}";
            }

            string historialTexto = "NUEVA";
            if (!string.IsNullOrWhiteSpace(info.Uuid) && mapaHistorial.TryGetValue(info.Uuid, out var prev))
            {
                historialTexto = $"YA EXPORTADA ({prev.FechaExportacion})";
                duplicadosContador++;
            }

            string totalTexto = (info.Conceptos.Count > 1 && f.ConceptoIdx > 0) ? $"Sub: {importeConcepto:N2}" : info.Total.ToString("N2");
            string ivaTexto = (info.Conceptos.Count > 1 && f.ConceptoIdx > 0) ? "-" : info.Iva.ToString("N2");

            dtResumen.Rows.Add(f.FolioPol, tipo, f.FechaOperacion, f.SerieFolio,
                info.Receptor, totalTexto, ivaTexto,
                diario > 0 ? diario.ToString() : "0 (sin regla)", concMov, concPol, historialTexto);
        }

        // Warning banner if duplicates exist
        Panel? pnlWarningBanner = null;
        if (duplicadosContador > 0)
        {
            pnlWarningBanner = new Panel
            {
                Dock = DockStyle.Top,
                Height = 46,
                BackColor = Tema.Superficie,
                Padding = new Padding(24, 11, 24, 11)
            };
            Tema.LineaInferior(pnlWarningBanner, Tema.Tinta);

            var lblWarn = new Label
            {
                Text = $"ATENCIÓN: Se detectaron {duplicadosContador} factura(s) que YA FUERON EXPORTADAS previamente. Revisa las filas resaltadas antes de continuar.",
                Font = Tema.FB(9.5F),
                ForeColor = Tema.Tinta,
                AutoSize = true,
                Location = new Point(24, 13)
            };
            pnlWarningBanner.Controls.Add(lblWarn);
        }

        var grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            ReadOnly = true,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AutoGenerateColumns = false,
            RowHeadersVisible = false,
            BackgroundColor = Tema.Papel,
            BorderStyle = BorderStyle.None,
            EnableHeadersVisualStyles = false,
            ColumnHeadersDefaultCellStyle =
            {
                BackColor = Tema.Papel,
                ForeColor = Tema.Tinta,
                Font = Tema.FB(8F),
                Padding = new Padding(6, 6, 6, 6)
            },
            DefaultCellStyle = { Font = Tema.F(8.5F), SelectionBackColor = Tema.Seleccion, SelectionForeColor = Tema.Tinta },
            AlternatingRowsDefaultCellStyle = { BackColor = Tema.Superficie2 },
            RowTemplate = { Height = 28 }
        };

        foreach (string c in new[] { "Folio", "Tipo", "Fecha", "Serie-Folio", "Historial", "Receptor", "Total", "IVA", "Diario aplicado", "Concepto Movimiento", "Concepto Póliza" })
        {
            var col = new DataGridViewTextBoxColumn { DataPropertyName = c, HeaderText = c, Name = c, ReadOnly = true, SortMode = DataGridViewColumnSortMode.NotSortable };
            if (c == "Receptor" || c == "Concepto Movimiento" || c == "Concepto Póliza") col.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            else col.Width = c switch
            {
                "Tipo" => 70,
                "Fecha" => 85,
                "Serie-Folio" => 90,
                "Historial" => 165,
                "Total" => 90,
                "IVA" => 75,
                "Diario aplicado" => 90,
                _ => 50
            };
            grid.Columns.Add(col);
        }

        var fontBold = new Font(grid.Font, FontStyle.Bold);
        FormClosed += (_, _) => fontBold.Dispose();

        grid.CellFormatting += (s, e) =>
        {
            if (e.RowIndex < 0) return;
            var valHistorial = grid.Rows[e.RowIndex].Cells["Historial"].Value?.ToString() ?? "";
            if (valHistorial.StartsWith("YA EXPORTADA"))
            {
                if (grid.Columns[e.ColumnIndex].Name == "Historial")
                {
                    e.CellStyle!.ForeColor = Tema.Tinta;
                    e.CellStyle.BackColor = Tema.Superficie;
                    e.CellStyle.Font = fontBold;
                }
            }
            else if (grid.Columns[e.ColumnIndex].Name == "Historial")
            {
                e.CellStyle!.ForeColor = Tema.Apagado;
            }
        };

        grid.DataSource = dtResumen;

        var txtCrudo = new TextBox
        {
            Dock = DockStyle.Fill,
            Multiline = true,
            ReadOnly = true,
            ScrollBars = ScrollBars.Both,
            WordWrap = false,
            Font = Tema.FM(8F),
            BackColor = Tema.Papel,
            ForeColor = Tema.Texto,
            BorderStyle = BorderStyle.FixedSingle,
            Tag = "keep"
        };
        try
        {
            txtCrudo.Text = File.ReadAllText(rutaTemporalTxt);
        }
        catch (Exception ex)
        {
            txtCrudo.Text = "(No se pudo leer la vista previa: " + ex.Message + ")";
        }

        var pnlSplit = new SplitContainer
        {
            Dock = DockStyle.Fill,
            Orientation = Orientation.Horizontal,
            SplitterDistance = 340
        };
        pnlSplit.Panel1.Controls.Add(grid);
        pnlSplit.Panel2.Controls.Add(txtCrudo);

        var pnlTxtHost = new Panel
        {
            Dock = DockStyle.Fill,
            Padding = new Padding(24, 16, 24, 0)
        };
        pnlTxtHost.Controls.Add(pnlSplit);

        var pnlBotones = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            Height = 68,
            FlowDirection = FlowDirection.RightToLeft,
            Padding = new Padding(24, 16, 24, 16),
            BackColor = Tema.Papel
        };

        var btnCancelar = new Button
        {
            Text = "Cancelar",
            Width = 120,
            Height = 36,
            FlatStyle = FlatStyle.Flat,
            BackColor = Tema.Papel,
            ForeColor = Tema.Tinta,
            Font = Tema.F(9F),
            DialogResult = DialogResult.Cancel,
            Cursor = Cursors.Hand
        };
        Tema.EstilizarBoton(btnCancelar, primario: false);

        var btnExportar = new Button
        {
            Text = duplicadosContador > 0 ? "Confirmar y Re-exportar TXT" : "Confirmar y Exportar TXT",
            Width = 260,
            Height = 36,
            FlatStyle = FlatStyle.Flat,
            BackColor = Tema.Papel,
            ForeColor = Tema.Tinta,
            Font = Tema.FB(9F),
            DialogResult = DialogResult.OK,
            Cursor = Cursors.Hand
        };
        Tema.EstilizarBoton(btnExportar, primario: true);
        btnExportar.Click += (_, _) => Confirmado = true;

        var btnMetadatos = new Button
        {
            Text = $"Metadatos ADD ({uuidsMetadatos.Count})",
            Width = 190,
            Height = 36,
            FlatStyle = FlatStyle.Flat,
            BackColor = Tema.Papel,
            ForeColor = Tema.Tinta,
            Font = Tema.F(9F),
            Cursor = Cursors.Hand,
            Enabled = uuidsMetadatos.Count > 0
        };
        Tema.EstilizarBoton(btnMetadatos, primario: false);
        btnMetadatos.Click += (_, _) => SolicitarMetadatosAdd(uuidsMetadatos);

        pnlBotones.Controls.Add(btnCancelar);
        pnlBotones.Controls.Add(btnExportar);
        pnlBotones.Controls.Add(btnMetadatos);

        Controls.Add(pnlTxtHost);
        if (pnlWarningBanner != null)
            Controls.Add(pnlWarningBanner);
        Controls.Add(pnlHeader);
        Controls.Add(pnlBotones);

        Tema.Aplicar(this);
    }

    private void SolicitarMetadatosAdd(IReadOnlyList<AddTrabajo> trabajos)
    {
        if (trabajos.Count == 0) return;

        string pregunta =
            $"Se abrirá la pestaña «Metadatos ADD» con {trabajos.Count} documento(s) de esta vista previa.\n\n" +
            "El TXT todavía no se genera: podrás generarlo al terminar la captura.\n\n¿Continuar?";

        if (MessageBox.Show(this, pregunta, "Metadatos ADD",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
            return;

        AbrirMetadatosAdd = true;
        DialogResult = DialogResult.Cancel;
    }
}

