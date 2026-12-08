using System.Data;

namespace XmlToContpaqi;

/// <summary>Genera N juegos de líneas, uno por total capturado o por XML seleccionado.</summary>
public sealed class GenerarPlantillaManualForm : Form
{
    private readonly PlantillaAsiento _plantilla;
    private readonly NumericUpDown _cantidad = new() { Minimum = 1, Maximum = 500, Value = 1, Width = 90 };
    private readonly NumericUpDown _tasa = new() { Minimum = 0, Maximum = 100, Value = 16, DecimalPlaces = 2, Width = 90 };
    private readonly ComboBox _origen = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 170 };
    private readonly DataTable _importes = new();
    private readonly DataGridView _captura = new();
    private readonly DataGridView _vista = new();
    private readonly Label _estado = new() { Dock = DockStyle.Fill, AutoSize = false };
    private readonly List<CfdiInfo> _xmls = new();
    public List<AsientoLinea> Lineas { get; private set; } = new();

    public GenerarPlantillaManualForm(PlantillaAsiento plantilla)
    {
        _plantilla = plantilla;
        Text = "Generar movimientos · " + plantilla.Nombre;
        ClientSize = new Size(960, 640);
        MinimumSize = new Size(900, 600);
        StartPosition = FormStartPosition.CenterParent;
        Font = Tema.F(9F);
        BackColor = Tema.Papel;
        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(16), ColumnCount = 1, RowCount = 6 };
        foreach (int h in new[] { 38, 44, 140, 38 }) layout.RowStyles.Add(new RowStyle(SizeType.Absolute, h));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 44));
        layout.Controls.Add(new Label { Text = "Cada repetición genera todas las líneas de la plantilla. Captura un total por repetición o elige un XML por repetición.", Dock = DockStyle.Fill }, 0, 0);
        var barra = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false };
        _origen.Items.AddRange(new object[] { "Importe manual", "Importe desde XML" });
        _origen.SelectedIndex = 0;
        var elegir = new Button { Text = "Elegir XML…", AutoSize = true, Enabled = false };
        barra.Controls.AddRange(new Control[] { new Label { Text = "Repeticiones", AutoSize = true, Margin = new Padding(0, 7, 6, 0) }, _cantidad,
            _origen, new Label { Text = "IVA %", AutoSize = true, Margin = new Padding(8, 7, 6, 0) }, _tasa, elegir });
        layout.Controls.Add(barra, 0, 1);
        _importes.Columns.Add("Repetición", typeof(int));
        _importes.Columns.Add("Total con IVA", typeof(decimal));
        _captura.Dock = DockStyle.Fill;
        _captura.DataSource = _importes;
        _captura.AllowUserToAddRows = false;
        _captura.AllowUserToDeleteRows = false;
        _captura.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
        _captura.DataBindingComplete += (_, _) => _captura.Columns[0].ReadOnly = true;
        layout.Controls.Add(_captura, 0, 2);
        layout.Controls.Add(_estado, 0, 3);
        _vista.Dock = DockStyle.Fill;
        _vista.ReadOnly = true;
        _vista.AllowUserToAddRows = false;
        _vista.AllowUserToDeleteRows = false;
        _vista.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
        layout.Controls.Add(_vista, 0, 4);
        var acciones = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft };
        var generar = new Button { Text = "Agregar al asiento", AutoSize = true, Height = 32 };
        var revisar = new Button { Text = "Vista previa", AutoSize = true, Height = 32 };
        var cancelar = new Button { Text = "Cancelar", DialogResult = DialogResult.Cancel, AutoSize = true, Height = 32 };
        acciones.Controls.AddRange(new Control[] { generar, revisar, cancelar });
        layout.Controls.Add(acciones, 0, 5);
        Controls.Add(layout);
        CancelButton = cancelar;
        _cantidad.ValueChanged += (_, _) => { SincronizarImportes(); InvalidarVista(); };
        _tasa.ValueChanged += (_, _) => InvalidarVista();
        _importes.ColumnChanged += (_, _) => InvalidarVista();
        _origen.SelectedIndexChanged += (_, _) =>
        {
            bool xml = _origen.SelectedIndex == 1;
            elegir.Enabled = xml;
            _tasa.Enabled = !xml;
            _captura.Enabled = !xml;
            InvalidarVista();
        };
        elegir.Click += (_, _) =>
        {
            using var dialogo = new OpenFileDialog { Filter = "CFDI XML (*.xml)|*.xml", Multiselect = true, Title = "Un XML por repetición" };
            if (dialogo.ShowDialog(this) != DialogResult.OK) return;
            try
            {
                var nuevos = dialogo.FileNames.Select(p => AppService.LeerCfdi(p) ?? throw new InvalidOperationException("No se pudo leer " + p)).ToList();
                if (nuevos.Count != (int)_cantidad.Value) throw new InvalidOperationException($"Selecciona exactamente {_cantidad.Value} XML, uno por repetición.");
                if (nuevos.Where(x => x.Uuid.Length > 0).GroupBy(x => x.Uuid, StringComparer.OrdinalIgnoreCase).Any(g => g.Count() > 1))
                    throw new InvalidOperationException("La selección contiene XML duplicados por UUID.");
                _xmls.Clear(); _xmls.AddRange(nuevos); InvalidarVista();
            }
            catch (Exception ex) { Aviso(ex.Message); }
        };
        revisar.Click += (_, _) => Preparar();
        generar.Click += (_, _) => { if (Preparar()) { DialogResult = DialogResult.OK; Close(); } };
        SincronizarImportes();
        InvalidarVista();
        Tema.Aplicar(this);
    }

    private void SincronizarImportes()
    {
        while (_importes.Rows.Count < (int)_cantidad.Value) _importes.Rows.Add(_importes.Rows.Count + 1, 0m);
        while (_importes.Rows.Count > (int)_cantidad.Value) _importes.Rows.RemoveAt(_importes.Rows.Count - 1);
    }

    private void InvalidarVista()
    {
        _vista.DataSource = null;
        Lineas = new();
        _estado.Text = _origen.SelectedIndex == 1 ? $"XML elegidos: {_xmls.Count} / {_cantidad.Value}. Se usarán los importes del comprobante." : "El total incluye IVA. Puedes cambiar la tasa y capturar un importe diferente en cada repetición.";
    }

    private bool Preparar()
    {
        try
        {
            if (!_captura.EndEdit()) return false;
            bool xml = _origen.SelectedIndex == 1;
            if (xml && _xmls.Count != (int)_cantidad.Value) throw new InvalidOperationException("El número de XML debe coincidir con las repeticiones.");
            var lineas = new List<AsientoLinea>();
            for (int i = 0; i < (int)_cantidad.Value; i++)
            {
                var info = xml ? _xmls[i] : null;
                if (info != null && info.TipoComprobante is not ("I" or "E")) throw new InvalidOperationException("Selecciona comprobantes de ingreso o egreso con importes; los complementos de pago requieren otro flujo.");
                decimal total = info?.Total ?? Convert.ToDecimal(_importes.Rows[i]["Total con IVA"]);
                lineas.AddRange(GeneradorPlantillaManual.Generar(_plantilla, total, _tasa.Value, CuentasDisponibles.Todas, info));
            }
            for (int i = 0; i < lineas.Count; i++) lineas[i].Orden = i;
            Lineas = lineas;
            _vista.DataSource = lineas.Select(l => new { Cuenta = l.Cuenta, Nombre = CuentasDisponibles.Todas.FirstOrDefault(c => c.Codigo == l.Cuenta)?.Nombre, l.Cargo, l.Abono, l.Referencia, l.Concepto }).ToList();
            _estado.Text = $"{_cantidad.Value} repeticiones · {lineas.Count} movimientos · Cargos {lineas.Sum(l => l.Cargo):N2} · Abonos {lineas.Sum(l => l.Abono):N2}";
            return true;
        }
        catch (Exception ex) { Lineas = new(); _vista.DataSource = null; Aviso(ex.Message); return false; }
    }
    private void Aviso(string mensaje) => MessageBox.Show(this, mensaje, "Generar movimientos", MessageBoxButtons.OK, MessageBoxIcon.Warning);
}
