using System.Data;

namespace XmlToContpaqi;

/// <summary>FASE 3: Catálogo jerárquico Mayor  Subcuentas, por cliente.</summary>
public sealed class PaginaCatalogo : TabPage
{
    private TreeView _tree = null!;
    private DataGridView _grid = null!;
    private DataTable _dt = null!;
    private TextBox _txtBuscar = null!;
    private List<CuentaCatalogo> _todas = new();
    private Dictionary<string, List<CuentaCatalogo>> _hijos = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _expandidos = new(StringComparer.OrdinalIgnoreCase);
    private bool _arbolInicializado;

    public PaginaCatalogo()
    {
        Text = "Catálogo";
        BackColor = Tema.Superficie;
        Padding = new Padding(24);

        var pnlBar = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 46, FlowDirection = FlowDirection.LeftToRight };
        _txtBuscar = new TextBox { Width = 260, PlaceholderText = "Buscar cuenta...", Margin = new Padding(0, 4, 8, 0) };
        _txtBuscar.TextChanged += (_, _) => Refrescar();
        var btnAddMayor = new Button { Text = "Cuenta mayor", Width = 140, Height = 32, BackColor = Tema.Papel, ForeColor = Tema.Tinta, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand, Margin = new Padding(0, 4, 6, 0) };
        Tema.EstilizarBoton(btnAddMayor, primario: false);
        btnAddMayor.Click += (_, _) => AgregarMayor();
        var btnImportar = new Button { Text = "Importar CONTPAQi", Width = 176, Height = 32, BackColor = Tema.Papel, ForeColor = Tema.Tinta, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand, Margin = new Padding(0, 4, 6, 0) };
        Tema.EstilizarBoton(btnImportar, primario: false);
        btnImportar.Click += (_, _) => ImportarContpaqi();
        var btnAddSub = new Button { Text = "Subcuenta", Width = 130, Height = 32, BackColor = Tema.Papel, ForeColor = Tema.Tinta, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand, Margin = new Padding(0, 4, 6, 0) };
        Tema.EstilizarBoton(btnAddSub, primario: false);
        btnAddSub.Click += (_, _) => AgregarSub();
        var btnDel = new Button { Text = "Eliminar", Width = 110, Height = 32, BackColor = Tema.Papel, ForeColor = Tema.Tinta, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand, Margin = new Padding(0, 4, 6, 0) };
        Tema.EstilizarBoton(btnDel, primario: false);
        btnDel.Click += (_, _) => Eliminar();
        var btnSave = new Button { Text = "Guardar cambios", Width = 150, Height = 32, BackColor = Tema.Papel, ForeColor = Tema.Tinta, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand, Margin = new Padding(0, 4, 0, 0) };
        Tema.EstilizarBoton(btnSave, primario: true);
        btnSave.Click += (_, _) => Guardar();
        pnlBar.Controls.Add(_txtBuscar); pnlBar.Controls.Add(btnAddMayor);
        pnlBar.Controls.Add(btnImportar);
        pnlBar.Controls.Add(btnAddSub); pnlBar.Controls.Add(btnDel); pnlBar.Controls.Add(btnSave);

        var body = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            BackColor = Tema.Superficie,
            Padding = new Padding(0, 6, 0, 0)
        };
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 320F));
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

        var cardLista = new Panel { Dock = DockStyle.Fill, BackColor = Tema.Papel, Margin = new Padding(0, 0, 16, 0) };
        Tema.EstilizarTarjeta(cardLista);

        _tree = new TreeView
        {
            Dock = DockStyle.Fill,
            Padding = new Padding(0),
            BorderStyle = BorderStyle.None,
            BackColor = Tema.Papel,
            ForeColor = Tema.Texto,
            Font = Tema.F(9.5F),
            FullRowSelect = true,
            HideSelection = false,
            ShowLines = true,
            ShowRootLines = true,
            ShowPlusMinus = true,
            ShowNodeToolTips = true,
            ItemHeight = 26,
            DrawMode = TreeViewDrawMode.OwnerDrawText
        };
        _tree.AfterSelect += (_, _) => { if (!_actualizando) Refrescar(); };
        _tree.AfterExpand += (_, e) =>
        {
            if (e.Node?.Tag is CuentaCatalogo c) _expandidos.Add(c.Codigo);
        };
        _tree.AfterCollapse += (_, e) =>
        {
            if (e.Node?.Tag is CuentaCatalogo c) _expandidos.Remove(c.Codigo);
        };
        _tree.DrawNode += DibujarNodoCuenta;

        var cardGrid = new Panel { Dock = DockStyle.Fill, BackColor = Tema.Papel, Margin = new Padding(0) };
        Tema.EstilizarTarjeta(cardGrid);

        _dt = new DataTable();
        _dt.Columns.Add("Codigo"); _dt.Columns.Add("Nombre"); _dt.Columns.Add("Naturaleza");
        _grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            AutoGenerateColumns = false,
            BackgroundColor = Tema.Papel,
            RowHeadersVisible = false,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            MultiSelect = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect
        };
        _grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Codigo", HeaderText = "Código", Name = "Codigo", Width = 130, ReadOnly = true });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Nombre", HeaderText = "Nombre", Name = "Nombre", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Naturaleza", HeaderText = "Naturaleza", Name = "Naturaleza", Width = 110 });
        _grid.DataSource = _dt;

        cardLista.Controls.Add(_tree);
        cardGrid.Controls.Add(_grid);
        body.Controls.Add(cardLista, 0, 0);
        body.Controls.Add(cardGrid, 1, 0);

        Controls.Add(body);
        Controls.Add(pnlBar);
        Tema.Aplicar(this);
        Recargar();
    }

    private bool _actualizando = false;

    private void Recargar()
    {
        _actualizando = true;
        try
        {
            _todas = DbService.ObtenerCatalogo();
            if (_todas.Count == 0) SembrarBase();
            _todas = DbService.ObtenerCatalogo();

            string? sel = (_tree.SelectedNode?.Tag as CuentaCatalogo)?.Codigo;
            GuardarExpansion(_tree.Nodes);

            _hijos = _todas
                .Where(c => !string.IsNullOrWhiteSpace(c.Padre))
                .GroupBy(c => c.Padre, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(
                    g => g.Key,
                    g => g.OrderBy(c => c.Codigo, StringComparer.OrdinalIgnoreCase).ToList(),
                    StringComparer.OrdinalIgnoreCase);

            var codigos = _todas.Select(c => c.Codigo).ToHashSet(StringComparer.OrdinalIgnoreCase);
            var raices = _todas
                .Where(c => string.IsNullOrWhiteSpace(c.Padre) || !codigos.Contains(c.Padre))
                .OrderBy(c => c.Codigo, StringComparer.OrdinalIgnoreCase)
                .ToList();

            bool primeraVez = !_arbolInicializado;
            _tree.BeginUpdate();
            try
            {
                _tree.Nodes.Clear();
                var visitados = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (var raiz in raices)
                {
                    var nodo = CrearNodoCuenta(raiz, visitados);
                    _tree.Nodes.Add(nodo);
                    if (primeraVez || _expandidos.Contains(raiz.Codigo))
                        nodo.Expand();
                }
            }
            finally
            {
                _tree.EndUpdate();
                _arbolInicializado = true;
            }

            // Restaura también la expansión de las subcuentas internas.
            if (!primeraVez && _expandidos.Count > 0)
            {
                _tree.BeginUpdate();
                try { RestaurarExpansion(_tree.Nodes); }
                finally { _tree.EndUpdate(); }
            }

            RestaurarSeleccion(sel);
        }
        finally { _actualizando = false; }
        CuentasDisponibles.Recargar();
        Refrescar();
    }

    /// <summary>Crea el nodo de una cuenta y cuelga recursivamente sus subcuentas.</summary>
    private TreeNode CrearNodoCuenta(CuentaCatalogo cuenta, HashSet<string> visitados)
    {
        var nodo = new TreeNode($"{cuenta.Codigo} · {cuenta.Nombre}")
        {
            Tag = cuenta,
            ToolTipText = $"{cuenta.Codigo} · {cuenta.Nombre}  ({cuenta.Naturaleza})"
        };

        if (!visitados.Add(cuenta.Codigo)) return nodo;

        if (_hijos.TryGetValue(cuenta.Codigo, out var hijos))
            foreach (var hijo in hijos)
                if (!visitados.Contains(hijo.Codigo))
                    nodo.Nodes.Add(CrearNodoCuenta(hijo, visitados));

        return nodo;
    }

    private void GuardarExpansion(TreeNodeCollection nodos)
    {
        foreach (TreeNode nodo in nodos)
        {
            if (nodo.Tag is CuentaCatalogo c)
            {
                if (nodo.IsExpanded) _expandidos.Add(c.Codigo);
                else _expandidos.Remove(c.Codigo);
            }
            GuardarExpansion(nodo.Nodes);
        }
    }

    /// <summary>Vuelve a expandir los nodos que estaban abiertos (cualquier nivel).</summary>
    private void RestaurarExpansion(TreeNodeCollection nodos)
    {
        foreach (TreeNode nodo in nodos)
        {
            if (nodo.Tag is CuentaCatalogo c && _expandidos.Contains(c.Codigo))
                nodo.Expand();
            RestaurarExpansion(nodo.Nodes);
        }
    }

    private void RestaurarSeleccion(string? codigo)
    {
        TreeNode? encontrado = codigo == null ? null : BuscarNodo(_tree.Nodes, codigo);
        encontrado ??= _tree.Nodes.Count > 0 ? _tree.Nodes[0] : null;
        if (encontrado == null) return;

        _tree.SelectedNode = encontrado;
        encontrado.EnsureVisible();
    }

    private static TreeNode? BuscarNodo(TreeNodeCollection nodos, string codigo)
    {
        foreach (TreeNode nodo in nodos)
        {
            if (nodo.Tag is CuentaCatalogo c &&
                c.Codigo.Equals(codigo, StringComparison.OrdinalIgnoreCase))
                return nodo;

            var encontrado = BuscarNodo(nodo.Nodes, codigo);
            if (encontrado != null) return encontrado;
        }
        return null;
    }

    private void DibujarNodoCuenta(object? sender, DrawTreeNodeEventArgs e)
    {
        if (e.Node == null || e.Graphics == null) return;

        bool seleccionado = (e.State & TreeNodeStates.Selected) != 0;

        // e.Bounds en modo OwnerDrawText llega del ancho calculado de la
        // etiqueta, no de la fila: con nombres largos el texto se cortaba a
        // media tarjeta. Se pinta la fila completa y se dibuja sobre el ancho
        // real del árbol.
        int anchoFila = Math.Max(0, _tree.ClientSize.Width);
        var fila = new Rectangle(0, e.Bounds.Y, anchoFila, e.Bounds.Height);

        using (var fondo = new SolidBrush(seleccionado ? Tema.Superficie : Tema.Papel))
            e.Graphics.FillRectangle(fondo, fila);

        if (seleccionado)
        {
            using var marca = new SolidBrush(Tema.BordeFuerte);
            e.Graphics.FillRectangle(marca, 0, e.Bounds.Top, 3, e.Bounds.Height);
        }

        int x = e.Bounds.X + 4;
        var area = new Rectangle(x, e.Bounds.Y,
            Math.Max(0, anchoFila - x - 8), e.Bounds.Height);
        TextRenderer.DrawText(e.Graphics, e.Node.Text, _tree.Font, area,
            seleccionado ? Tema.Tinta : Tema.Texto,
            TextFormatFlags.Left | TextFormatFlags.VerticalCenter |
            TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
    }

    /// <summary>Todas las subcuentas de la rama, incluida la cuenta seleccionada.</summary>
    private List<CuentaCatalogo> RamaSeleccionada(CuentaCatalogo raiz)
    {
        var lista = new List<CuentaCatalogo>();
        var pendientes = new Stack<CuentaCatalogo>();
        var vistos = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        pendientes.Push(raiz);

        while (pendientes.Count > 0)
        {
            var cuenta = pendientes.Pop();
            if (!vistos.Add(cuenta.Codigo)) continue;
            lista.Add(cuenta);

            if (_hijos.TryGetValue(cuenta.Codigo, out var hijos))
                foreach (var hijo in hijos) pendientes.Push(hijo);
        }

        return lista;
    }

    private void ImportarContpaqi()
    {
        using var dlg = new ImportarCatalogoForm();
        if (dlg.ShowDialog(this) == DialogResult.OK)
        {
            _expandidos.Clear();
            _arbolInicializado = false;
            Recargar();
        }
    }

    private void SembrarBase()
    {
        foreach (var (co, no) in new[] { ("1000", "ACTIVO"), ("2000", "PASIVO"), ("3000", "CAPITAL"), ("4000", "INGRESOS"), ("5000", "EGRESOS") })
            DbService.GuardarCuentaCatalogo(new CuentaCatalogo { Codigo = co, Nombre = no, Padre = "", Nivel = 1 });
    }

    private void Refrescar()
    {
        string q = (_txtBuscar.Text ?? "").Trim().ToUpperInvariant();
        _dt.Rows.Clear();

        IEnumerable<CuentaCatalogo> filas;
        if (q.Length > 0)
        {
            filas = _todas.Where(c =>
                c.Codigo.ToUpperInvariant().Contains(q) ||
                c.Nombre.ToUpperInvariant().Contains(q));
        }
        else if (_tree.SelectedNode?.Tag is CuentaCatalogo seleccionada)
        {
            // Muestra la rama completa: subcuentas de las subcuentas.
            filas = RamaSeleccionada(seleccionada);
        }
        else
        {
            filas = _todas.Where(c => c.EsMayor);
        }

        foreach (var s in filas.OrderBy(c => c.Codigo, StringComparer.OrdinalIgnoreCase))
            _dt.Rows.Add(s.Codigo, s.Nombre, s.Naturaleza);
    }

    private void AgregarMayor()
    {
        string co = Microsoft.VisualBasic.Interaction.InputBox("Código de la cuenta mayor (ej. 1100):", "Nueva mayor", "");
        if (string.IsNullOrWhiteSpace(co)) return;
        string no = Microsoft.VisualBasic.Interaction.InputBox("Nombre de la cuenta mayor:", "Nueva mayor", "");
        if (string.IsNullOrWhiteSpace(no)) return;
        DbService.GuardarCuentaCatalogo(new CuentaCatalogo { Codigo = co.Trim(), Nombre = no.Trim(), Padre = "", Nivel = 1 });
        Recargar();
    }

    private void AgregarSub()
    {
        if (_tree.SelectedNode?.Tag is not CuentaCatalogo padre)
        {
            MessageBox.Show(this, "Selecciona en el árbol la cuenta a la que pertenecerá la nueva subcuenta.",
                "Catálogo", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        string sugerido = padre.Codigo.Length >= 11 ? padre.Codigo + "1" : $"{padre.Codigo}-";
        string co = Microsoft.VisualBasic.Interaction.InputBox(
            $"Código de la subcuenta de {padre.Codigo} (ej. {sugerido}):", "Nueva subcuenta", sugerido);
        if (string.IsNullOrWhiteSpace(co)) return;

        string no = Microsoft.VisualBasic.Interaction.InputBox("Nombre de la subcuenta:", "Nueva subcuenta", "");
        if (string.IsNullOrWhiteSpace(no)) return;

        DbService.GuardarCuentaCatalogo(new CuentaCatalogo
        {
            Codigo = co.Trim(),
            Nombre = no.Trim(),
            Padre = padre.Codigo,
            Nivel = padre.Nivel + 1,
            Naturaleza = padre.Naturaleza
        });
        _todas = DbService.ObtenerCatalogo();
        Recargar();

        if (_tree.SelectedNode?.Tag is CuentaCatalogo nueva && nueva.Codigo == padre.Codigo)
        {
            _tree.SelectedNode.Expand();
            var hijo = BuscarNodo(_tree.SelectedNode.Nodes, co.Trim());
            if (hijo != null)
            {
                _tree.SelectedNode = hijo;
                hijo.EnsureVisible();
            }
        }
    }

    private void Eliminar()
    {
        string co = "";
        if (_grid.CurrentRow != null && !_grid.CurrentRow.IsNewRow)
            co = _grid.CurrentRow.Cells["Codigo"].Value?.ToString() ?? "";
        else if (_tree.SelectedNode?.Tag is CuentaCatalogo m)
            co = m.Codigo;
        if (co.Length == 0) return;
        if (MessageBox.Show(this, $"¿Eliminar {co} y todas sus subcuentas?", "Catálogo", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;
        DbService.EliminarCuentaCatalogo(co);
        Recargar();
    }

    private void Guardar()
    {
        _grid.EndEdit();

        var porCodigo = _todas.ToDictionary(c => c.Codigo, StringComparer.OrdinalIgnoreCase);
        int actualizadas = 0;

        foreach (DataRow r in _dt.Rows)
        {
            if (r.RowState == DataRowState.Deleted) continue;
            string co = (r["Codigo"]?.ToString() ?? "").Trim();
            if (co.Length == 0) continue;

            // Se conserva el padre y el nivel originales: la tabla puede mostrar
            // varias generaciones (cuenta → subcuenta → subcuenta).
            if (!porCodigo.TryGetValue(co, out var cuenta)) continue;

            cuenta.Nombre = (r["Nombre"]?.ToString() ?? "").Trim();
            string naturaleza = (r["Naturaleza"]?.ToString() ?? "").Trim();
            if (naturaleza.Length > 0) cuenta.Naturaleza = naturaleza;

            DbService.GuardarCuentaCatalogo(cuenta);
            actualizadas++;
        }

        _todas = DbService.ObtenerCatalogo();
        MessageBox.Show(this, $"Catálogo guardado ({actualizadas} cuenta(s)).", "Catálogo", MessageBoxButtons.OK, MessageBoxIcon.Information);
        Recargar();
    }
}
