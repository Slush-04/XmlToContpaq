using System.Data;
using System.Diagnostics;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;

namespace XmlToContpaqi;

public sealed partial class MainForm
{
    /// <summary>Refresca nombre, RFC y empresa de CONTPAQi en la barra lateral.</summary>
    private void ActualizarDatosClienteSidebar()
    {
        var c = SesionCliente.Actual;
        _lblCliNom.Text = c?.Nombre ?? "Sin cliente";
        _lblCliRfc.Text = c?.Rfc ?? "";

        if (c == null || string.IsNullOrWhiteSpace(c.CarpetaContpaq))
        {
            _lblCliCarpeta.Text = "Sin empresa CONTPAQi";
            _lblCliCarpeta.ForeColor = Tema.Tenue;
            return;
        }

        bool existe = Directory.Exists(c.CarpetaContpaq);
        string nombre = Path.GetFileName(c.CarpetaContpaq.TrimEnd(
            Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar));
        _lblCliCarpeta.Text = existe ? $"CONTPAQi · {nombre}" : $"CONTPAQi · {nombre} (no disponible)";
        _lblCliCarpeta.ForeColor = existe ? Tema.Apagado : Tema.Tenue;
    }

    private void ActualizarResumenEmpresaCard() => _actualizarTarjetaEmpresa?.Invoke();

    private void AbrirCarpetaContpaq()
    {
        string carpeta = SesionCliente.CarpetaContpaq;
        if (carpeta.Length == 0 || !Directory.Exists(carpeta))
        {
            MessageBox.Show(this,
                "Este cliente no tiene una carpeta de CONTPAQi disponible.\n\n" +
                "Puedes vincularla en Configuración & Datos o al editar el cliente.",
                "Empresa CONTPAQi", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        try { Process.Start(new ProcessStartInfo("explorer.exe", $"\"{carpeta}\"") { UseShellExecute = true }); }
        catch (Exception ex) { MessageBox.Show(this, ex.Message, "Abrir carpeta", MessageBoxButtons.OK, MessageBoxIcon.Warning); }
    }

    private NavButton CrearBotonNav(string texto, int tabIndex, string? icono = null)
    {
        var btn = new NavButton(texto, icono);
        btn.Click += (_, _) => SeleccionarNavegacion(tabIndex);
        _navButtons.Add(btn);
        return btn;
    }

    // --- Barra lateral auto-ocultable (riel de iconos) ---

    private void AjustarPosicionBarra()
    {
        _sidebar.SetBounds(_espacioSidebar.Left, _espacioSidebar.Top,
            _sidebar.Width, _espacioSidebar.Height);
    }

    private void RegistrarRatonBarra(Control control)
    {
        // MouseEnter del panel no se dispara al entrar directamente sobre un hijo.
        control.MouseEnter += (_, _) =>
        {
            _relojSalidaBarra.Reset();
            if (!_barraFijada && !_noExpandirHastaSalir && ActiveForm == this)
                IniciarAnimacion(AnchoBarra);
        };
        control.MouseDown += (_, _) => _focoBarraTeclado = false;
        foreach (Control hijo in control.Controls) RegistrarRatonBarra(hijo);
    }

    protected override bool ProcessDialogKey(Keys keyData)
    {
        bool resultado = base.ProcessDialogKey(keyData);
        if ((keyData & Keys.KeyCode) == Keys.Tab && _sidebar != null && _tmrAnim != null)
        {
            _focoBarraTeclado = _sidebar.ContainsFocus;
            if (_focoBarraTeclado && !_barraFijada)
            {
                _noExpandirHastaSalir = false;
                IniciarAnimacion(AnchoBarra);
            }
        }
        return resultado;
    }

    /// <summary>Fija o libera la barra (Ctrl+B). La preferencia se guarda por equipo.</summary>
    private void AlternarFijarBarra()
    {
        _barraFijada = !_barraFijada;
        TemaPreferencia.GuardarBarraFijada(_barraFijada);

        _noExpandirHastaSalir = false;
        _relojSalidaBarra.Reset();
        _espacioSidebar.Width = _barraFijada ? AnchoBarra : AnchoRiel;
        ActualizarEstadoFijar();

        if (_barraFijada)
        {
            IniciarAnimacion(AnchoBarra);
        }
        else
        {
            var rect = _sidebar.RectangleToScreen(_sidebar.ClientRectangle);
            if (!rect.Contains(Cursor.Position))
            {
                IniciarAnimacion(AnchoRiel);
            }
        }
    }

    private void ActualizarEstadoFijar()
    {
        if (_btnFijar == null) return;

        // Chincheta rellena = barra fija; contorno = auto-ocultable.
        _btnFijar.Font = Tema.Icono(12F);
        _btnFijar.Text = _barraFijada ? "\uE842" : "\uE840";
        _btnFijar.ForeColor = _barraFijada ? Tema.Tinta : Tema.Apagado;
        _tipBarra?.SetToolTip(_btnFijar, _barraFijada
            ? "Barra fija · clic para auto-ocultar (Ctrl+B)"
            : "Auto-ocultar · clic para fijar (Ctrl+B)");
    }

    private void IniciarAnimacion(int objetivo)
    {
        // Los eventos de los hijos no deben reiniciar la transición ya en curso.
        if (_tmrAnim.Enabled && _anchoObjetivo == objetivo) return;
        _anchoObjetivo = objetivo;
        _relojSalidaBarra.Reset();
        if (_sidebar.Width == objetivo)
        {
            _tmrAnim.Stop();
            _relojBarra.Reset();
            AplicarModoCompacto(objetivo <= AnchoRiel);
            return;
        }

        _anchoInicioBarra = _sidebar.Width;
        _relojBarra.Restart();
        // Si Windows tiene desactivadas las animaciones, respetar esa preferencia.
        if (!SystemInformation.IsMenuAnimationEnabled)
        {
            _sidebar.Width = objetivo;
            _tmrAnim.Stop();
            AplicarModoCompacto(objetivo <= AnchoRiel);
            return;
        }
        _tmrAnim.Start();
    }

    /// <summary>Duración real de 180 ms, independiente del número de ticks recibidos.</summary>
    private void PasoAnimacionBarra()
    {
        if (_cerrando || IsDisposed || _sidebar.IsDisposed)
        {
            _tmrAnim?.Stop();
            return;
        }

        double progreso = Math.Clamp(_relojBarra.Elapsed.TotalMilliseconds / DuracionBarraMs, 0, 1);
        double curva = 1 - Math.Pow(1 - progreso, 3);
        _sidebar.Width = (int)Math.Round(_anchoInicioBarra + (_anchoObjetivo - _anchoInicioBarra) * curva);
        if (progreso >= 1)
        {
            _sidebar.Width = _anchoObjetivo;
            _tmrAnim.Stop();
            _relojBarra.Reset();
            AplicarModoCompacto(_anchoObjetivo <= AnchoRiel);
        }
    }

    /// <summary>
    /// Riel (solo iconos) o barra completa.
    /// </summary>
    private void AplicarModoCompacto(bool compacto)
    {
        if (_compactoAplicado && _navCompacto == compacto) return;

        _compactoAplicado = true;
        _navCompacto = compacto;

        _sidebar.SuspendLayout();
        _lblBrand.Visible = !compacto;
        _lblSubBrand.Visible = !compacto;
        _lblMarcaCompacta.Visible = compacto;
        _btnFijar.Visible = !compacto;
        if (!compacto)
        {
            _btnFijar.Left = _pnlBrand.ClientSize.Width - _btnFijar.Width - 12;
            _btnFijar.BringToFront();
        }
        _pnlCliente.Visible = !compacto;

        foreach (var b in _navButtons)
        {
            b.EstablecerCompacto(compacto);
            _tipBarra?.SetToolTip(b, compacto ? b.TextoLargo : string.Empty);
            if (!compacto) _tipBarra?.Hide(b);
        }
        _sidebar.ResumeLayout(true);
    }

    /// <summary>
    /// Muestreo del cursor: detecta entrada y salida de forma continua y sin trabas.
    /// Si el cursor entra mientras se cerraba, revierte la animación inmediatamente.
    /// </summary>
    private void VigilarCursorBarra()
    {
        if (_cerrando || IsDisposed || _sidebar.IsDisposed)
        {
            _tmrHover?.Stop();
            return;
        }

        if (_barraFijada || !Visible || WindowState == FormWindowState.Minimized)
        {
            _relojSalidaBarra.Reset();
            return;
        }

        // La tolerancia solo mantiene abierto el menú: no lo activa desde la tabla.
        var rect = _sidebar.RectangleToScreen(_sidebar.ClientRectangle);
        if (_anchoObjetivo == AnchoBarra) rect.Width += 8;
        bool dentro = ActiveForm == this && rect.Contains(Cursor.Position);

        if (dentro)
        {
            _relojSalidaBarra.Reset();
            if (!_noExpandirHastaSalir && _anchoObjetivo != AnchoBarra)
            {
                IniciarAnimacion(AnchoBarra);
            }
        }
        else
        {
            _noExpandirHastaSalir = false;

            bool focoTeclado = ActiveForm == this && _focoBarraTeclado && _sidebar.ContainsFocus;
            if (_anchoObjetivo != AnchoRiel && !focoTeclado)
            {
                if (!_relojSalidaBarra.IsRunning) _relojSalidaBarra.Start();
                // Una salida breve o cruzar el borde no invierte la animación.
                if (_relojSalidaBarra.ElapsedMilliseconds >= 220)
                {
                    IniciarAnimacion(AnchoRiel);
                }
            }
            else
            {
                _relojSalidaBarra.Reset();
            }
        }
    }

    internal void IrAPestana(int index) => SeleccionarNavegacion(Math.Clamp(index, 0, _navButtons.Count - 1));

    private void SeleccionarNavegacion(int index)
    {
        _tabMain.SelectedIndex = index;
        for (int i = 0; i < _navButtons.Count; i++)
            _navButtons[i].EstablecerActivo(i == index);

        // Con la barra auto-ocultable, al elegir una sección se retira sola
        if (!_barraFijada)
        {
            _noExpandirHastaSalir = true;
            IniciarAnimacion(AnchoRiel);
            ActiveControl = _tabMain;
        }

        switch (index)
        {
            case 0:
                _lblHeaderTitle.Text = "Generador de Pólizas CONTPAQi®";
                _lblHeaderSub.Text = "Edita la configuración de las pólizas que serán exportadas al archivo TXT.";
                break;
            case 1:
                _lblHeaderTitle.Text = "Mapeo de Cuentas por RFC";
                _lblHeaderSub.Text = "Asociación permanente de cuentas contables de Ingreso, Gasto, Banco e IVA.";
                break;
            case 2:
                _lblHeaderTitle.Text = "Reglas de Clasificación Automática";
                _lblHeaderSub.Text = "Palabras clave que determinan automáticamente la cuenta de ingreso y el diario de cada póliza.";
                break;
            case 3:
                _lblHeaderTitle.Text = "Configuración y Base de Datos";
                _lblHeaderSub.Text = "Administración de carpetas, importación/exportación de datos e instrucciones.";
                break;
            case 4:
                _lblHeaderTitle.Text = "Contabilizador · Asientos manuales";
                _lblHeaderSub.Text = "Crea asientos personalizados, guárdalos como plantillas y exporta el TXT para CONTPAQi®.";
                break;
            case 5:
                _lblHeaderTitle.Text = "Catálogo de Cuentas";
                _lblHeaderSub.Text = "Cuentas de mayor y subcuentas del cliente activo. Control total al buscar, editar y agregar.";
                break;
            case 6:
                _lblHeaderTitle.Text = "Conciliación bancaria · Estados de cuenta";
                _lblHeaderSub.Text = "Compara el estado bancario contra el auxiliar de CONTPAQi y revisa movimientos sin pareja.";
                break;
            case 7:
                _lblHeaderTitle.Text = "Control de contabilización por UUID";
                _lblHeaderSub.Text = "Cruza los CFDI del ADD con los asientos y exportaciones de esta app para detectar pendientes y duplicados.";
                break;
        }

        // Las páginas con herramientas propias no necesitan acciones globales ni
        // un buscador que no filtra su contenido.
        bool compacto = index >= 3;
        if (_pnlHeaderAcciones != null)
        {
            _pnlHeaderAcciones.Visible = !compacto;
            _header.Height = compacto ? AltoHeaderCompacto : AltoHeaderCompleto;
            _header.Invalidate();
        }

        FiltrarGridActual();
    }

    private static Button CrearBotonAccion(string texto, Color backColor, Color foreColor)
    {
        // El color de fondo identifica la intención (Tinta = primario) en ambos modos.
        bool primario = backColor.ToArgb() == Tema.Tinta.ToArgb();
        var btn = new Button
        {
            Text = texto,
            AutoSize = true,
            Height = 32,
            FlatStyle = FlatStyle.Flat,
            BackColor = Tema.Papel,
            ForeColor = Tema.Tinta,
            Margin = new Padding(4, 0, 4, 0)
        };
        Tema.EstilizarBoton(btn, primario);
        return btn;
    }

    /// <summary>Alterna el modo claro/oscuro, lo reaplica a todas las ventanas y lo guarda.</summary>
    private void AlternarModoTema()
    {
        Tema.AlternarModo();
        TemaPreferencia.Guardar(Tema.ModoOscuro);
        ActualizarBotonTema();
    }

    private void ActualizarBotonTema()
    {
        if (_lblTema == null) return;

        _lblTema.Text = Tema.ModoOscuro ? "☀ Modo claro" : "◐ Modo oscuro";
        _lblTema.LinkColor = Tema.Apagado;
        _lblTema.VisitedLinkColor = Tema.Apagado;
        _lblTema.ActiveLinkColor = Tema.Tinta;
        _lblTema.ForeColor = Tema.Apagado;
    }

    // --- PÁGINAS ---


}
