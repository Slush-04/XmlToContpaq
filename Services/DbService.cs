using Microsoft.Data.Sqlite;

namespace XmlToContpaqi;

public static class DbService
{
    private static string DbPath => SesionCliente.HayCliente ? SesionCliente.DbPath : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "XmlToContpaqi.db");
    private static string ConnectionString => $"Data Source={DbPath}";

    public static void InicializarBaseDatos()
    {
        try
        {
            string? carpeta = Path.GetDirectoryName(DbPath);
            if (!string.IsNullOrEmpty(carpeta)) Directory.CreateDirectory(carpeta);
        }
        catch { }
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();

        using var cmd = conn.CreateCommand();
        cmd.CommandText = @"
            CREATE TABLE IF NOT EXISTS cuentas (
                rfc TEXT PRIMARY KEY,
                banco TEXT NOT NULL DEFAULT '',
                ingreso TEXT NOT NULL DEFAULT '',
                iva_trasladado TEXT NOT NULL DEFAULT '',
                gasto TEXT NOT NULL DEFAULT '',
                iva_acreditable TEXT NOT NULL DEFAULT '',
                proveedor TEXT NOT NULL DEFAULT ''
            );

            CREATE TABLE IF NOT EXISTS reglas (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                palabras_clave TEXT NOT NULL DEFAULT '',
                cuenta TEXT NOT NULL DEFAULT '',
                nombre TEXT NOT NULL DEFAULT '',
                diario TEXT NOT NULL DEFAULT '',
                orden INTEGER NOT NULL DEFAULT 0
            );

            CREATE TABLE IF NOT EXISTS polizas (
                serie_folio TEXT NOT NULL DEFAULT '',
                concepto_idx INTEGER NOT NULL DEFAULT 0,
                fecha_operacion TEXT NOT NULL DEFAULT '',
                folio_pol TEXT NOT NULL DEFAULT '',
                diario TEXT NOT NULL DEFAULT '',
                tipo_pol INTEGER NOT NULL DEFAULT 1,
                concepto_pol TEXT NOT NULL DEFAULT '',
                concepto_mov TEXT NOT NULL DEFAULT '',
                cta_ingreso TEXT NOT NULL DEFAULT '',
                regla_id INTEGER NOT NULL DEFAULT 0,
                PRIMARY KEY (serie_folio, concepto_idx)
            );

            CREATE TABLE IF NOT EXISTS configuracion (
                clave TEXT PRIMARY KEY,
                valor TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS historial_exportaciones (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                uuid TEXT NOT NULL,
                serie_folio TEXT NOT NULL DEFAULT '',
                receptor TEXT NOT NULL DEFAULT '',
                total REAL NOT NULL DEFAULT 0.0,
                fecha_exportacion TEXT NOT NULL,
                archivo_txt TEXT NOT NULL DEFAULT ''
            );

            CREATE INDEX IF NOT EXISTS idx_historial_uuid ON historial_exportaciones (uuid);
        ";
        cmd.ExecuteNonQuery();

        try
        {
            using var alterCmd = conn.CreateCommand();
            alterCmd.CommandText = "ALTER TABLE reglas ADD COLUMN diario TEXT NOT NULL DEFAULT '';";
            alterCmd.ExecuteNonQuery();
        }
        catch { }

        try
        {
            using var alterCmd = conn.CreateCommand();
            alterCmd.CommandText = "ALTER TABLE reglas ADD COLUMN orden INTEGER NOT NULL DEFAULT 0;";
            alterCmd.ExecuteNonQuery();
        }
        catch { }

        try
        {
            using var alterCmd = conn.CreateCommand();
            alterCmd.CommandText = "ALTER TABLE reglas ADD COLUMN concepto_poliza TEXT NOT NULL DEFAULT '';";
            alterCmd.ExecuteNonQuery();
        }
        catch { }

        try
        {
            using var alterCmd = conn.CreateCommand();
            alterCmd.CommandText = "ALTER TABLE polizas ADD COLUMN concepto_mov TEXT NOT NULL DEFAULT '';";
            alterCmd.ExecuteNonQuery();
        }
        catch { }

        try
        {
            using var alterCmd = conn.CreateCommand();
            alterCmd.CommandText = "ALTER TABLE polizas ADD COLUMN cta_ingreso TEXT NOT NULL DEFAULT '';";
            alterCmd.ExecuteNonQuery();
        }
        catch { }

        try
        {
            using var alterCmd = conn.CreateCommand();
            alterCmd.CommandText = "ALTER TABLE polizas ADD COLUMN regla_id INTEGER NOT NULL DEFAULT 0;";
            alterCmd.ExecuteNonQuery();
        }
        catch { }

        // Migrar tabla polizas de PK simple (serie_folio) a PK compuesta (serie_folio, concepto_idx)
        MigrarPolizasACompositeKey(conn);

        MigrarArchivosCsvSiEsNecesario(conn);
    }

    /// <summary>
    /// Migra la tabla polizas de PK simple (serie_folio) a PK compuesta (serie_folio, concepto_idx).
    /// Si la tabla ya tiene la columna concepto_idx, no hace nada.
    /// </summary>
    private static void MigrarPolizasACompositeKey(SqliteConnection conn)
    {
        // Verificar si la columna concepto_idx ya existe
        bool tieneColumna = false;
        using (var checkCmd = conn.CreateCommand())
        {
            checkCmd.CommandText = "PRAGMA table_info(polizas);";
            using var rdr = checkCmd.ExecuteReader();
            while (rdr.Read())
            {
                string nombre = rdr.GetString(1);
                if (nombre.Equals("concepto_idx", StringComparison.OrdinalIgnoreCase))
                {
                    tieneColumna = true;
                    break;
                }
            }
        }

        if (tieneColumna) return;

        // Recrear tabla con PK compuesta preservando datos existentes
        using var migCmd = conn.CreateCommand();
        migCmd.CommandText = @"
            CREATE TABLE polizas_new (
                serie_folio TEXT NOT NULL DEFAULT '',
                concepto_idx INTEGER NOT NULL DEFAULT 0,
                fecha_operacion TEXT NOT NULL DEFAULT '',
                folio_pol TEXT NOT NULL DEFAULT '',
                diario TEXT NOT NULL DEFAULT '',
                tipo_pol INTEGER NOT NULL DEFAULT 1,
                concepto_pol TEXT NOT NULL DEFAULT '',
                concepto_mov TEXT NOT NULL DEFAULT '',
                cta_ingreso TEXT NOT NULL DEFAULT '',
                regla_id INTEGER NOT NULL DEFAULT 0,
                PRIMARY KEY (serie_folio, concepto_idx)
            );

            INSERT INTO polizas_new (serie_folio, concepto_idx, fecha_operacion, folio_pol, diario, tipo_pol, concepto_pol, concepto_mov, cta_ingreso, regla_id)
            SELECT serie_folio, 0, fecha_operacion, folio_pol, diario, tipo_pol, concepto_pol,
                   COALESCE(concepto_mov, ''), COALESCE(cta_ingreso, ''), COALESCE(regla_id, 0)
            FROM polizas;

            DROP TABLE polizas;
            ALTER TABLE polizas_new RENAME TO polizas;
        ";
        migCmd.ExecuteNonQuery();
    }

    private static void MigrarArchivosCsvSiEsNecesario(SqliteConnection conn)
    {
        string baseDir = AppPaths.BaseDir;

        // 1. Cuentas
        if (ObtenerConteo(conn, "cuentas") == 0)
        {
            string csv = Path.Combine(baseDir, "cuentas.csv");
            if (File.Exists(csv))
            {
                var cuentas = AppService.CargarCuentas(csv);
                foreach (var c in cuentas) GuardarCuentaInternal(conn, c);
            }
        }

        // 2. Reglas
        if (ObtenerConteo(conn, "reglas") == 0)
        {
            string csv = Path.Combine(baseDir, "reglas.csv");
            if (File.Exists(csv))
            {
                var reglas = AppService.CargarReglas(csv);
                foreach (var r in reglas) GuardarReglaInternal(conn, r);
            }
        }

        // 3. Pólizas
        if (ObtenerConteo(conn, "polizas") == 0)
        {
            string csv = Path.Combine(baseDir, "polizas.csv");
            if (File.Exists(csv))
            {
                var polizas = AppService.CargarPolizas(csv);
                foreach (var p in polizas) GuardarPolizaInternal(conn, p);
            }
        }
    }

    private static long ObtenerConteo(SqliteConnection conn, string tabla)
    {
        string tablaSanitizada = tabla switch
        {
            "polizas" => "polizas",
            "cuentas" => "cuentas",
            "reglas" => "reglas",
            "catalogo" => "catalogo",
            "asientos" => "asientos",
            "plantillas" => "plantillas",
            _ => throw new ArgumentException($"Tabla no permitida: {tabla}", nameof(tabla))
        };
        using var cmd = conn.CreateCommand();
        cmd.CommandText = $"SELECT COUNT(*) FROM {tablaSanitizada};";
        return Convert.ToInt64(cmd.ExecuteScalar() ?? 0L);
    }

    // --- CUENTAS ---

    public static List<CuentaConfig> ObtenerCuentas()
    {
        var lista = new List<CuentaConfig>();
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();

        using var cmd = conn.CreateCommand();
        cmd.CommandText = "SELECT rfc, banco, ingreso, iva_trasladado, gasto, iva_acreditable, proveedor FROM cuentas ORDER BY rfc;";
        using var reader = cmd.ExecuteReader();
        while (reader.Read())
        {
            lista.Add(new CuentaConfig
            {
                Rfc = reader.GetString(0),
                Banco = reader.GetString(1),
                Ingreso = reader.GetString(2),
                IVATrasladado = reader.GetString(3),
                Gasto = reader.GetString(4),
                IVAAcreditable = reader.GetString(5),
                Proveedor = reader.GetString(6)
            });
        }
        return lista;
    }

    public static void GuardarCuenta(CuentaConfig c)
    {
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        GuardarCuentaInternal(conn, c);
    }

    public static void GuardarCuentasLote(IEnumerable<CuentaConfig> cuentas)
    {
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        using var tx = conn.BeginTransaction();
        foreach (var c in cuentas) GuardarCuentaInternal(conn, c);
        tx.Commit();
    }

    private static void GuardarCuentaInternal(SqliteConnection conn, CuentaConfig c)
    {
        using var cmd = conn.CreateCommand();
        cmd.CommandText = @"
            INSERT INTO cuentas (rfc, banco, ingreso, iva_trasladado, gasto, iva_acreditable, proveedor)
            VALUES (@rfc, @banco, @ingreso, @iva_trasladado, @gasto, @iva_acreditable, @proveedor)
            ON CONFLICT(rfc) DO UPDATE SET
                banco=excluded.banco,
                ingreso=excluded.ingreso,
                iva_trasladado=excluded.iva_trasladado,
                gasto=excluded.gasto,
                iva_acreditable=excluded.iva_acreditable,
                proveedor=excluded.proveedor;
        ";
        cmd.Parameters.AddWithValue("@rfc", c.Rfc.Trim());
        cmd.Parameters.AddWithValue("@banco", c.Banco.Trim());
        cmd.Parameters.AddWithValue("@ingreso", c.Ingreso.Trim());
        cmd.Parameters.AddWithValue("@iva_trasladado", c.IVATrasladado.Trim());
        cmd.Parameters.AddWithValue("@gasto", c.Gasto.Trim());
        cmd.Parameters.AddWithValue("@iva_acreditable", c.IVAAcreditable.Trim());
        cmd.Parameters.AddWithValue("@proveedor", c.Proveedor.Trim());
        cmd.ExecuteNonQuery();
    }

    public static void EliminarCuenta(string rfc)
    {
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = "DELETE FROM cuentas WHERE rfc = @rfc;";
        cmd.Parameters.AddWithValue("@rfc", rfc.Trim());
        cmd.ExecuteNonQuery();
    }

    // --- REGLAS ---

    public static List<ReglaConfig> ObtenerReglas()
    {
        var lista = new List<ReglaConfig>();
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();

        using var cmd = conn.CreateCommand();
        cmd.CommandText = "SELECT id, palabras_clave, cuenta, nombre, diario, orden, concepto_poliza FROM reglas ORDER BY orden, id;";
        using var reader = cmd.ExecuteReader();
        while (reader.Read())
        {
            lista.Add(new ReglaConfig
            {
                Id = reader.GetInt32(0),
                PalabrasClave = reader.GetString(1),
                Cuenta = reader.GetString(2),
                Nombre = reader.GetString(3),
                Diario = reader.GetString(4),
                Orden = reader.GetInt32(5),
                ConceptoPoliza = reader.GetString(6)
            });
        }
        return lista;
    }

    public static int GuardarRegla(ReglaConfig r)
    {
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        return GuardarReglaInternal(conn, r);
    }

    public static void GuardarReglasLote(IEnumerable<ReglaConfig> reglas)
    {
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        using var tx = conn.BeginTransaction();
        using var cmdDel = conn.CreateCommand();
        cmdDel.CommandText = "DELETE FROM reglas;";
        cmdDel.ExecuteNonQuery();

        foreach (var r in reglas)
        {
            var copia = new ReglaConfig { Id = 0, PalabrasClave = r.PalabrasClave, Cuenta = r.Cuenta, Nombre = r.Nombre, Diario = r.Diario, ConceptoPoliza = r.ConceptoPoliza };
            GuardarReglaInternal(conn, copia);
        }
        tx.Commit();
    }

    private static int GuardarReglaInternal(SqliteConnection conn, ReglaConfig r)
    {
        using var cmd = conn.CreateCommand();
        if (r.Id > 0)
        {
            cmd.CommandText = @"
                UPDATE reglas SET palabras_clave=@p, cuenta=@c, nombre=@n, diario=@d, orden=@o, concepto_poliza=@cp WHERE id=@id;
            ";
            cmd.Parameters.AddWithValue("@id", r.Id);
            cmd.Parameters.AddWithValue("@p", r.PalabrasClave.Trim());
            cmd.Parameters.AddWithValue("@c", r.Cuenta.Trim());
            cmd.Parameters.AddWithValue("@n", r.Nombre.Trim());
            cmd.Parameters.AddWithValue("@d", r.Diario.Trim());
            cmd.Parameters.AddWithValue("@o", r.Orden);
            cmd.Parameters.AddWithValue("@cp", r.ConceptoPoliza.Trim());
            cmd.ExecuteNonQuery();
            return r.Id;
        }

        cmd.CommandText = @"
            INSERT INTO reglas (palabras_clave, cuenta, nombre, diario, orden, concepto_poliza) VALUES (@p, @c, @n, @d, @o, @cp);
            SELECT last_insert_rowid();
        ";
        cmd.Parameters.AddWithValue("@p", r.PalabrasClave.Trim());
        cmd.Parameters.AddWithValue("@c", r.Cuenta.Trim());
        cmd.Parameters.AddWithValue("@n", r.Nombre.Trim());
        cmd.Parameters.AddWithValue("@d", r.Diario.Trim());
        cmd.Parameters.AddWithValue("@o", r.Orden);
        cmd.Parameters.AddWithValue("@cp", r.ConceptoPoliza.Trim());
        return Convert.ToInt32(cmd.ExecuteScalar() ?? 0);
    }

    public static void EliminarRegla(int id)
    {
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = "DELETE FROM reglas WHERE id = @id;";
        cmd.Parameters.AddWithValue("@id", id);
        cmd.ExecuteNonQuery();
    }

    // --- PÓLIZAS ---

    public static List<PolizaRow> ObtenerPolizas()
    {
        var lista = new List<PolizaRow>();
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();

        using var cmd = conn.CreateCommand();
        cmd.CommandText = "SELECT serie_folio, concepto_idx, fecha_operacion, folio_pol, diario, tipo_pol, concepto_pol, concepto_mov, cta_ingreso, regla_id FROM polizas ORDER BY rowid;";
        using var reader = cmd.ExecuteReader();
        while (reader.Read())
        {
            lista.Add(new PolizaRow
            {
                SerieFolio = reader.GetString(0),
                ConceptoIdx = reader.IsDBNull(1) ? 0 : reader.GetInt32(1),
                FechaOperacion = reader.GetString(2),
                FolioPol = reader.GetString(3),
                Diario = reader.GetString(4),
                TipoPol = reader.GetInt32(5),
                ConceptoPol = reader.GetString(6),
                ConceptoMov = reader.FieldCount > 7 ? reader.GetString(7) : "",
                CuentaIngreso = reader.FieldCount > 8 ? reader.GetString(8) : "",
                ReglaId = reader.FieldCount > 9 && !reader.IsDBNull(9) ? reader.GetInt32(9) : 0
            });
        }
        return lista;
    }

    public static void GuardarPolizasLote(IEnumerable<PolizaRow> polizas)
    {
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        using var tx = conn.BeginTransaction();
        // Borrar todo y re-insertar para manejar eliminaciones y cambios de ConceptoIdx
        using (var delCmd = conn.CreateCommand())
        {
            delCmd.CommandText = "DELETE FROM polizas;";
            delCmd.ExecuteNonQuery();
        }
        foreach (var p in polizas) GuardarPolizaInternal(conn, p);
        tx.Commit();
    }

    private static void GuardarPolizaInternal(SqliteConnection conn, PolizaRow p)
    {
        if (string.IsNullOrWhiteSpace(p.SerieFolio)) return;

        using var cmd = conn.CreateCommand();
        cmd.CommandText = @"
            INSERT INTO polizas (serie_folio, concepto_idx, fecha_operacion, folio_pol, diario, tipo_pol, concepto_pol, concepto_mov, cta_ingreso, regla_id)
            VALUES (@sf, @cidx, @fecha, @folio, @diario, @tipo, @concepto, @concepto_mov, @cta_ingreso, @regla_id)
            ON CONFLICT(serie_folio, concepto_idx) DO UPDATE SET
                fecha_operacion=excluded.fecha_operacion,
                folio_pol=excluded.folio_pol,
                diario=excluded.diario,
                tipo_pol=excluded.tipo_pol,
                concepto_pol=excluded.concepto_pol,
                concepto_mov=excluded.concepto_mov,
                cta_ingreso=excluded.cta_ingreso,
                regla_id=excluded.regla_id;
        ";
        cmd.Parameters.AddWithValue("@sf", p.SerieFolio.Trim());
        cmd.Parameters.AddWithValue("@cidx", p.ConceptoIdx);
        cmd.Parameters.AddWithValue("@fecha", p.FechaOperacion.Trim());
        cmd.Parameters.AddWithValue("@folio", p.FolioPol.Trim());
        cmd.Parameters.AddWithValue("@diario", p.Diario.Trim());
        cmd.Parameters.AddWithValue("@tipo", p.TipoPol);
        cmd.Parameters.AddWithValue("@concepto", p.ConceptoPol.Trim());
        cmd.Parameters.AddWithValue("@concepto_mov", p.ConceptoMov.Trim());
        cmd.Parameters.AddWithValue("@cta_ingreso", (p.CuentaIngreso ?? "").Trim());
        cmd.Parameters.AddWithValue("@regla_id", p.ReglaId);
        cmd.ExecuteNonQuery();
    }

    public static void EliminarPoliza(string serieFolio, int conceptoIdx = -1)
    {
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        using var cmd = conn.CreateCommand();
        if (conceptoIdx < 0)
        {
            cmd.CommandText = "DELETE FROM polizas WHERE serie_folio = @sf;";
        }
        else
        {
            cmd.CommandText = "DELETE FROM polizas WHERE serie_folio = @sf AND concepto_idx = @cidx;";
            cmd.Parameters.AddWithValue("@cidx", conceptoIdx);
        }
        cmd.Parameters.AddWithValue("@sf", serieFolio.Trim());
        cmd.ExecuteNonQuery();
    }

    public static void LimpiarPolizas()
    {
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = "DELETE FROM polizas;";
        cmd.ExecuteNonQuery();
    }

    // --- CONFIGURACIÓN ---

    public static string ObtenerConfig(string clave, string valorDefecto = "")
    {
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = "SELECT valor FROM configuracion WHERE clave = @c;";
        cmd.Parameters.AddWithValue("@c", clave);
        var obj = cmd.ExecuteScalar();
        return obj != null ? obj.ToString()! : valorDefecto;
    }

    public static void GuardarConfig(string clave, string valor)
    {
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = @"
            INSERT INTO configuracion (clave, valor) VALUES (@c, @v)
            ON CONFLICT(clave) DO UPDATE SET valor=excluded.valor;
        ";
        cmd.Parameters.AddWithValue("@c", clave);
        cmd.Parameters.AddWithValue("@v", valor);
        cmd.ExecuteNonQuery();
    }

    public static int ObtenerTipoPolGlobal() =>
        int.TryParse(ObtenerConfig("tipo_pol_global", "1"), out int v) ? v : 1;

    public static void GuardarTipoPolGlobal(int tipo) =>
        GuardarConfig("tipo_pol_global", tipo.ToString());

    public static int ObtenerModoMultiConcepto() =>
        int.TryParse(ObtenerConfig("modo_multi_concepto", "1"), out int v) ? v : 1;

    public static void GuardarModoMultiConcepto(int modo) =>
        GuardarConfig("modo_multi_concepto", modo.ToString());

    // --- HISTORIAL DE EXPORTACIONES (DETECTOR DE DUPLICADOS) ---

    public static void RegistrarExportacion(IEnumerable<RegistroExportacion> registros)
    {
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        using var tx = conn.BeginTransaction();

        foreach (var r in registros)
        {
            if (string.IsNullOrWhiteSpace(r.Uuid)) continue;

            using var cmd = conn.CreateCommand();
            cmd.CommandText = @"
                INSERT INTO historial_exportaciones (uuid, serie_folio, receptor, total, fecha_exportacion, archivo_txt)
                VALUES (@u, @sf, @rec, @tot, @fe, @arch);
            ";
            cmd.Parameters.AddWithValue("@u", r.Uuid.Trim().ToUpperInvariant());
            cmd.Parameters.AddWithValue("@sf", r.SerieFolio.Trim());
            cmd.Parameters.AddWithValue("@rec", r.Receptor.Trim());
            cmd.Parameters.AddWithValue("@tot", (double)r.Total);
            cmd.Parameters.AddWithValue("@fe", r.FechaExportacion);
            cmd.Parameters.AddWithValue("@arch", r.ArchivoTxt);
            cmd.ExecuteNonQuery();
        }

        tx.Commit();
    }

    public static List<RegistroExportacion> ObtenerHistorialExportaciones()
    {
        var lista = new List<RegistroExportacion>();
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();

        using var cmd = conn.CreateCommand();
        cmd.CommandText = "SELECT id, uuid, serie_folio, receptor, total, fecha_exportacion, archivo_txt FROM historial_exportaciones ORDER BY id DESC;";
        using var reader = cmd.ExecuteReader();
        while (reader.Read())
        {
            lista.Add(new RegistroExportacion
            {
                Id = reader.GetInt32(0),
                Uuid = reader.GetString(1),
                SerieFolio = reader.GetString(2),
                Receptor = reader.GetString(3),
                Total = Convert.ToDecimal(reader.GetDouble(4)),
                FechaExportacion = reader.GetString(5),
                ArchivoTxt = reader.GetString(6)
            });
        }
        return lista;
    }

    public static Dictionary<string, RegistroExportacion> ObtenerMapaUuidsExportados()
    {
        var mapa = new Dictionary<string, RegistroExportacion>(StringComparer.OrdinalIgnoreCase);
        var historial = ObtenerHistorialExportaciones();
        foreach (var r in historial)
        {
            if (!string.IsNullOrWhiteSpace(r.Uuid) && !mapa.ContainsKey(r.Uuid))
            {
                mapa[r.Uuid] = r; // Al estar ordenado por id DESC, la primera ocurrencia es la más reciente
            }
        }
        return mapa;
    }

    public static void LimpiarHistorialExportaciones()
    {
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = "DELETE FROM historial_exportaciones;";
        cmd.ExecuteNonQuery();
    }

    // --- CATÁLOGO JERÁRQUICO (FASE 3) ---
    public static void AsegurarTablasContabilizador()
    {
        try
        {
            string? carpeta = Path.GetDirectoryName(DbPath);
            if (!string.IsNullOrEmpty(carpeta)) Directory.CreateDirectory(carpeta);
        }
        catch { }
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = @"
            CREATE TABLE IF NOT EXISTS catalogo (
                codigo TEXT PRIMARY KEY,
                nombre TEXT NOT NULL DEFAULT '',
                padre TEXT NOT NULL DEFAULT '',
                nivel INTEGER NOT NULL DEFAULT 1,
                naturaleza TEXT NOT NULL DEFAULT 'Deudora'
            );
            CREATE TABLE IF NOT EXISTS plantillas (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                nombre TEXT NOT NULL DEFAULT '',
                descripcion TEXT NOT NULL DEFAULT '',
                tipo TEXT NOT NULL DEFAULT 'MANUAL',
                cuenta_cargo TEXT NOT NULL DEFAULT '',
                cuenta_iva TEXT NOT NULL DEFAULT '',
                cuenta_abono TEXT NOT NULL DEFAULT '',
                cuenta_cuadre TEXT NOT NULL DEFAULT '',
                detectar_proveedor INTEGER NOT NULL DEFAULT 1,
                tipo_pol INTEGER NOT NULL DEFAULT 2
            );
            CREATE TABLE IF NOT EXISTS plantilla_lineas (
                plantilla_id INTEGER NOT NULL,
                orden INTEGER NOT NULL DEFAULT 0,
                cuenta TEXT NOT NULL DEFAULT '',
                concepto TEXT NOT NULL DEFAULT '',
                referencia TEXT NOT NULL DEFAULT '',
                tipo_mov INTEGER NOT NULL DEFAULT 0,
                PRIMARY KEY (plantilla_id, orden)
            );
            CREATE TABLE IF NOT EXISTS asientos (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                fecha TEXT NOT NULL DEFAULT '',
                folio TEXT NOT NULL DEFAULT '',
                tipo_pol INTEGER NOT NULL DEFAULT 3,
                concepto TEXT NOT NULL DEFAULT '',
                observacion TEXT NOT NULL DEFAULT '',
                uuids_xml TEXT NOT NULL DEFAULT '[]',
                periodo TEXT NOT NULL DEFAULT ''
            );
            CREATE TABLE IF NOT EXISTS asiento_lineas (
                asiento_id INTEGER NOT NULL,
                orden INTEGER NOT NULL DEFAULT 0,
                cuenta TEXT NOT NULL DEFAULT '',
                concepto TEXT NOT NULL DEFAULT '',
                referencia TEXT NOT NULL DEFAULT '',
                cargo REAL NOT NULL DEFAULT 0,
                abono REAL NOT NULL DEFAULT 0,
                PRIMARY KEY (asiento_id, orden)
            );
        ";
        cmd.ExecuteNonQuery();

        // Bases creadas antes de la columna Referencia: se agrega sin perder datos.
        AsegurarColumna(conn, "plantilla_lineas", "referencia", "TEXT NOT NULL DEFAULT ''");
        AsegurarColumna(conn, "plantilla_lineas", "importe_origen", "TEXT NOT NULL DEFAULT 'Sin asignar'");
        AsegurarColumna(conn, "plantilla_lineas", "detectar_proveedor_xml", "INTEGER NOT NULL DEFAULT 0");
        AsegurarColumna(conn, "asiento_lineas", "referencia", "TEXT NOT NULL DEFAULT ''");

        // Plantillas de provisión desde XML (copiadora) y observaciones de asientos.
        AsegurarColumna(conn, "plantillas", "tipo", "TEXT NOT NULL DEFAULT 'MANUAL'");
        AsegurarColumna(conn, "plantillas", "cuenta_cargo", "TEXT NOT NULL DEFAULT ''");
        AsegurarColumna(conn, "plantillas", "cuenta_iva", "TEXT NOT NULL DEFAULT ''");
        AsegurarColumna(conn, "plantillas", "cuenta_abono", "TEXT NOT NULL DEFAULT ''");
        AsegurarColumna(conn, "plantillas", "cuenta_cuadre", "TEXT NOT NULL DEFAULT ''");
        AsegurarColumna(conn, "plantillas", "detectar_proveedor", "INTEGER NOT NULL DEFAULT 1");
        AsegurarColumna(conn, "plantillas", "tipo_pol", "INTEGER NOT NULL DEFAULT 2");
        AsegurarColumna(conn, "asientos", "observacion", "TEXT NOT NULL DEFAULT ''");
        AsegurarColumna(conn, "asientos", "uuids_xml", "TEXT NOT NULL DEFAULT '[]'");
        AsegurarColumna(conn, "asientos", "periodo", "TEXT NOT NULL DEFAULT ''");
    }

    /// <summary>Agrega una columna a una tabla existente si todavía no está.</summary>
    private static void AsegurarColumna(SqliteConnection conn, string tabla, string columna, string definicion)
    {
        bool existe = false;
        using (var info = conn.CreateCommand())
        {
            info.CommandText = $"PRAGMA table_info({tabla});";
            using var r = info.ExecuteReader();
            while (r.Read())
            {
                if (string.Equals(r.GetString(1), columna, StringComparison.OrdinalIgnoreCase))
                {
                    existe = true;
                    break;
                }
            }
        }
        if (existe) return;

        using var alter = conn.CreateCommand();
        alter.CommandText = $"ALTER TABLE {tabla} ADD COLUMN {columna} {definicion};";
        alter.ExecuteNonQuery();
    }

    public static List<CuentaCatalogo> ObtenerCatalogo()
    {
        AsegurarTablasContabilizador();
        var lista = new List<CuentaCatalogo>();
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = "SELECT codigo, nombre, padre, nivel, naturaleza FROM catalogo ORDER BY codigo;";
        using var r = cmd.ExecuteReader();
        while (r.Read())
            lista.Add(new CuentaCatalogo { Codigo = r.GetString(0), Nombre = r.GetString(1), Padre = r.GetString(2), Nivel = r.GetInt32(3), Naturaleza = r.GetString(4) });
        return lista;
    }

    public static void GuardarCuentaCatalogo(CuentaCatalogo c)
    {
        AsegurarTablasContabilizador();
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        GuardarCuentaCatalogoInternal(conn, c);
    }

    private static void GuardarCuentaCatalogoInternal(SqliteConnection conn, CuentaCatalogo c)
    {
        using var cmd = conn.CreateCommand();
        cmd.CommandText = @"INSERT INTO catalogo (codigo, nombre, padre, nivel, naturaleza) VALUES (@co,@no,@pa,@ni,@na)
            ON CONFLICT(codigo) DO UPDATE SET nombre=excluded.nombre, padre=excluded.padre, nivel=excluded.nivel, naturaleza=excluded.naturaleza;";
        cmd.Parameters.AddWithValue("@co", (c.Codigo ?? "").Trim());
        cmd.Parameters.AddWithValue("@no", (c.Nombre ?? "").Trim());
        cmd.Parameters.AddWithValue("@pa", (c.Padre ?? "").Trim());
        cmd.Parameters.AddWithValue("@ni", c.Nivel);
        cmd.Parameters.AddWithValue("@na", string.IsNullOrWhiteSpace(c.Naturaleza) ? "Deudora" : c.Naturaleza.Trim());
        cmd.ExecuteNonQuery();
    }

    /// <summary>Agrega o actualiza cuentas del catálogo sin borrar las existentes.</summary>
    public static void GuardarCatalogoLote(IEnumerable<CuentaCatalogo> cuentas)
    {
        AsegurarTablasContabilizador();
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        using var tx = conn.BeginTransaction();
        foreach (var c in cuentas)
        {
            if (string.IsNullOrWhiteSpace(c.Codigo)) continue;
            GuardarCuentaCatalogoInternal(conn, c);
        }
        tx.Commit();
    }

    /// <summary>Reemplaza por completo el catálogo con las cuentas indicadas.</summary>
    public static void ReemplazarCatalogo(IEnumerable<CuentaCatalogo> cuentas)
    {
        AsegurarTablasContabilizador();
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        using var tx = conn.BeginTransaction();
        using (var del = conn.CreateCommand())
        {
            del.CommandText = "DELETE FROM catalogo;";
            del.Transaction = tx;
            del.ExecuteNonQuery();
        }
        foreach (var c in cuentas)
        {
            if (string.IsNullOrWhiteSpace(c.Codigo)) continue;
            GuardarCuentaCatalogoInternal(conn, c);
        }
        tx.Commit();
    }

    public static int ContarCatalogo()
    {
        AsegurarTablasContabilizador();
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = "SELECT COUNT(*) FROM catalogo;";
        return Convert.ToInt32(cmd.ExecuteScalar() ?? 0);
    }

    public static void EliminarCuentaCatalogo(string codigo)
    {
        AsegurarTablasContabilizador();
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        using var cmd = conn.CreateCommand();
        // Elimina la cuenta y toda su descendencia (subcuentas de subcuentas).
        cmd.CommandText = @"
            WITH RECURSIVE rama(codigo) AS (
                SELECT codigo FROM catalogo WHERE codigo = @c
                UNION
                SELECT c.codigo FROM catalogo c INNER JOIN rama r ON c.padre = r.codigo
            )
            DELETE FROM catalogo WHERE codigo IN (SELECT codigo FROM rama);";
        cmd.Parameters.AddWithValue("@c", codigo.Trim());
        cmd.ExecuteNonQuery();
    }

    public static List<PlantillaAsiento> ObtenerPlantillas()
    {
        AsegurarTablasContabilizador();
        var lista = new List<PlantillaAsiento>();
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = "SELECT id, nombre, descripcion, tipo, cuenta_cargo, cuenta_iva, cuenta_abono, cuenta_cuadre, detectar_proveedor, tipo_pol FROM plantillas ORDER BY nombre;";
        using var r = cmd.ExecuteReader();
        while (r.Read())
            lista.Add(new PlantillaAsiento
            {
                Id = r.GetInt32(0),
                Nombre = r.GetString(1),
                Descripcion = r.GetString(2),
                Tipo = r.IsDBNull(3) ? "MANUAL" : r.GetString(3),
                CuentaCargo = r.IsDBNull(4) ? "" : r.GetString(4),
                CuentaIva = r.IsDBNull(5) ? "" : r.GetString(5),
                CuentaAbono = r.IsDBNull(6) ? "" : r.GetString(6),
                CuentaCuadre = r.IsDBNull(7) ? "" : r.GetString(7),
                DetectarProveedor = !r.IsDBNull(8) && r.GetInt32(8) != 0,
                TipoPol = r.IsDBNull(9) ? 2 : r.GetInt32(9)
            });
        foreach (var p in lista)
            p.Lineas = ObtenerLineasPlantilla(p.Id);
        return lista;
    }

    public static List<PlantillaLinea> ObtenerLineasPlantilla(int id)
    {
        var l = new List<PlantillaLinea>();
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = "SELECT orden, cuenta, concepto, referencia, tipo_mov, importe_origen, detectar_proveedor_xml FROM plantilla_lineas WHERE plantilla_id=@i ORDER BY orden;";
        cmd.Parameters.AddWithValue("@i", id);
        using var r = cmd.ExecuteReader();
        while (r.Read())
            l.Add(new PlantillaLinea { Orden = r.GetInt32(0), Cuenta = r.GetString(1), Concepto = r.GetString(2), Referencia = r.GetString(3), TipoMov = r.GetInt32(4), ImporteOrigen = r.GetString(5), DetectarProveedorXml = r.GetInt32(6) != 0 });
        return l;
    }

    public static int GuardarPlantilla(PlantillaAsiento p)
    {
        AsegurarTablasContabilizador();
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        int id = p.Id;
        string tipo = string.IsNullOrWhiteSpace(p.Tipo) ? "MANUAL" : p.Tipo.Trim().ToUpperInvariant();
        if (id <= 0)
        {
            using var ins = conn.CreateCommand();
            ins.CommandText = @"INSERT INTO plantillas (nombre, descripcion, tipo, cuenta_cargo, cuenta_iva, cuenta_abono, cuenta_cuadre, detectar_proveedor, tipo_pol)
                VALUES (@n,@d,@t,@cc,@ci,@ca,@cx,@dp,@tp); SELECT last_insert_rowid();";
            ins.Parameters.AddWithValue("@n", p.Nombre.Trim());
            ins.Parameters.AddWithValue("@d", p.Descripcion.Trim());
            ins.Parameters.AddWithValue("@t", tipo);
            ins.Parameters.AddWithValue("@cc", (p.CuentaCargo ?? "").Trim());
            ins.Parameters.AddWithValue("@ci", (p.CuentaIva ?? "").Trim());
            ins.Parameters.AddWithValue("@ca", (p.CuentaAbono ?? "").Trim());
            ins.Parameters.AddWithValue("@cx", (p.CuentaCuadre ?? "").Trim());
            ins.Parameters.AddWithValue("@dp", p.DetectarProveedor ? 1 : 0);
            ins.Parameters.AddWithValue("@tp", p.TipoPol);
            id = Convert.ToInt32(ins.ExecuteScalar() ?? 0);
        }
        else
        {
            using var upd = conn.CreateCommand();
            upd.CommandText = @"UPDATE plantillas SET nombre=@n, descripcion=@d, tipo=@t, cuenta_cargo=@cc, cuenta_iva=@ci,
                cuenta_abono=@ca, cuenta_cuadre=@cx, detectar_proveedor=@dp, tipo_pol=@tp WHERE id=@i;";
            upd.Parameters.AddWithValue("@n", p.Nombre.Trim());
            upd.Parameters.AddWithValue("@d", p.Descripcion.Trim());
            upd.Parameters.AddWithValue("@t", tipo);
            upd.Parameters.AddWithValue("@cc", (p.CuentaCargo ?? "").Trim());
            upd.Parameters.AddWithValue("@ci", (p.CuentaIva ?? "").Trim());
            upd.Parameters.AddWithValue("@ca", (p.CuentaAbono ?? "").Trim());
            upd.Parameters.AddWithValue("@cx", (p.CuentaCuadre ?? "").Trim());
            upd.Parameters.AddWithValue("@dp", p.DetectarProveedor ? 1 : 0);
            upd.Parameters.AddWithValue("@tp", p.TipoPol);
            upd.Parameters.AddWithValue("@i", id);
            upd.ExecuteNonQuery();
            using var del = conn.CreateCommand();
            del.CommandText = "DELETE FROM plantilla_lineas WHERE plantilla_id=@i;";
            del.Parameters.AddWithValue("@i", id);
            del.ExecuteNonQuery();
        }
        int orden = 0;
        foreach (var lin in p.Lineas)
        {
            using var li = conn.CreateCommand();
            li.CommandText = "INSERT INTO plantilla_lineas (plantilla_id, orden, cuenta, concepto, referencia, tipo_mov, importe_origen, detectar_proveedor_xml) VALUES (@p,@o,@c,@co,@r,@t,@io,@dp);";
            li.Parameters.AddWithValue("@io", lin.ImporteOrigen);
            li.Parameters.AddWithValue("@dp", lin.DetectarProveedorXml ? 1 : 0);
            li.Parameters.AddWithValue("@p", id);
            li.Parameters.AddWithValue("@o", orden++);
            li.Parameters.AddWithValue("@c", lin.Cuenta ?? "");
            li.Parameters.AddWithValue("@co", lin.Concepto ?? "");
            li.Parameters.AddWithValue("@r", lin.Referencia ?? "");
            li.Parameters.AddWithValue("@t", lin.TipoMov);
            li.ExecuteNonQuery();
        }
        return id;
    }

    public static void EliminarPlantilla(int id)
    {
        AsegurarTablasContabilizador();
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        using (var a = conn.CreateCommand()) { a.CommandText = "DELETE FROM plantilla_lineas WHERE plantilla_id=@i;"; a.Parameters.AddWithValue("@i", id); a.ExecuteNonQuery(); }
        using (var b = conn.CreateCommand()) { b.CommandText = "DELETE FROM plantillas WHERE id=@i;"; b.Parameters.AddWithValue("@i", id); b.ExecuteNonQuery(); }
    }

    public static List<AsientoManual> ObtenerAsientos()
    {
        AsegurarTablasContabilizador();
        var lista = new List<AsientoManual>();
        var sinPeriodo = new List<AsientoManual>();
        using (var conn = new SqliteConnection(ConnectionString))
        {
            conn.Open();
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = "SELECT id, fecha, folio, tipo_pol, concepto, observacion, periodo, uuids_xml FROM asientos ORDER BY id DESC;";
                using var r = cmd.ExecuteReader();
                while (r.Read())
                    lista.Add(new AsientoManual
                    {
                        Id = r.GetInt32(0),
                        Fecha = r.GetString(1),
                        Folio = r.GetString(2),
                        TipoPol = r.GetInt32(3),
                        Concepto = r.GetString(4),
                        Observacion = r.IsDBNull(5) ? "" : r.GetString(5),
                        Periodo = r.IsDBNull(6) ? "" : r.GetString(6),
                        UuidsXml = System.Text.Json.JsonSerializer.Deserialize<List<string>>(r.GetString(7)) ?? new()
                    });
            }

            // Relleno diferido: asientos creados antes de existir la columna periodo.
            foreach (var a in lista.Where(a => a.Periodo.Length == 0))
            {
                string periodo = PeriodoUtil.De(a.Fecha);
                if (periodo.Length == 0) continue;
                a.Periodo = periodo;
                sinPeriodo.Add(a);
            }

            foreach (var a in sinPeriodo)
            {
                using var upd = conn.CreateCommand();
                upd.CommandText = "UPDATE asientos SET periodo=@p WHERE id=@i;";
                upd.Parameters.AddWithValue("@p", a.Periodo);
                upd.Parameters.AddWithValue("@i", a.Id);
                upd.ExecuteNonQuery();
            }
        }

        foreach (var a in lista)
            a.Lineas = ObtenerLineasAsiento(a.Id);
        return lista;
    }

    /// <summary>Periodos ("yyyy-MM") presentes en los asientos, del más reciente al más antiguo.</summary>
    public static List<string> ObtenerPeriodosAsientos()
    {
        AsegurarTablasContabilizador();
        var periodos = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = "SELECT DISTINCT periodo FROM asientos WHERE periodo <> '';";
        using var r = cmd.ExecuteReader();
        while (r.Read())
            periodos.Add(r.GetString(0));
        return periodos.OrderByDescending(p => p, StringComparer.OrdinalIgnoreCase).ToList();
    }

    public static List<AsientoLinea> ObtenerLineasAsiento(int id)
    {
        var l = new List<AsientoLinea>();
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = "SELECT orden, cuenta, concepto, referencia, cargo, abono FROM asiento_lineas WHERE asiento_id=@i ORDER BY orden;";
        cmd.Parameters.AddWithValue("@i", id);
        using var r = cmd.ExecuteReader();
        while (r.Read())
            l.Add(new AsientoLinea { Orden = r.GetInt32(0), Cuenta = r.GetString(1), Concepto = r.GetString(2), Referencia = r.GetString(3), Cargo = Convert.ToDecimal(r.GetDouble(4)), Abono = Convert.ToDecimal(r.GetDouble(5)) });
        return l;
    }

    public static int GuardarAsiento(AsientoManual a)
    {
        AsegurarTablasContabilizador();
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        int id = a.Id;
        string periodo = string.IsNullOrWhiteSpace(a.Periodo) ? PeriodoUtil.De(a.Fecha) : PeriodoUtil.Normalizar(a.Periodo);
        if (id <= 0)
        {
            using var ins = conn.CreateCommand();
            ins.CommandText = "INSERT INTO asientos (fecha, folio, tipo_pol, concepto, observacion, periodo, uuids_xml) VALUES (@f,@fo,@t,@c,@o,@p,@u); SELECT last_insert_rowid();";
            ins.Parameters.AddWithValue("@f", a.Fecha);
            ins.Parameters.AddWithValue("@fo", a.Folio);
            ins.Parameters.AddWithValue("@t", a.TipoPol);
            ins.Parameters.AddWithValue("@c", a.Concepto);
            ins.Parameters.AddWithValue("@o", a.Observacion ?? "");
            ins.Parameters.AddWithValue("@p", periodo);
            ins.Parameters.AddWithValue("@u", System.Text.Json.JsonSerializer.Serialize(a.UuidsXml));
            id = Convert.ToInt32(ins.ExecuteScalar() ?? 0);
        }
        else
        {
            using var upd = conn.CreateCommand();
            upd.CommandText = "UPDATE asientos SET fecha=@f, folio=@fo, tipo_pol=@t, concepto=@c, observacion=@o, periodo=@p, uuids_xml=@u WHERE id=@i;";
            upd.Parameters.AddWithValue("@f", a.Fecha);
            upd.Parameters.AddWithValue("@fo", a.Folio);
            upd.Parameters.AddWithValue("@t", a.TipoPol);
            upd.Parameters.AddWithValue("@c", a.Concepto);
            upd.Parameters.AddWithValue("@o", a.Observacion ?? "");
            upd.Parameters.AddWithValue("@p", periodo);
            upd.Parameters.AddWithValue("@u", System.Text.Json.JsonSerializer.Serialize(a.UuidsXml));
            upd.Parameters.AddWithValue("@i", id);
            upd.ExecuteNonQuery();
            using var del = conn.CreateCommand();
            del.CommandText = "DELETE FROM asiento_lineas WHERE asiento_id=@i;";
            del.Parameters.AddWithValue("@i", id);
            del.ExecuteNonQuery();
        }
        int orden = 0;
        foreach (var lin in a.Lineas)
        {
            if (string.IsNullOrWhiteSpace(lin.Cuenta)) continue;
            using var li = conn.CreateCommand();
            li.CommandText = "INSERT INTO asiento_lineas (asiento_id, orden, cuenta, concepto, referencia, cargo, abono) VALUES (@a,@o,@c,@co,@r,@ca,@ab);";
            li.Parameters.AddWithValue("@a", id);
            li.Parameters.AddWithValue("@o", orden++);
            li.Parameters.AddWithValue("@c", lin.Cuenta.Trim());
            li.Parameters.AddWithValue("@co", lin.Concepto ?? "");
            li.Parameters.AddWithValue("@r", lin.Referencia ?? "");
            li.Parameters.AddWithValue("@ca", (double)lin.Cargo);
            li.Parameters.AddWithValue("@ab", (double)lin.Abono);
            li.ExecuteNonQuery();
        }
        return id;
    }

    public static void EliminarAsiento(int id)
    {
        AsegurarTablasContabilizador();
        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        using var transaccion = conn.BeginTransaction();
        using (var a = conn.CreateCommand()) { a.Transaction = transaccion; a.CommandText = "DELETE FROM asiento_lineas WHERE asiento_id=@i;"; a.Parameters.AddWithValue("@i", id); a.ExecuteNonQuery(); }
        using (var b = conn.CreateCommand()) { b.Transaction = transaccion; b.CommandText = "DELETE FROM asientos WHERE id=@i;"; b.Parameters.AddWithValue("@i", id); b.ExecuteNonQuery(); }
        transaccion.Commit();
    }

    // --- CONTROL DE CONTABILIZACIÓN POR UUID ---

    /// <summary>
    /// Mapa UUID → asientos guardados en esta aplicación que lo incluyen.
    /// Se usa para saber qué CFDI ya fueron contabilizados desde el Contabilizador.
    /// </summary>
    public static Dictionary<string, List<UsoAsientoXml>> ObtenerMapaAsientosPorUuid()
    {
        AsegurarTablasContabilizador();
        var mapa = new Dictionary<string, List<UsoAsientoXml>>(StringComparer.OrdinalIgnoreCase);

        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = "SELECT id, fecha, folio, tipo_pol, concepto, periodo, uuids_xml FROM asientos ORDER BY fecha, id;";
        using var r = cmd.ExecuteReader();
        while (r.Read())
        {
            string json = r.IsDBNull(6) ? "[]" : r.GetString(6);
            List<string>? uuids;
            try { uuids = System.Text.Json.JsonSerializer.Deserialize<List<string>>(json); }
            catch { uuids = null; }
            if (uuids == null || uuids.Count == 0) continue;

            var uso = new UsoAsientoXml
            {
                AsientoId = r.GetInt32(0),
                Fecha = r.IsDBNull(1) ? "" : r.GetString(1),
                Folio = r.IsDBNull(2) ? "" : r.GetString(2),
                TipoPol = r.IsDBNull(3) ? 0 : r.GetInt32(3),
                Concepto = r.IsDBNull(4) ? "" : r.GetString(4),
                Periodo = r.IsDBNull(5) ? "" : r.GetString(5)
            };

            foreach (string uuid in uuids
                         .Where(u => !string.IsNullOrWhiteSpace(u))
                         .Select(u => u.Trim().ToUpperInvariant())
                         .Distinct(StringComparer.OrdinalIgnoreCase))
            {
                if (!mapa.TryGetValue(uuid, out var lista))
                {
                    lista = new List<UsoAsientoXml>();
                    mapa[uuid] = lista;
                }
                lista.Add(uso);
            }
        }

        return mapa;
    }

    /// <summary>Mapa UUID → exportaciones a TXT registradas en esta aplicación.</summary>
    public static Dictionary<string, List<UsoExportacionXml>> ObtenerMapaExportacionesPorUuid()
    {
        var mapa = new Dictionary<string, List<UsoExportacionXml>>(StringComparer.OrdinalIgnoreCase);

        using var conn = new SqliteConnection(ConnectionString);
        conn.Open();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = "SELECT uuid, serie_folio, fecha_exportacion, archivo_txt FROM historial_exportaciones ORDER BY id DESC;";
        using var r = cmd.ExecuteReader();
        while (r.Read())
        {
            string uuid = r.IsDBNull(0) ? "" : r.GetString(0).Trim().ToUpperInvariant();
            if (uuid.Length == 0) continue;

            if (!mapa.TryGetValue(uuid, out var lista))
            {
                lista = new List<UsoExportacionXml>();
                mapa[uuid] = lista;
            }

            lista.Add(new UsoExportacionXml
            {
                Uuid = uuid,
                SerieFolio = r.IsDBNull(1) ? "" : r.GetString(1),
                FechaExportacion = r.IsDBNull(2) ? "" : r.GetString(2),
                ArchivoTxt = r.IsDBNull(3) ? "" : r.GetString(3)
            });
        }

        return mapa;
    }
}

