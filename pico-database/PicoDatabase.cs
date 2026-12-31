// pico Database - Windows desktop GUI for episode/title lists stored in SQLite.
// Single-file C# (Windows Forms). Built on first launch by PicoDatabase.bat
// using the C# compiler that ships with Windows. No downloads, no network.
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;

[assembly: AssemblyTitle("pico Database")]
[assembly: AssemblyProduct("pico Database")]
[assembly: AssemblyCompany("Win-tools")]
[assembly: AssemblyDescription("Episode and title lists in SQLite, with import, search and display.")]
[assembly: AssemblyVersion("0.11.0.0")]
[assembly: AssemblyFileVersion("0.11.0.0")]

namespace PicoDatabaseApp
{
    internal static class Program
    {
        public const string Version = "0.11.0";
        private static Mutex singleInstance;

        [STAThread]
        private static void Main(string[] args)
        {
            bool createdNew;
            singleInstance = new Mutex(true, "PicoDatabaseSingleInstance", out createdNew);
            if (!createdNew)
            {
                MessageBox.Show("pico Databaseはすでに起動しています。",
                    "pico Database", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            try
            {
                Application.Run(new MainForm(args));
            }
            catch (DllNotFoundException ex)
            {
                Logger.Write("SQLite library not found: " + ex);
                MessageBox.Show(
                    "Windows標準のSQLite部品 winsqlite3.dll が見つかりませんでした。\n" +
                    "Windows 10以降の環境で実行してください。\n\n詳細は app.log を確認してください。",
                    "pico Database", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            catch (Exception ex)
            {
                Logger.Write("Fatal: " + ex);
                MessageBox.Show("起動に失敗しました。\n\n" + ex.Message +
                    "\n\n詳細は app.log を確認してください。",
                    "pico Database", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            GC.KeepAlive(singleInstance);
        }
    }

    internal static class Logger
    {
        private static readonly string LogPath =
            Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "app.log");

        public static void Write(string message)
        {
            try
            {
                File.AppendAllText(LogPath,
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture) +
                    " " + message + Environment.NewLine, Encoding.UTF8);
            }
            catch
            {
                // Logging must never break the app.
            }
        }
    }

    // Minimal SQLite wrapper over winsqlite3.dll, the SQLite library that
    // ships with Windows 10 and later. All text is passed as UTF-8.
    internal sealed class SqliteDb : IDisposable
    {
        private IntPtr db;

        [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern int sqlite3_open_v2(byte[] filename, out IntPtr db, int flags, IntPtr vfs);
        [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern int sqlite3_close(IntPtr db);
        [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern int sqlite3_prepare_v2(IntPtr db, byte[] sql, int nByte, out IntPtr stmt, IntPtr tail);
        [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern int sqlite3_bind_text(IntPtr stmt, int index, byte[] text, int nByte, IntPtr destructor);
        [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern int sqlite3_bind_null(IntPtr stmt, int index);
        [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern int sqlite3_step(IntPtr stmt);
        [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern int sqlite3_reset(IntPtr stmt);
        [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern int sqlite3_clear_bindings(IntPtr stmt);
        [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern int sqlite3_column_count(IntPtr stmt);
        [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern int sqlite3_column_type(IntPtr stmt, int index);
        [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern IntPtr sqlite3_column_text(IntPtr stmt, int index);
        [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern int sqlite3_column_bytes(IntPtr stmt, int index);
        [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern int sqlite3_finalize(IntPtr stmt);
        [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern IntPtr sqlite3_errmsg(IntPtr db);
        [DllImport("winsqlite3.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern int sqlite3_changes(IntPtr db);

        private const int SqliteOk = 0;
        private const int SqliteRow = 100;
        private const int SqliteDone = 101;
        private const int SqliteNull = 5;

        public SqliteDb(string path)
        {
            int flags = 0x00000002 | 0x00000004 | 0x00010000; // READWRITE | CREATE | FULLMUTEX
            int rc = sqlite3_open_v2(Utf8(path), out db, flags, IntPtr.Zero);
            if (rc != SqliteOk)
            {
                string message = ErrorMessage();
                if (db != IntPtr.Zero) sqlite3_close(db);
                db = IntPtr.Zero;
                throw new InvalidOperationException(
                    "データベースファイルを開けませんでした: " + path + "\n" + message);
            }
            Execute("PRAGMA busy_timeout = 5000", null);
            Execute("CREATE TABLE IF NOT EXISTS \"_title_databases\" (" +
                    "\"uuid\" TEXT PRIMARY KEY, \"name\" TEXT NOT NULL, " +
                    "\"table_name\" TEXT NOT NULL UNIQUE, " +
                    "\"created_at\" TEXT, \"updated_at\" TEXT, " +
                    "\"folder_path\" TEXT NOT NULL DEFAULT '', " +
                    "\"sort_order\" INTEGER NOT NULL DEFAULT 0, " +
                    "\"edited_at\" TEXT, " +
                    "\"deleted\" INTEGER NOT NULL DEFAULT 0)", null);
            Execute("CREATE TABLE IF NOT EXISTS \"_title_folders\" (" +
                    "\"uuid\" TEXT PRIMARY KEY, \"path\" TEXT NOT NULL, " +
                    "\"sort_order\" INTEGER NOT NULL DEFAULT 0, " +
                    "\"edited_at\" TEXT, " +
                    "\"deleted\" INTEGER NOT NULL DEFAULT 0)", null);
            Execute("CREATE TABLE IF NOT EXISTS \"_title_links\" (" +
                    "\"parent_uuid\" TEXT PRIMARY KEY, " +
                    "\"child_uuid\" TEXT NOT NULL UNIQUE)", null);
            Execute("CREATE TABLE IF NOT EXISTS \"_title_settings\" (" +
                    "\"key\" TEXT PRIMARY KEY, \"value\" TEXT)", null);
            EnsureColumn("_title_databases", "folder_path",
                "TEXT NOT NULL DEFAULT ''");
            EnsureColumn("_title_databases", "sort_order",
                "INTEGER NOT NULL DEFAULT 0");
            MigrateStructureTables();
        }

        private void EnsureColumn(string table, string column, string definition)
        {
            List<string[]> rows = Query(
                "PRAGMA table_info(" + QuoteIdent(table) + ")", null);
            foreach (string[] row in rows)
            {
                if (row.Length > 1 && string.Equals(row[1], column,
                        StringComparison.OrdinalIgnoreCase))
                    return;
            }
            Execute("ALTER TABLE " + QuoteIdent(table) + " ADD COLUMN " +
                QuoteIdent(column) + " " + definition, null);
        }

        private bool HasColumn(string table, string column)
        {
            List<string[]> rows = Query(
                "PRAGMA table_info(" + QuoteIdent(table) + ")", null);
            foreach (string[] row in rows)
            {
                if (row.Length > 1 && string.Equals(row[1], column,
                        StringComparison.OrdinalIgnoreCase))
                    return true;
            }
            return false;
        }

        // Databases and folders carry a stable UUID, an edit timestamp and
        // a deletion flag, so copies edited on different devices can be
        // merged later. Older files keyed them by name/path; rebuild those
        // tables once, preserving every row.
        private void MigrateStructureTables()
        {
            if (!HasColumn("_title_databases", "uuid"))
            {
                Execute("CREATE TABLE \"_title_databases_new\" (" +
                    "\"uuid\" TEXT PRIMARY KEY, \"name\" TEXT NOT NULL, " +
                    "\"table_name\" TEXT NOT NULL UNIQUE, " +
                    "\"created_at\" TEXT, \"updated_at\" TEXT, " +
                    "\"folder_path\" TEXT NOT NULL DEFAULT '', " +
                    "\"sort_order\" INTEGER NOT NULL DEFAULT 0, " +
                    "\"edited_at\" TEXT, " +
                    "\"deleted\" INTEGER NOT NULL DEFAULT 0)", null);
                Execute("INSERT INTO \"_title_databases_new\" " +
                    "(\"uuid\", \"name\", \"table_name\", \"created_at\", " +
                    "\"updated_at\", \"folder_path\", \"sort_order\", " +
                    "\"edited_at\", \"deleted\") " +
                    "SELECT 'migrating-' || rowid, \"name\", \"table_name\", \"created_at\", " +
                    "\"updated_at\", \"folder_path\", \"sort_order\", " +
                    "\"updated_at\", 0 FROM \"_title_databases\"", null);
                Execute("DROP TABLE \"_title_databases\"", null);
                Execute("ALTER TABLE \"_title_databases_new\" " +
                    "RENAME TO \"_title_databases\"", null);
            }
            if (!HasColumn("_title_folders", "uuid"))
            {
                Execute("CREATE TABLE \"_title_folders_new\" (" +
                    "\"uuid\" TEXT PRIMARY KEY, \"path\" TEXT NOT NULL, " +
                    "\"sort_order\" INTEGER NOT NULL DEFAULT 0, " +
                    "\"edited_at\" TEXT, " +
                    "\"deleted\" INTEGER NOT NULL DEFAULT 0)", null);
                Execute("INSERT INTO \"_title_folders_new\" " +
                    "(\"uuid\", \"path\", \"sort_order\", \"edited_at\", " +
                    "\"deleted\") SELECT 'migrating-' || rowid, \"path\", \"sort_order\", " +
                    "NULL, 0 FROM \"_title_folders\"", null);
                Execute("DROP TABLE \"_title_folders\"", null);
                Execute("ALTER TABLE \"_title_folders_new\" " +
                    "RENAME TO \"_title_folders\"", null);
            }
            BackfillStructureUuids("_title_databases");
            BackfillStructureUuids("_title_folders");
            Execute("CREATE UNIQUE INDEX IF NOT EXISTS " +
                "\"_title_databases_name_idx\" ON \"_title_databases\" " +
                "(\"name\") WHERE COALESCE(\"deleted\", 0) = 0", null);
            Execute("CREATE UNIQUE INDEX IF NOT EXISTS " +
                "\"_title_folders_path_idx\" ON \"_title_folders\" " +
                "(\"path\") WHERE COALESCE(\"deleted\", 0) = 0", null);
            // Any structural change refreshes edited_at, unless the update
            // sets edited_at itself.
            Execute("CREATE TRIGGER IF NOT EXISTS " +
                "\"_title_databases_touch\" AFTER UPDATE ON " +
                "\"_title_databases\" WHEN NEW.\"edited_at\" IS " +
                "OLD.\"edited_at\" BEGIN UPDATE \"_title_databases\" " +
                "SET \"edited_at\" = strftime('%Y-%m-%d %H:%M:%S', " +
                "'now', 'localtime') WHERE rowid = NEW.rowid; END", null);
            Execute("CREATE TRIGGER IF NOT EXISTS " +
                "\"_title_folders_touch\" AFTER UPDATE ON " +
                "\"_title_folders\" WHEN NEW.\"edited_at\" IS " +
                "OLD.\"edited_at\" BEGIN UPDATE \"_title_folders\" " +
                "SET \"edited_at\" = strftime('%Y-%m-%d %H:%M:%S', " +
                "'now', 'localtime') WHERE rowid = NEW.rowid; END", null);
        }

        private void BackfillStructureUuids(string table)
        {
            List<string[]> rows = Query("SELECT rowid FROM " +
                QuoteIdent(table) +
                " WHERE \"uuid\" IS NULL OR \"uuid\" = '' " +
                "OR \"uuid\" LIKE 'migrating-%'", null);
            foreach (string[] row in rows)
            {
                Execute("UPDATE " + QuoteIdent(table) +
                    " SET \"uuid\" = ? WHERE rowid = ?",
                    new string[] { Guid.NewGuid().ToString("D"), row[0] });
            }
        }

        private static byte[] Utf8(string text)
        {
            return Encoding.UTF8.GetBytes(text + "\0");
        }

        private string ErrorMessage()
        {
            if (db == IntPtr.Zero) return "(no database handle)";
            IntPtr ptr = sqlite3_errmsg(db);
            if (ptr == IntPtr.Zero) return "(unknown error)";
            int length = 0;
            while (Marshal.ReadByte(ptr, length) != 0) length++;
            byte[] bytes = new byte[length];
            Marshal.Copy(ptr, bytes, 0, length);
            return Encoding.UTF8.GetString(bytes);
        }

        private void Check(int rc, string sql)
        {
            if (rc != SqliteOk && rc != SqliteRow && rc != SqliteDone)
                throw new InvalidOperationException("SQLiteエラー: " + ErrorMessage() + "\nSQL: " + sql);
        }

        private IntPtr Prepare(string sql)
        {
            IntPtr stmt;
            byte[] sqlBytes = Encoding.UTF8.GetBytes(sql);
            int rc = sqlite3_prepare_v2(db, sqlBytes, sqlBytes.Length, out stmt, IntPtr.Zero);
            Check(rc, sql);
            if (stmt == IntPtr.Zero)
                throw new InvalidOperationException("空のSQLです: " + sql);
            return stmt;
        }

        private void Bind(IntPtr stmt, string[] parameters, string sql)
        {
            if (parameters == null) return;
            for (int i = 0; i < parameters.Length; i++)
            {
                int rc;
                if (parameters[i] == null)
                {
                    rc = sqlite3_bind_null(stmt, i + 1);
                }
                else
                {
                    // Append a NUL so even an empty string has a non-null
                    // pointer; the byte count excludes it.
                    byte[] bytes = Encoding.UTF8.GetBytes(parameters[i] + "\0");
                    // SQLITE_TRANSIENT is (void*)-1: SQLite copies the text.
                    rc = sqlite3_bind_text(stmt, i + 1, bytes, bytes.Length - 1, new IntPtr(-1));
                }
                Check(rc, sql);
            }
        }

        public List<string[]> Query(string sql, string[] parameters)
        {
            IntPtr stmt = Prepare(sql);
            try
            {
                Bind(stmt, parameters, sql);
                List<string[]> rows = new List<string[]>();
                while (true)
                {
                    int rc = sqlite3_step(stmt);
                    if (rc == SqliteDone) break;
                    Check(rc, sql);
                    int count = sqlite3_column_count(stmt);
                    string[] row = new string[count];
                    for (int i = 0; i < count; i++)
                    {
                        if (sqlite3_column_type(stmt, i) == SqliteNull)
                        {
                            row[i] = "";
                        }
                        else
                        {
                            IntPtr ptr = sqlite3_column_text(stmt, i);
                            int length = sqlite3_column_bytes(stmt, i);
                            if (ptr == IntPtr.Zero || length <= 0)
                            {
                                row[i] = "";
                            }
                            else
                            {
                                byte[] bytes = new byte[length];
                                Marshal.Copy(ptr, bytes, 0, length);
                                row[i] = Encoding.UTF8.GetString(bytes);
                            }
                        }
                    }
                    rows.Add(row);
                }
                return rows;
            }
            finally
            {
                sqlite3_finalize(stmt);
            }
        }

        public int Execute(string sql, string[] parameters)
        {
            IntPtr stmt = Prepare(sql);
            try
            {
                Bind(stmt, parameters, sql);
                int rc = sqlite3_step(stmt);
                if (rc != SqliteDone && rc != SqliteRow) Check(rc, sql);
                // Drain any result rows (PRAGMA etc.).
                while (rc == SqliteRow) rc = sqlite3_step(stmt);
                if (rc != SqliteDone) Check(rc, sql);
                return sqlite3_changes(db);
            }
            finally
            {
                sqlite3_finalize(stmt);
            }
        }

        public void ExecuteMany(string sql, List<string[]> parameterSets)
        {
            IntPtr stmt = Prepare(sql);
            try
            {
                foreach (string[] parameters in parameterSets)
                {
                    Bind(stmt, parameters, sql);
                    int rc = sqlite3_step(stmt);
                    if (rc != SqliteDone && rc != SqliteRow) Check(rc, sql);
                    sqlite3_reset(stmt);
                    sqlite3_clear_bindings(stmt);
                }
            }
            finally
            {
                sqlite3_finalize(stmt);
            }
        }

        public string QuerySingle(string sql, string[] parameters)
        {
            List<string[]> rows = Query(sql, parameters);
            if (rows.Count == 0 || rows[0].Length == 0) return null;
            return rows[0][0];
        }

        public static string QuoteIdent(string name)
        {
            return "\"" + name.Replace("\"", "\"\"") + "\"";
        }

        public void Dispose()
        {
            if (db != IntPtr.Zero)
            {
                sqlite3_close(db);
                db = IntPtr.Zero;
            }
        }
    }

    internal sealed class DatabaseInfo
    {
        public string Name;
        public string TableName;
        public string UpdatedAt;
        public long Count;
        public string FolderPath = "";
        public long SortOrder;
        public string Uuid;
        public string EditedAt;
    }

    internal sealed class SortItem
    {
        public string Label;
        public string Name;
        public string FolderPath;    // set for folders
        public string DatabaseName;  // set for databases
        public long SortOrder;
        public string EarliestDate = "";
        public override string ToString() { return Label; }
    }

    internal sealed class FolderInfo
    {
        public string Path;
        public long SortOrder;
        public string Uuid;
        public string EditedAt;
    }

    internal sealed class RowData
    {
        public long Id;
        public string[] Values;
        public string DatabaseName;
        public string TableName;
        public List<string> Columns;
        public string EditedAt = "";
        public string Uuid = "";
    }

    internal sealed class ImportData
    {
        public string Name;
        public List<string> Columns = new List<string>();
        public List<string[]> Rows = new List<string[]>();
        public bool UseHeader;
        public int SkippedEmptyLines;
    }

    internal static class TextImportParser
    {
        public const int DelimiterAuto = 0;
        public const int DelimiterTab = 1;
        public const int DelimiterComma = 2;
        public const int DelimiterSemicolon = 3;
        public const int DelimiterSpace = 4;
        public const int DelimiterNone = 5;

        public static string ReadFileText(string path)
        {
            byte[] bytes = File.ReadAllBytes(path);
            if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
                return Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3);
            if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE)
                return Encoding.Unicode.GetString(bytes, 2, bytes.Length - 2);
            if (bytes.Length >= 2 && bytes[0] == 0xFE && bytes[1] == 0xFF)
                return Encoding.BigEndianUnicode.GetString(bytes, 2, bytes.Length - 2);
            try
            {
                return new UTF8Encoding(false, true).GetString(bytes);
            }
            catch (DecoderFallbackException)
            {
                return Encoding.GetEncoding(932).GetString(bytes);
            }
        }

        public static List<string> SplitLines(string text)
        {
            string normalized = text.Replace("\r\n", "\n").Replace("\r", "\n");
            List<string> lines = new List<string>(normalized.Split('\n'));
            while (lines.Count > 0 && lines[lines.Count - 1].Trim().Length == 0)
                lines.RemoveAt(lines.Count - 1);
            while (lines.Count > 0 && lines[0].Trim().Length == 0)
                lines.RemoveAt(0);
            return lines;
        }

        public static int DetectDelimiter(List<string> lines)
        {
            int tabs = 0, commas = 0, semicolons = 0;
            int checkedLines = 0;
            foreach (string line in lines)
            {
                if (line.Trim().Length == 0) continue;
                foreach (char c in line)
                {
                    if (c == '\t') tabs++;
                    else if (c == ',') commas++;
                    else if (c == ';') semicolons++;
                }
                checkedLines++;
                if (checkedLines >= 20) break;
            }
            if (tabs == 0 && commas == 0 && semicolons == 0) return DelimiterNone;
            if (tabs >= commas && tabs >= semicolons) return DelimiterTab;
            if (commas >= semicolons) return DelimiterComma;
            return DelimiterSemicolon;
        }

        public static string[] ParseLine(string line, int delimiter)
        {
            if (delimiter == DelimiterTab)
            {
                string[] parts = line.Split('\t');
                for (int i = 0; i < parts.Length; i++) parts[i] = parts[i].Trim();
                return parts;
            }
            if (delimiter == DelimiterComma) return ParseCsvLine(line, ',');
            if (delimiter == DelimiterSemicolon) return ParseCsvLine(line, ';');
            if (delimiter == DelimiterSpace)
            {
                string trimmed = line.Trim();
                int i = 0;
                while (i < trimmed.Length && !char.IsWhiteSpace(trimmed[i])) i++;
                if (i >= trimmed.Length) return new string[] { trimmed };
                string first = trimmed.Substring(0, i);
                string rest = trimmed.Substring(i).Trim();
                return new string[] { first, rest };
            }
            return new string[] { line.Trim() };
        }

        private static string[] ParseCsvLine(string line, char separator)
        {
            List<string> fields = new List<string>();
            StringBuilder current = new StringBuilder();
            bool inQuotes = false;
            for (int i = 0; i < line.Length; i++)
            {
                char c = line[i];
                if (inQuotes)
                {
                    if (c == '"')
                    {
                        if (i + 1 < line.Length && line[i + 1] == '"')
                        {
                            current.Append('"');
                            i++;
                        }
                        else
                        {
                            inQuotes = false;
                        }
                    }
                    else
                    {
                        current.Append(c);
                    }
                }
                else if (c == '"' && current.ToString().Trim().Length == 0)
                {
                    inQuotes = true;
                    current.Length = 0;
                }
                else if (c == separator)
                {
                    fields.Add(current.ToString().Trim());
                    current.Length = 0;
                }
                else
                {
                    current.Append(c);
                }
            }
            fields.Add(current.ToString().Trim());
            return fields.ToArray();
        }

        public static List<string> NormalizeColumns(IList<string> raw, int width)
        {
            List<string> columns = new List<string>();
            HashSet<string> used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < width; i++)
            {
                string name = (raw != null && i < raw.Count) ? raw[i].Trim() : "";
                if (name.Length == 0) name = "項目" + (i + 1).ToString(CultureInfo.InvariantCulture);
                if (string.Equals(name, "_edited_at", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(name, "_deleted", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(name, "rowid", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(name, "oid", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(name, "_rowid_", StringComparison.OrdinalIgnoreCase))
                    name = name + "_項目";
                string candidate = name;
                int suffix = 2;
                while (used.Contains(candidate))
                {
                    candidate = name + " (" + suffix.ToString(CultureInfo.InvariantCulture) + ")";
                    suffix++;
                }
                used.Add(candidate);
                columns.Add(candidate);
            }
            return columns;
        }

        // Line 1 is the database name (or is dropped when useFirstLineAsName is
        // false and a manual name is given). Line 2 is the header when
        // useHeader is true, otherwise it is the first data row.
        public static ImportData Parse(string text, bool useFirstLineAsName,
            string manualName, bool useHeader, int delimiterChoice)
        {
            List<string> lines = SplitLines(text);
            if (lines.Count == 0)
                throw new InvalidOperationException("取り込む内容がありません。");

            ImportData data = new ImportData();
            data.UseHeader = useHeader;
            data.Name = useFirstLineAsName ? lines[0].Trim() : (manualName ?? "").Trim();
            if (data.Name.Length == 0)
                throw new InvalidOperationException("データベース名を入力してください。");

            List<string> rest = lines.GetRange(1, lines.Count - 1);
            int delimiter = delimiterChoice == DelimiterAuto
                ? DetectDelimiter(rest) : delimiterChoice;

            List<string> rawColumns = new List<string>();
            List<string> dataLines = rest;
            if (useHeader && rest.Count > 0)
            {
                rawColumns = new List<string>(ParseLine(rest[0], delimiter));
                dataLines = rest.GetRange(1, rest.Count - 1);
            }

            List<string[]> rows = new List<string[]>();
            int width = rawColumns.Count;
            foreach (string line in dataLines)
            {
                if (line.Trim().Length == 0)
                {
                    data.SkippedEmptyLines++;
                    continue;
                }
                string[] fields = ParseLine(line, delimiter);
                if (fields.Length > width) width = fields.Length;
                rows.Add(fields);
            }
            if (width == 0) width = 1;

            data.Columns = NormalizeColumns(rawColumns, width);
            foreach (string[] fields in rows)
            {
                string[] padded = new string[width];
                for (int i = 0; i < width; i++)
                    padded[i] = i < fields.Length ? fields[i] : "";
                data.Rows.Add(padded);
            }
            return data;
        }
    }

    internal sealed class MainForm : Form
    {
        private SqliteDb db;
        private string dbPath;
        private readonly string[] startupFiles;
        private bool startupImportDone;

        private TreeView databaseTree;
        private Button newFolderButton;
        private Button moveUpButton;
        private Button moveDownButton;
        private FolderInfo selectedFolder;
        private bool refreshingTree;
        private DataGridView grid;
        private TextBox searchBox;
        private ComboBox targetCombo;
        private Label countLabel;
        private Label statusLabel;
        private Button addRowButton;
        private Button editRowButton;
        private Button deleteRowButton;
        private Button renameButton;
        private Button deleteDatabaseButton;
        private Button exportButton;
        private Button addColumnButton;
        private Button optimizeButton;
        private CheckBox crossSearchCheck;
        private CheckBox regexCheck;
        private CheckBox showEditedCheck;
        private Button crossTargetButton;
        private HashSet<string> crossTargets; // null = all databases
        private CheckBox selectModeCheck;
        private TreeNode lastCheckedNode;
        private List<string> displayedColumns = new List<string>();
        private string linkParentUuid; // filter: _parent_uuid equals this
        private string linkParentLabel;
        private Button clearLinkButton;
        private SplitContainer splitContainer;
        private bool populatingGrid;
        private string cellFilterColumn;
        private string cellFilterValue;
        private bool suppressCrossCheck;
        private bool crossTargetsChosen;
        private string preserveSelectionUuid;
        private int anchorRow = -1;
        private int anchorCol = -1;
        private int activeRow = -1;
        private int activeCol = -1;
        private System.Windows.Forms.Timer searchTimer;

        private DatabaseInfo current;
        private List<string> currentColumns = new List<string>();
        private List<RowData> displayedRows = new List<RowData>();
        private int sortColumn = -1;
        private bool sortAscending = true;

        public MainForm(string[] args)
        {
            startupFiles = args ?? new string[0];
            dbPath = ReadLastDbPath();
            db = new SqliteDb(dbPath);
            Logger.Write("Started. Database: " + dbPath);
            BuildUi();
            RefreshDatabases(null);
        }

        private Button MakeButton(string text, EventHandler handler)
        {
            Button button = new Button();
            button.Text = text;
            button.AutoSize = true;
            button.Margin = new Padding(3);
            button.Click += handler;
            return button;
        }

        private void BuildUi()
        {
            Text = "pico Database " + Program.Version;
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); }
            catch { Icon = SystemIcons.Application; }
            Width = 1120;
            Height = 720;
            MinimumSize = new Size(820, 520);
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Yu Gothic UI", 9.5f);
            AllowDrop = true;
            DragEnter += OnDragEnter;
            DragDrop += OnDragDrop;
            KeyPreview = true;
            KeyDown += OnFormKeyDown;
            Shown += OnShown;
            FormClosed += delegate { db.Dispose(); };

            FlowLayoutPanel toolbar = new FlowLayoutPanel();
            toolbar.Dock = DockStyle.Top;
            toolbar.AutoSize = true;
            toolbar.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            toolbar.Padding = new Padding(4);
            toolbar.WrapContents = true;
            toolbar.Controls.Add(MakeButton("ファイルを取り込む", delegate { ImportFromFiles(); }));
            toolbar.Controls.Add(MakeButton("貼り付けて取り込む", delegate { ImportFromPaste(); }));
            toolbar.Controls.Add(MakeButton("フォルダごと取り込む", delegate { ImportFolder(); }));
            toolbar.Controls.Add(MakeButton("新規データベース", delegate { CreateDatabase(); }));
            toolbar.Controls.Add(MakeButton("関連付け",
                delegate { EditLinks(); }));
            toolbar.Controls.Add(MakeButton("DBファイルを開く",
                delegate { OpenDbFile(); }));
            toolbar.Controls.Add(MakeButton("新規DBファイル",
                delegate { CreateDbFile(); }));
            addRowButton = MakeButton("行を追加", delegate { AddRow(); });
            editRowButton = MakeButton("行を編集", delegate { EditRow(); });
            deleteRowButton = MakeButton("行を削除", delegate { DeleteRow(); });
            renameButton = MakeButton("名前を変更", delegate { RenameSelected(); });
            deleteDatabaseButton = MakeButton("削除", delegate { DeleteSelected(); });
            exportButton = MakeButton("CSV書き出し", delegate { ExportCsv(); });
            toolbar.Controls.Add(addRowButton);
            toolbar.Controls.Add(editRowButton);
            toolbar.Controls.Add(deleteRowButton);
            toolbar.Controls.Add(renameButton);
            toolbar.Controls.Add(deleteDatabaseButton);
            toolbar.Controls.Add(exportButton);
            addColumnButton = MakeButton("項目を追加", delegate { AddColumn(); });
            toolbar.Controls.Add(addColumnButton);
            optimizeButton = MakeButton("最適化", delegate { OptimizeDatabase(); });
            toolbar.Controls.Add(optimizeButton);
            toolbar.Controls.Add(MakeButton("使い方", delegate { ShowHelp(); }));
            Controls.Add(toolbar);

            statusLabel = new Label();
            statusLabel.Dock = DockStyle.Bottom;
            statusLabel.Height = 24;
            statusLabel.Padding = new Padding(6, 4, 6, 0);
            statusLabel.Text = dbPath;
            Controls.Add(statusLabel);

            SplitContainer split = new SplitContainer();
            splitContainer = split;
            split.Size = new Size(1100, 640);
            split.Dock = DockStyle.Fill;
            split.Orientation = Orientation.Vertical;
            split.SplitterDistance = 270;
            int savedSplitter;
            if (int.TryParse(GetSetting("splitter"), out savedSplitter) &&
                savedSplitter >= 180 && savedSplitter <= 900)
                split.SplitterDistance = savedSplitter;
            split.SplitterMoved += delegate
            {
                SetSetting("splitter",
                    splitContainer.SplitterDistance.ToString(
                        CultureInfo.InvariantCulture));
            };
            split.MouseDoubleClick += delegate { FitTreeWidth(); };
            split.Panel1MinSize = 180;
            split.Panel2MinSize = 420;
            Controls.Add(split);
            split.BringToFront();

            Label listLabel = new Label();
            listLabel.Text = "データベース";
            listLabel.Dock = DockStyle.Top;
            listLabel.Height = 24;
            listLabel.Padding = new Padding(6, 4, 0, 0);
            split.Panel1.Controls.Add(listLabel);

            FlowLayoutPanel folderPanel = new FlowLayoutPanel();
            folderPanel.Dock = DockStyle.Bottom;
            folderPanel.AutoSize = true;
            folderPanel.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            folderPanel.Padding = new Padding(4);
            folderPanel.WrapContents = true;
            newFolderButton = MakeButton("新規フォルダ", delegate { CreateFolder(); });
            moveUpButton = MakeButton("上へ", delegate { MoveSelected(-1); });
            moveDownButton = MakeButton("下へ", delegate { MoveSelected(1); });
            folderPanel.Controls.Add(newFolderButton);
            folderPanel.Controls.Add(moveUpButton);
            folderPanel.Controls.Add(moveDownButton);
            folderPanel.Controls.Add(MakeButton("フォルダへ移動",
                delegate { MoveSelectedToFolder(); }));
            folderPanel.Controls.Add(MakeButton("まとめて並べ替え",
                delegate { SortFolderContents(); }));
            selectModeCheck = new CheckBox();
            selectModeCheck.Text = "複数選択";
            selectModeCheck.AutoSize = true;
            selectModeCheck.Margin = new Padding(8, 7, 3, 3);
            selectModeCheck.CheckedChanged += delegate
            {
                databaseTree.CheckBoxes = selectModeCheck.Checked;
                if (!selectModeCheck.Checked) ClearChecked(databaseTree.Nodes);
            };
            folderPanel.Controls.Add(selectModeCheck);
            split.Panel1.Controls.Add(folderPanel);

            databaseTree = new TreeView();
            databaseTree.Dock = DockStyle.Fill;
            databaseTree.HideSelection = false;
            databaseTree.AllowDrop = true;
            databaseTree.AfterSelect += OnTreeAfterSelect;
            databaseTree.ItemDrag += OnTreeItemDrag;
            databaseTree.DragEnter += OnTreeDragEnter;
            databaseTree.DragOver += OnTreeDragOver;
            databaseTree.DragDrop += OnTreeDragDrop;
            databaseTree.NodeMouseClick += delegate(object sender, TreeNodeMouseClickEventArgs e)
            {
                if (e.Button == MouseButtons.Right)
                    databaseTree.SelectedNode = e.Node;
                if (e.Button == MouseButtons.Left && databaseTree.CheckBoxes &&
                    (Control.ModifierKeys & Keys.Shift) == Keys.Shift &&
                    lastCheckedNode != null)
                {
                    List<TreeNode> visible = new List<TreeNode>();
                    CollectVisible(databaseTree.Nodes, visible);
                    int from = visible.IndexOf(lastCheckedNode);
                    int to = visible.IndexOf(e.Node);
                    if (from >= 0 && to >= 0)
                    {
                        bool check = !e.Node.Checked;
                        for (int i = Math.Min(from, to);
                             i <= Math.Max(from, to); i++)
                            visible[i].Checked = check;
                    }
                }
                if (e.Button == MouseButtons.Left)
                    lastCheckedNode = e.Node;
            };
            ContextMenuStrip treeMenu = new ContextMenuStrip();
            treeMenu.Items.Add("新規フォルダ", null, delegate { CreateFolder(); });
            treeMenu.Items.Add("フォルダへ移動", null, delegate { MoveSelectedToFolder(); });
            treeMenu.Items.Add("上へ", null, delegate { MoveSelected(-1); });
            treeMenu.Items.Add("下へ", null, delegate { MoveSelected(1); });
            treeMenu.Items.Add(new ToolStripSeparator());
            treeMenu.Items.Add("名前を変更", null, delegate { RenameSelected(); });
            treeMenu.Items.Add("削除", null, delegate { DeleteSelected(); });
            databaseTree.ContextMenuStrip = treeMenu;
            split.Panel1.Controls.Add(databaseTree);
            databaseTree.BringToFront();

            TableLayoutPanel right = new TableLayoutPanel();
            right.Dock = DockStyle.Fill;
            right.ColumnCount = 1;
            right.RowCount = 2;
            right.RowStyles.Add(new RowStyle(SizeType.Absolute, 78));
            right.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            split.Panel2.Controls.Add(right);

            FlowLayoutPanel searchPanel = new FlowLayoutPanel();
            searchPanel.Dock = DockStyle.Fill;
            searchPanel.Padding = new Padding(4);
            searchPanel.WrapContents = true;
            Label searchLabel = new Label();
            searchLabel.Text = "検索";
            searchLabel.AutoSize = true;
            searchLabel.Margin = new Padding(3, 7, 3, 3);
            searchPanel.Controls.Add(searchLabel);
            searchBox = new TextBox();
            searchBox.Width = 300;
            searchBox.Margin = new Padding(3, 4, 3, 3);
            searchBox.TextChanged += delegate
            {
                searchTimer.Stop();
                searchTimer.Start();
            };
            searchPanel.Controls.Add(searchBox);
            targetCombo = new ComboBox();
            targetCombo.Width = 160;
            targetCombo.DropDownStyle = ComboBoxStyle.DropDownList;
            targetCombo.Margin = new Padding(3, 4, 3, 3);
            targetCombo.Items.Add("全項目");
            targetCombo.SelectedIndex = 0;
            targetCombo.SelectedIndexChanged += delegate { SearchAndDisplay(); };
            searchPanel.Controls.Add(targetCombo);
            searchPanel.Controls.Add(MakeButton("クリア", delegate
            {
                searchBox.Text = "";
                SearchAndDisplay();
            }));
            crossSearchCheck = new CheckBox();
            crossSearchCheck.Text = "横断検索";
            crossSearchCheck.AutoSize = true;
            crossSearchCheck.Margin = new Padding(8, 7, 3, 3);
            crossSearchCheck.CheckedChanged += delegate
            {
                if (suppressCrossCheck) return;
                if (crossSearchCheck.Checked && !crossTargetsChosen &&
                    !ChooseCrossTargets())
                {
                    suppressCrossCheck = true;
                    crossSearchCheck.Checked = false;
                    suppressCrossCheck = false;
                    return;
                }
                SearchAndDisplay();
            };
            searchPanel.Controls.Add(crossSearchCheck);
            crossTargetButton = MakeButton("対象DBを選ぶ",
                delegate { ChooseCrossTargets(); });
            searchPanel.Controls.Add(crossTargetButton);
            regexCheck = new CheckBox();
            regexCheck.Text = "正規表現";
            regexCheck.AutoSize = true;
            regexCheck.Margin = new Padding(8, 7, 3, 3);
            regexCheck.CheckedChanged += delegate { SearchAndDisplay(); };
            searchPanel.Controls.Add(regexCheck);
            showEditedCheck = new CheckBox();
            showEditedCheck.Text = "編集日時を表示";
            showEditedCheck.AutoSize = true;
            showEditedCheck.Margin = new Padding(8, 7, 3, 3);
            showEditedCheck.CheckedChanged += delegate { SearchAndDisplay(); };
            searchPanel.Controls.Add(showEditedCheck);
            clearLinkButton = MakeButton("絞り込み解除", delegate
            {
                linkParentUuid = null;
                linkParentLabel = null;
                cellFilterColumn = null;
                cellFilterValue = null;
                SearchAndDisplay();
            });
            clearLinkButton.Enabled = false;
            searchPanel.Controls.Add(clearLinkButton);
            countLabel = new Label();
            countLabel.AutoSize = true;
            countLabel.Margin = new Padding(10, 7, 3, 3);
            searchPanel.Controls.Add(countLabel);
            right.Controls.Add(searchPanel, 0, 0);

            grid = new DataGridView();
            grid.Dock = DockStyle.Fill;
            grid.ReadOnly = true;
            grid.AllowUserToAddRows = false;
            grid.AllowUserToDeleteRows = false;
            grid.AllowUserToResizeRows = false;
            grid.SelectionMode = DataGridViewSelectionMode.CellSelect;
            grid.MultiSelect = true;
            grid.RowHeadersVisible = false;
            grid.AutoGenerateColumns = false;
            grid.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            grid.CellDoubleClick +=
                delegate(object sender, DataGridViewCellEventArgs e)
                {
                    if (e.RowIndex < 0) return;
                    if (!OpenLinkedDatabase()) EditRow();
                };
            grid.ColumnHeaderMouseClick += OnColumnHeaderClick;
            grid.ColumnDividerDoubleClick +=
                delegate(object sender, DataGridViewColumnDividerDoubleClickEventArgs e)
                {
                    if (e.ColumnIndex >= 0 &&
                        e.ColumnIndex < displayedColumns.Count)
                        grid.Columns[e.ColumnIndex].Width =
                            FitColumnWidth(displayedColumns[e.ColumnIndex]);
                    e.Handled = true;
                };
            grid.ColumnWidthChanged +=
                delegate(object sender, DataGridViewColumnEventArgs e)
                {
                    if (populatingGrid) return;
                    int index = e.Column.Index;
                    if (index >= 0 && index < displayedColumns.Count)
                        SetSetting(ColumnWidthKey(displayedColumns[index]),
                            e.Column.Width.ToString(
                                CultureInfo.InvariantCulture));
                };
            grid.CellMouseDown += OnGridCellMouseDown;
            grid.KeyDown += OnGridKeyDown;
            grid.AllowDrop = true;
            grid.DragEnter += OnDragEnter;
            grid.DragDrop += OnDragDrop;
            right.Controls.Add(grid, 0, 1);

            searchTimer = new System.Windows.Forms.Timer();
            searchTimer.Interval = 300;
            searchTimer.Tick += delegate
            {
                searchTimer.Stop();
                SearchAndDisplay();
            };

            UpdateButtons();
        }

        private void OnShown(object sender, EventArgs e)
        {
            if (startupImportDone) return;
            startupImportDone = true;
            foreach (string path in startupFiles)
            {
                if (File.Exists(path)) ImportFromFile(path);
            }
        }

        private void OnFormKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Control && e.KeyCode == Keys.F)
            {
                searchBox.Focus();
                searchBox.SelectAll();
                e.SuppressKeyPress = true;
            }
            else if (e.Control && e.KeyCode == Keys.O)
            {
                ImportFromFiles();
                e.SuppressKeyPress = true;
            }
        }

        private void OnGridKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Control && e.KeyCode == Keys.C)
            {
                CopySelectionToClipboard();
                e.SuppressKeyPress = true;
                e.Handled = true;
                return;
            }
            if (e.KeyCode == Keys.Delete)
            {
                DeleteRow();
                e.SuppressKeyPress = true;
                return;
            }
            if (e.KeyCode == Keys.Enter)
            {
                EditRow();
                e.SuppressKeyPress = true;
                return;
            }
            if (e.KeyCode == Keys.Space)
            {
                if (activeRow < 0 && grid.CurrentCell != null)
                {
                    activeRow = grid.CurrentCell.RowIndex;
                    activeCol = grid.CurrentCell.ColumnIndex;
                }
                ToggleWholeRow(activeRow);
                anchorRow = activeRow;
                anchorCol = activeCol;
                e.SuppressKeyPress = true;
                e.Handled = true;
                return;
            }
            int dRow = 0, dCol = 0;
            if (e.KeyCode == Keys.Up) dRow = -1;
            else if (e.KeyCode == Keys.Down) dRow = 1;
            else if (e.KeyCode == Keys.Left) dCol = -1;
            else if (e.KeyCode == Keys.Right) dCol = 1;
            else return;
            if (grid.Rows.Count == 0 || grid.Columns.Count == 0) return;
            if (activeRow < 0)
            {
                activeRow = grid.CurrentCell != null
                    ? grid.CurrentCell.RowIndex : 0;
                activeCol = grid.CurrentCell != null
                    ? grid.CurrentCell.ColumnIndex : 0;
                anchorRow = activeRow;
                anchorCol = activeCol;
            }
            int targetRow = activeRow + dRow;
            int targetCol = activeCol + dCol;
            MoveActiveCell(targetRow, targetCol);
            if (e.Alt)
            {
                if (anchorRow < 0) { anchorRow = activeRow; anchorCol = activeCol; }
                SelectCellRange(anchorRow, anchorCol, activeRow, activeCol,
                    false);
            }
            else if (e.Shift)
            {
                if (anchorRow < 0) anchorRow = activeRow;
                SelectWholeRows(anchorRow, activeRow, false);
            }
            else if (e.Control)
            {
                // Move only; selection stays. Space toggles the row.
            }
            else
            {
                anchorRow = activeRow;
                anchorCol = activeCol;
                SelectWholeRows(activeRow, activeRow, false);
            }
            e.SuppressKeyPress = true;
            e.Handled = true;
        }

        private void OnDragEnter(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
                e.Effect = DragDropEffects.Copy;
        }

        private void OnDragDrop(object sender, DragEventArgs e)
        {
            string[] files = e.Data.GetData(DataFormats.FileDrop) as string[];
            if (files == null) return;
            foreach (string path in files)
            {
                if (File.Exists(path)) ImportFromFile(path);
            }
        }

        private void UpdateButtons()
        {
            bool hasDatabase = current != null;
            bool hasRow = hasDatabase && grid.SelectedCells.Count > 0;
            addRowButton.Enabled = hasDatabase;
            editRowButton.Enabled = hasRow;
            deleteRowButton.Enabled = hasRow;
            bool hasSelection = databaseTree != null &&
                databaseTree.SelectedNode != null;
            renameButton.Enabled = hasSelection;
            deleteDatabaseButton.Enabled = hasSelection;
            if (moveUpButton != null) moveUpButton.Enabled = hasSelection;
            if (moveDownButton != null) moveDownButton.Enabled = hasSelection;
            if (newFolderButton != null)
                newFolderButton.Enabled = FolderDepth(TargetFolderPath()) < 5;
            exportButton.Enabled = hasDatabase;
            searchBox.Enabled = hasDatabase || (crossSearchCheck != null &&
                crossSearchCheck.Checked);
            targetCombo.Enabled = hasDatabase;
            if (addColumnButton != null) addColumnButton.Enabled = hasDatabase;
            if (clearLinkButton != null)
                clearLinkButton.Enabled = linkParentUuid != null ||
                    cellFilterColumn != null;
            if (crossTargetButton != null)
                crossTargetButton.Enabled = crossSearchCheck != null &&
                    crossSearchCheck.Checked;
        }

        private List<DatabaseInfo> LoadDatabaseInfos()
        {
            List<DatabaseInfo> infos = new List<DatabaseInfo>();
            List<string[]> rows = db.Query(
                "SELECT \"name\", \"table_name\", \"updated_at\", \"folder_path\", " +
                "\"sort_order\", \"uuid\", \"edited_at\" " +
                "FROM \"_title_databases\" " +
                "WHERE COALESCE(\"deleted\", 0) = 0 " +
                "ORDER BY \"folder_path\", \"sort_order\", \"name\"",
                null);
            foreach (string[] row in rows)
            {
                DatabaseInfo info = new DatabaseInfo();
                info.Name = row[0];
                info.TableName = row[1];
                info.UpdatedAt = row[2];
                info.FolderPath = row.Length > 3 && row[3] != null ? row[3] : "";
                if (row.Length > 4) long.TryParse(row[4], out info.SortOrder);
                if (row.Length > 5) info.Uuid = row[5];
                if (row.Length > 6) info.EditedAt = row[6];
                try
                {
                    EnsureRecordColumns(info.TableName);
                    string count = db.QuerySingle(
                        "SELECT COUNT(*) FROM " + SqliteDb.QuoteIdent(info.TableName) +
                        " WHERE COALESCE(\"_deleted\", 0) = 0", null);
                    long.TryParse(count, out info.Count);
                }
                catch
                {
                    info.Count = 0;
                }
                infos.Add(info);
            }
            return infos;
        }

        private List<FolderInfo> LoadFolders()
        {
            List<FolderInfo> folders = new List<FolderInfo>();
            List<string[]> rows = db.Query(
                "SELECT \"path\", \"sort_order\", \"uuid\", \"edited_at\" " +
                "FROM \"_title_folders\" " +
                "WHERE COALESCE(\"deleted\", 0) = 0 " +
                "ORDER BY \"sort_order\", \"path\"", null);
            foreach (string[] row in rows)
            {
                FolderInfo folder = new FolderInfo();
                folder.Path = row[0];
                if (row.Length > 1) long.TryParse(row[1], out folder.SortOrder);
                if (row.Length > 2) folder.Uuid = row[2];
                if (row.Length > 3) folder.EditedAt = row[3];
                folders.Add(folder);
            }
            return folders;
        }

        private static string ParentPath(string path)
        {
            if (string.IsNullOrEmpty(path)) return "";
            int index = path.LastIndexOf('/');
            return index < 0 ? "" : path.Substring(0, index);
        }

        private static string FolderName(string path)
        {
            if (string.IsNullOrEmpty(path)) return "";
            int index = path.LastIndexOf('/');
            return index < 0 ? path : path.Substring(index + 1);
        }

        private static int FolderDepth(string path)
        {
            if (string.IsNullOrEmpty(path)) return 0;
            return path.Split('/').Length;
        }

        private static string JoinPath(string parent, string name)
        {
            return string.IsNullOrEmpty(parent) ? name : parent + "/" + name;
        }

        private string TargetFolderPath()
        {
            if (selectedFolder != null) return selectedFolder.Path;
            if (current != null) return current.FolderPath ?? "";
            return "";
        }

        private void RefreshDatabases(string selectName)
        {
            RefreshDatabases(selectName, null);
        }

        private void RefreshDatabases(string selectName, string selectFolderPath)
        {
            HashSet<string> expanded = new HashSet<string>();
            CollectExpanded(databaseTree.Nodes, expanded);
            List<FolderInfo> folders = LoadFolders();
            List<DatabaseInfo> infos = LoadDatabaseInfos();

            refreshingTree = true;
            try
            {
                databaseTree.BeginUpdate();
                databaseTree.Nodes.Clear();
                Dictionary<string, TreeNode> folderNodes =
                    new Dictionary<string, TreeNode>();
                // Parents first, then display order within each parent.
                folders.Sort(delegate(FolderInfo a, FolderInfo b)
                {
                    int depth = FolderDepth(a.Path).CompareTo(FolderDepth(b.Path));
                    if (depth != 0) return depth;
                    int order = a.SortOrder.CompareTo(b.SortOrder);
                    if (order != 0) return order;
                    return string.Compare(a.Path, b.Path,
                        StringComparison.CurrentCulture);
                });
                foreach (FolderInfo folder in folders)
                {
                    TreeNode node = new TreeNode(FolderName(folder.Path));
                    node.Tag = folder;
                    node.NodeFont = new Font(Font, FontStyle.Bold);
                    string parent = ParentPath(folder.Path);
                    TreeNode parentNode;
                    if (parent.Length > 0 &&
                        folderNodes.TryGetValue(parent, out parentNode))
                        parentNode.Nodes.Add(node);
                    else
                        databaseTree.Nodes.Add(node);
                    folderNodes[folder.Path] = node;
                    if (expanded.Contains(folder.Path)) node.Expand();
                }
                TreeNode toSelect = null;
                foreach (DatabaseInfo info in infos)
                {
                    TreeNode node = new TreeNode(info.Name + " (" +
                        info.Count.ToString("N0", CultureInfo.CurrentCulture) +
                        ")" + LinkMarker(info, infos));
                    node.Tag = info;
                    TreeNode parentNode;
                    if (!string.IsNullOrEmpty(info.FolderPath) &&
                        folderNodes.TryGetValue(info.FolderPath, out parentNode))
                        parentNode.Nodes.Add(node);
                    else
                        databaseTree.Nodes.Add(node);
                    if (selectName != null && string.Equals(info.Name, selectName,
                            StringComparison.OrdinalIgnoreCase))
                        toSelect = node;
                }
                if (toSelect == null && selectFolderPath != null)
                {
                    TreeNode folderNode;
                    if (folderNodes.TryGetValue(selectFolderPath, out folderNode))
                        toSelect = folderNode;
                }
                if (toSelect == null && current != null)
                {
                    foreach (DatabaseInfo info in infos)
                    {
                        if (string.Equals(info.Name, current.Name,
                                StringComparison.OrdinalIgnoreCase))
                        {
                            toSelect = FindNode(databaseTree.Nodes, info);
                            break;
                        }
                    }
                }
                if (toSelect == null && databaseTree.Nodes.Count > 0)
                    toSelect = databaseTree.Nodes[0];
                databaseTree.EndUpdate();

                if (toSelect != null)
                {
                    TreeNode ancestor = toSelect.Parent;
                    while (ancestor != null)
                    {
                        ancestor.Expand();
                        ancestor = ancestor.Parent;
                    }
                    databaseTree.SelectedNode = toSelect;
                    toSelect.EnsureVisible();
                }
            }
            finally
            {
                refreshingTree = false;
            }
            ApplySelection(databaseTree.SelectedNode);
        }

        private static void CollectExpanded(TreeNodeCollection nodes,
            HashSet<string> expanded)
        {
            foreach (TreeNode node in nodes)
            {
                FolderInfo folder = node.Tag as FolderInfo;
                if (folder != null && node.IsExpanded) expanded.Add(folder.Path);
                CollectExpanded(node.Nodes, expanded);
            }
        }

        private static TreeNode FindNode(TreeNodeCollection nodes, object tag)
        {
            foreach (TreeNode node in nodes)
            {
                if (node.Tag == tag) return node;
                TreeNode found = FindNode(node.Nodes, tag);
                if (found != null) return found;
            }
            return null;
        }

        private void OnTreeAfterSelect(object sender, TreeViewEventArgs e)
        {
            if (!refreshingTree) ApplySelection(e.Node);
        }

        private void ApplySelection(TreeNode node)
        {
            FolderInfo folder = node != null ? node.Tag as FolderInfo : null;
            DatabaseInfo info = node != null ? node.Tag as DatabaseInfo : null;
            selectedFolder = folder;
            if (info != null && !refreshingTree && current != null &&
                !string.Equals(current.Name, info.Name,
                    StringComparison.OrdinalIgnoreCase))
            {
                linkParentUuid = null;
                linkParentLabel = null;
            }
            if (info != null)
            {
                if (current == null || !string.Equals(current.Name, info.Name,
                        StringComparison.OrdinalIgnoreCase))
                    sortColumn = -1;
                current = info;
                LoadCurrent();
            }
            else
            {
                UpdateButtons();
                if (folder != null)
                    statusLabel.Text = "フォルダ: " + folder.Path + "    " + dbPath;
                else if (current == null)
                {
                    statusLabel.Text = dbPath;
                    LoadCurrent();
                }
            }
        }

        private void RenameSelected()
        {
            if (selectedFolder != null) RenameFolder();
            else RenameDatabase();
        }

        private void DeleteSelected()
        {
            if (selectedFolder != null) DeleteFolder();
            else DeleteDatabase();
        }

        private static bool ValidFolderName(string name)
        {
            return !string.IsNullOrEmpty(name) &&
                name.IndexOf('/') < 0 && name.IndexOf('\\') < 0;
        }

        private long NextFolderSortOrder(string parent)
        {
            long max = -1;
            foreach (FolderInfo folder in LoadFolders())
            {
                if (ParentPath(folder.Path) == parent &&
                    folder.SortOrder > max)
                    max = folder.SortOrder;
            }
            return max + 1;
        }

        private long NextDatabaseSortOrder(string folderPath)
        {
            string value = db.QuerySingle(
                "SELECT COALESCE(MAX(\"sort_order\"), -1) FROM \"_title_databases\" " +
                "WHERE \"folder_path\" = ?",
                new string[] { folderPath ?? "" });
            long max;
            long.TryParse(value, out max);
            return max + 1;
        }

        private void CreateFolder()
        {
            string parent = TargetFolderPath();
            if (FolderDepth(parent) >= 5)
            {
                MessageBox.Show("フォルダは5階層までです。",
                    "pico Database", MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return;
            }
            using (InputDialog dialog = new InputDialog("新規フォルダ",
                (parent.Length == 0 ? "一番上に" : "「" + parent + "」の中に") +
                "作るフォルダ名", ""))
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                string name = dialog.Value.Trim();
                if (!ValidFolderName(name))
                {
                    MessageBox.Show("フォルダ名に / と \\ は使えません。",
                        "pico Database", MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                    return;
                }
                string path = JoinPath(parent, name);
                if (db.QuerySingle("SELECT \"path\" FROM \"_title_folders\" " +
                        "WHERE \"path\" = ? AND COALESCE(\"deleted\", 0) = 0", new string[] { path }) != null)
                {
                    MessageBox.Show("同じ名前のフォルダがすでにあります。",
                        "pico Database", MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                    return;
                }
                db.Execute("INSERT INTO \"_title_folders\" " +
                    "(\"uuid\", \"path\", \"sort_order\", \"edited_at\", " +
                    "\"deleted\") VALUES (?, ?, ?, ?, 0)",
                    new string[] { Guid.NewGuid().ToString("D"), path,
                        NextFolderSortOrder(parent).ToString(
                            CultureInfo.InvariantCulture), NowText() });
                RefreshDatabases(null, path);
            }
        }

        private void RenameFolder()
        {
            if (selectedFolder == null) return;
            string oldPath = selectedFolder.Path;
            using (InputDialog dialog = new InputDialog("フォルダ名の変更",
                "新しいフォルダ名", FolderName(oldPath)))
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                string name = dialog.Value.Trim();
                if (!ValidFolderName(name))
                {
                    MessageBox.Show("フォルダ名に / と \\ は使えません。",
                        "pico Database", MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                    return;
                }
                string newPath = JoinPath(ParentPath(oldPath), name);
                if (newPath == oldPath) return;
                if (db.QuerySingle("SELECT \"path\" FROM \"_title_folders\" " +
                        "WHERE \"path\" = ? AND COALESCE(\"deleted\", 0) = 0", new string[] { newPath }) != null)
                {
                    MessageBox.Show("同じ名前のフォルダがすでにあります。",
                        "pico Database", MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                    return;
                }
                MoveFolderPath(oldPath, newPath);
                RefreshDatabases(null, newPath);
            }
        }

        private void MoveFolderPath(string oldPath, string newPath)
        {
            db.Execute("BEGIN IMMEDIATE", null);
            try
            {
                foreach (FolderInfo folder in LoadFolders())
                {
                    if (folder.Path == oldPath ||
                        folder.Path.StartsWith(oldPath + "/",
                            StringComparison.Ordinal))
                    {
                        db.Execute("UPDATE \"_title_folders\" SET \"path\" = ? " +
                            "WHERE \"path\" = ? AND COALESCE(\"deleted\", 0) = 0",
                            new string[] { newPath +
                                folder.Path.Substring(oldPath.Length),
                                folder.Path });
                    }
                }
                foreach (DatabaseInfo info in LoadDatabaseInfos())
                {
                    if (info.FolderPath == oldPath ||
                        (info.FolderPath != null &&
                         info.FolderPath.StartsWith(oldPath + "/",
                            StringComparison.Ordinal)))
                    {
                        db.Execute("UPDATE \"_title_databases\" " +
                            "SET \"folder_path\" = ? WHERE \"name\" = ? AND COALESCE(\"deleted\", 0) = 0",
                            new string[] { newPath +
                                info.FolderPath.Substring(oldPath.Length),
                                info.Name });
                    }
                }
                db.Execute("COMMIT", null);
            }
            catch
            {
                try { db.Execute("ROLLBACK", null); } catch { }
                throw;
            }
        }

        private void DeleteFolder()
        {
            if (selectedFolder == null) return;
            string path = selectedFolder.Path;
            string parent = ParentPath(path);
            DialogResult answer = MessageBox.Show(
                "フォルダ「" + path + "」を削除します。中のフォルダと" +
                "データベースは一つ上の階層へ移ります。よろしいですか。",
                "フォルダの削除", MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);
            if (answer != DialogResult.Yes) return;
            db.Execute("BEGIN IMMEDIATE", null);
            try
            {
                foreach (FolderInfo folder in LoadFolders())
                {
                    if (ParentPath(folder.Path) == path)
                    {
                        string moved = JoinPath(parent, FolderName(folder.Path));
                        db.Execute("UPDATE \"_title_folders\" SET \"path\" = ?, " +
                            "\"sort_order\" = ? WHERE \"path\" = ? AND COALESCE(\"deleted\", 0) = 0",
                            new string[] { moved,
                                NextFolderSortOrder(parent).ToString(
                                    CultureInfo.InvariantCulture),
                                folder.Path });
                        // Descendants of the moved child follow it.
                        foreach (FolderInfo sub in LoadFolders())
                        {
                            if (sub.Path.StartsWith(folder.Path + "/",
                                    StringComparison.Ordinal))
                            {
                                db.Execute("UPDATE \"_title_folders\" " +
                                    "SET \"path\" = ? WHERE \"path\" = ? AND COALESCE(\"deleted\", 0) = 0",
                                    new string[] { moved +
                                        sub.Path.Substring(folder.Path.Length),
                                        sub.Path });
                            }
                        }
                        foreach (DatabaseInfo info in LoadDatabaseInfos())
                        {
                            if (info.FolderPath != null &&
                                info.FolderPath.StartsWith(folder.Path + "/",
                                    StringComparison.Ordinal))
                            {
                                db.Execute("UPDATE \"_title_databases\" " +
                                    "SET \"folder_path\" = ? WHERE \"name\" = ? AND COALESCE(\"deleted\", 0) = 0",
                                    new string[] { moved +
                                        info.FolderPath.Substring(
                                            folder.Path.Length),
                                        info.Name });
                            }
                        }
                    }
                }
                foreach (DatabaseInfo info in LoadDatabaseInfos())
                {
                    if (info.FolderPath == path)
                    {
                        db.Execute("UPDATE \"_title_databases\" " +
                            "SET \"folder_path\" = ?, \"sort_order\" = ? " +
                            "WHERE \"name\" = ? AND COALESCE(\"deleted\", 0) = 0",
                            new string[] { parent,
                                NextDatabaseSortOrder(parent).ToString(
                                    CultureInfo.InvariantCulture),
                                info.Name });
                    }
                }
                db.Execute("UPDATE \"_title_folders\" SET \"deleted\" = 1, " +
                    "\"edited_at\" = ? WHERE \"path\" = ? " +
                    "AND COALESCE(\"deleted\", 0) = 0",
                    new string[] { NowText(), path });
                db.Execute("COMMIT", null);
            }
            catch
            {
                try { db.Execute("ROLLBACK", null); } catch { }
                throw;
            }
            selectedFolder = null;
            RefreshDatabases(current != null ? current.Name : null,
                parent.Length > 0 ? parent : null);
        }

        private static void ClearChecked(TreeNodeCollection nodes)
        {
            foreach (TreeNode node in nodes)
            {
                node.Checked = false;
                ClearChecked(node.Nodes);
            }
        }

        private static void CollectVisible(TreeNodeCollection nodes,
            List<TreeNode> visible)
        {
            foreach (TreeNode node in nodes)
            {
                visible.Add(node);
                if (node.IsExpanded) CollectVisible(node.Nodes, visible);
            }
        }

        private static void CollectChecked(TreeNodeCollection nodes,
            List<TreeNode> checkedNodes)
        {
            foreach (TreeNode node in nodes)
            {
                if (node.Checked) checkedNodes.Add(node);
                CollectChecked(node.Nodes, checkedNodes);
            }
        }

        // Checked nodes when multi-select is on, otherwise the selected node.
        // Descendants of a checked folder are dropped: they move with it.
        private List<TreeNode> TargetNodes()
        {
            List<TreeNode> nodes = new List<TreeNode>();
            if (databaseTree.CheckBoxes)
                CollectChecked(databaseTree.Nodes, nodes);
            if (nodes.Count == 0 && databaseTree.SelectedNode != null)
                nodes.Add(databaseTree.SelectedNode);
            List<TreeNode> result = new List<TreeNode>();
            foreach (TreeNode node in nodes)
            {
                bool covered = false;
                foreach (TreeNode other in nodes)
                {
                    if (other != node && other.Tag is FolderInfo &&
                        IsDescendant(node, other))
                        covered = true;
                }
                if (!covered) result.Add(node);
            }
            return result;
        }

        private static bool IsDescendant(TreeNode node, TreeNode ancestor)
        {
            TreeNode parent = node.Parent;
            while (parent != null)
            {
                if (parent == ancestor) return true;
                parent = parent.Parent;
            }
            return false;
        }

        private void SortFolderContents()
        {
            string folderPath = TargetFolderPath();
            List<SortItem> items = new List<SortItem>();
            foreach (FolderInfo folder in LoadFolders())
            {
                if (ParentPath(folder.Path) != folderPath) continue;
                SortItem item = new SortItem();
                item.Label = "[フォルダ] " + FolderName(folder.Path);
                item.Name = FolderName(folder.Path);
                item.FolderPath = folder.Path;
                item.SortOrder = folder.SortOrder;
                item.EarliestDate = "";
                items.Add(item);
            }
            foreach (DatabaseInfo info in LoadDatabaseInfos())
            {
                if ((info.FolderPath ?? "") != folderPath) continue;
                SortItem item = new SortItem();
                item.Label = info.Name;
                item.Name = info.Name;
                item.DatabaseName = info.Name;
                item.SortOrder = info.SortOrder;
                item.EarliestDate = EarliestDate(info);
                items.Add(item);
            }
            if (items.Count < 2)
            {
                MessageBox.Show("並べ替えるものが二つ以上ありません。",
                    "まとめて並べ替え", MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return;
            }
            using (SortOrderDialog dialog = new SortOrderDialog(
                folderPath.Length == 0 ? "一番上" : folderPath, items))
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                long folderOrder = 0, databaseOrder = 0;
                foreach (SortItem item in dialog.Items)
                {
                    if (item.FolderPath != null)
                    {
                        db.Execute("UPDATE \"_title_folders\" " +
                            "SET \"sort_order\" = ? WHERE \"path\" = ? AND COALESCE(\"deleted\", 0) = 0",
                            new string[] { folderOrder.ToString(
                                CultureInfo.InvariantCulture), item.FolderPath });
                        folderOrder++;
                    }
                    else
                    {
                        db.Execute("UPDATE \"_title_databases\" " +
                            "SET \"sort_order\" = ? WHERE \"name\" = ? AND COALESCE(\"deleted\", 0) = 0",
                            new string[] { databaseOrder.ToString(
                                CultureInfo.InvariantCulture), item.DatabaseName });
                        databaseOrder++;
                    }
                }
                RefreshDatabases(current != null ? current.Name : null,
                    folderPath.Length > 0 ? folderPath : null);
            }
        }

        private string EarliestDate(DatabaseInfo info)
        {
            List<string> columns = GetColumns(info.TableName);
            string dateColumn = null;
            foreach (string candidate in new string[] { "放送日", "公開日" })
            {
                if (columns.Contains(candidate)) dateColumn = candidate;
            }
            if (dateColumn == null) return "";
            string earliest = "";
            foreach (string[] row in db.Query("SELECT " +
                SqliteDb.QuoteIdent(dateColumn) + " FROM " +
                SqliteDb.QuoteIdent(info.TableName) +
                " WHERE COALESCE(\"_deleted\", 0) = 0", null))
            {
                if (row.Length == 0 || row[0].Length == 0) continue;
                if (earliest.Length == 0 ||
                    CompareValues(row[0], earliest) < 0)
                    earliest = row[0];
            }
            return earliest;
        }

        private void MoveSelected(int delta)
        {
            List<TreeNode> targets = TargetNodes();
            if (targets.Count == 0) return;
            // Group by parent folder and kind; each group moves as a block
            // within its sibling list.
            Dictionary<string, List<string>> folderGroups =
                new Dictionary<string, List<string>>();
            Dictionary<string, List<string>> databaseGroups =
                new Dictionary<string, List<string>>();
            foreach (TreeNode node in targets)
            {
                FolderInfo folder = node.Tag as FolderInfo;
                DatabaseInfo info = node.Tag as DatabaseInfo;
                if (folder != null)
                {
                    string parent = ParentPath(folder.Path);
                    if (!folderGroups.ContainsKey(parent))
                        folderGroups[parent] = new List<string>();
                    folderGroups[parent].Add(folder.Path);
                }
                else if (info != null)
                {
                    string parent = info.FolderPath ?? "";
                    if (!databaseGroups.ContainsKey(parent))
                        databaseGroups[parent] = new List<string>();
                    databaseGroups[parent].Add(info.Name);
                }
            }
            foreach (KeyValuePair<string, List<string>> group in folderGroups)
            {
                List<FolderInfo> siblings = new List<FolderInfo>();
                foreach (FolderInfo f in LoadFolders())
                    if (ParentPath(f.Path) == group.Key) siblings.Add(f);
                siblings.Sort(delegate(FolderInfo a, FolderInfo b)
                {
                    int cmp = a.SortOrder.CompareTo(b.SortOrder);
                    return cmp != 0 ? cmp : string.Compare(a.Path, b.Path,
                        StringComparison.CurrentCulture);
                });
                List<string> order = new List<string>();
                foreach (FolderInfo f in siblings) order.Add(f.Path);
                order = MoveBlock(order, group.Value, delta);
                for (int i = 0; i < order.Count; i++)
                {
                    db.Execute("UPDATE \"_title_folders\" SET \"sort_order\" = ? " +
                        "WHERE \"path\" = ? AND COALESCE(\"deleted\", 0) = 0",
                        new string[] { i.ToString(CultureInfo.InvariantCulture),
                            order[i] });
                }
            }
            foreach (KeyValuePair<string, List<string>> group in databaseGroups)
            {
                List<DatabaseInfo> siblings = new List<DatabaseInfo>();
                foreach (DatabaseInfo d in LoadDatabaseInfos())
                    if ((d.FolderPath ?? "") == group.Key) siblings.Add(d);
                siblings.Sort(delegate(DatabaseInfo a, DatabaseInfo b)
                {
                    int cmp = a.SortOrder.CompareTo(b.SortOrder);
                    return cmp != 0 ? cmp : string.Compare(a.Name, b.Name,
                        StringComparison.CurrentCulture);
                });
                List<string> order = new List<string>();
                foreach (DatabaseInfo d in siblings) order.Add(d.Name);
                order = MoveBlock(order, group.Value, delta);
                for (int i = 0; i < order.Count; i++)
                {
                    db.Execute("UPDATE \"_title_databases\" " +
                        "SET \"sort_order\" = ? WHERE \"name\" = ? AND COALESCE(\"deleted\", 0) = 0",
                        new string[] { i.ToString(CultureInfo.InvariantCulture),
                            order[i] });
                }
            }
            TreeNode selected = databaseTree.SelectedNode;
            FolderInfo selectedFolderNode = selected != null
                ? selected.Tag as FolderInfo : null;
            RefreshDatabases(current != null ? current.Name : null,
                selectedFolderNode != null ? selectedFolderNode.Path : null);
            RestoreChecked(targets);
        }

        private void RestoreChecked(List<TreeNode> previousTargets)
        {
            if (!databaseTree.CheckBoxes) return;
            HashSet<string> keys = new HashSet<string>();
            foreach (TreeNode node in previousTargets)
            {
                FolderInfo folder = node.Tag as FolderInfo;
                DatabaseInfo info = node.Tag as DatabaseInfo;
                if (folder != null) keys.Add("F:" + folder.Path);
                else if (info != null) keys.Add("D:" + info.Name);
            }
            RestoreChecked(databaseTree.Nodes, keys);
        }

        private static void RestoreChecked(TreeNodeCollection nodes,
            HashSet<string> keys)
        {
            foreach (TreeNode node in nodes)
            {
                FolderInfo folder = node.Tag as FolderInfo;
                DatabaseInfo info = node.Tag as DatabaseInfo;
                string key = folder != null ? "F:" + folder.Path
                    : info != null ? "D:" + info.Name : "";
                node.Checked = keys.Contains(key);
                RestoreChecked(node.Nodes, keys);
            }
        }

        private static List<string> MoveBlock(List<string> order,
            List<string> moving, int delta)
        {
            HashSet<string> movingSet = new HashSet<string>(moving);
            List<string> result = new List<string>(order);
            if (delta < 0)
            {
                for (int i = 1; i < result.Count; i++)
                {
                    if (movingSet.Contains(result[i]) &&
                        !movingSet.Contains(result[i - 1]))
                    {
                        string swap = result[i - 1];
                        result[i - 1] = result[i];
                        result[i] = swap;
                    }
                }
            }
            else if (delta > 0)
            {
                for (int i = result.Count - 2; i >= 0; i--)
                {
                    if (movingSet.Contains(result[i]) &&
                        !movingSet.Contains(result[i + 1]))
                    {
                        string swap = result[i + 1];
                        result[i + 1] = result[i];
                        result[i] = swap;
                    }
                }
            }
            return result;
        }

        private void MoveSelectedToFolder()
        {
            List<TreeNode> targets = TargetNodes();
            if (targets.Count == 0) return;
            List<string> paths = new List<string>();
            foreach (FolderInfo f in LoadFolders())
            {
                bool excluded = false;
                foreach (TreeNode node in targets)
                {
                    FolderInfo folder = node.Tag as FolderInfo;
                    if (folder != null && (f.Path == folder.Path ||
                        f.Path.StartsWith(folder.Path + "/",
                            StringComparison.Ordinal)))
                        excluded = true;
                }
                if (!excluded) paths.Add(f.Path);
            }
            paths.Sort(StringComparer.CurrentCulture);
            using (FolderPickerDialog dialog =
                new FolderPickerDialog(paths, TargetFolderPath()))
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                foreach (TreeNode node in targets)
                    MoveNodeToFolder(node, dialog.SelectedPath, false);
                RefreshDatabases(current != null ? current.Name : null,
                    dialog.SelectedPath.Length > 0
                        ? dialog.SelectedPath : null);
            }
        }

        private void MoveNodeToFolder(TreeNode node, string targetFolder)
        {
            MoveNodeToFolder(node, targetFolder, true);
        }

        private void MoveNodeToFolder(TreeNode node, string targetFolder,
            bool refresh)
        {
            FolderInfo folder = node.Tag as FolderInfo;
            DatabaseInfo info = node.Tag as DatabaseInfo;
            if (info != null)
            {
                if ((info.FolderPath ?? "") == targetFolder) return;
                db.Execute("UPDATE \"_title_databases\" SET \"folder_path\" = ?, " +
                    "\"sort_order\" = ? WHERE \"name\" = ? AND COALESCE(\"deleted\", 0) = 0",
                    new string[] { targetFolder,
                        NextDatabaseSortOrder(targetFolder).ToString(
                            CultureInfo.InvariantCulture),
                        info.Name });
                if (refresh) RefreshDatabases(info.Name);
            }
            else if (folder != null)
            {
                if (targetFolder == folder.Path ||
                    targetFolder.StartsWith(folder.Path + "/",
                        StringComparison.Ordinal))
                    return;
                int subtreeDepth = 0;
                foreach (FolderInfo f in LoadFolders())
                {
                    if (f.Path == folder.Path ||
                        f.Path.StartsWith(folder.Path + "/",
                            StringComparison.Ordinal))
                        subtreeDepth = Math.Max(subtreeDepth,
                            FolderDepth(f.Path) - FolderDepth(folder.Path) + 1);
                }
                if (FolderDepth(targetFolder) + subtreeDepth > 5)
                {
                    MessageBox.Show("フォルダは5階層までです。",
                        "pico Database", MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                    return;
                }
                string newPath = JoinPath(targetFolder, FolderName(folder.Path));
                if (newPath == folder.Path) return;
                if (db.QuerySingle("SELECT \"path\" FROM \"_title_folders\" " +
                        "WHERE \"path\" = ? AND COALESCE(\"deleted\", 0) = 0", new string[] { newPath }) != null)
                {
                    MessageBox.Show("移動先に同じ名前のフォルダがあります。",
                        "pico Database", MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                    return;
                }
                long order = NextFolderSortOrder(targetFolder);
                MoveFolderPath(folder.Path, newPath);
                db.Execute("UPDATE \"_title_folders\" SET \"sort_order\" = ? " +
                    "WHERE \"path\" = ? AND COALESCE(\"deleted\", 0) = 0",
                    new string[] { order.ToString(CultureInfo.InvariantCulture),
                        newPath });
                if (refresh) RefreshDatabases(null, newPath);
            }
        }

        private void OnTreeItemDrag(object sender, ItemDragEventArgs e)
        {
            TreeNode node = e.Item as TreeNode;
            if (node == null) return;
            databaseTree.SelectedNode = node;
            databaseTree.DoDragDrop(node, DragDropEffects.Move);
        }

        private void OnTreeDragEnter(object sender, DragEventArgs e)
        {
            e.Effect = e.Data.GetDataPresent(typeof(TreeNode))
                ? DragDropEffects.Move : DragDropEffects.None;
        }

        private void OnTreeDragOver(object sender, DragEventArgs e)
        {
            if (!e.Data.GetDataPresent(typeof(TreeNode)))
            {
                e.Effect = DragDropEffects.None;
                return;
            }
            e.Effect = DragDropEffects.Move;
        }

        private void OnTreeDragDrop(object sender, DragEventArgs e)
        {
            TreeNode dragged = e.Data.GetData(typeof(TreeNode)) as TreeNode;
            if (dragged == null) return;
            Point point = databaseTree.PointToClient(new Point(e.X, e.Y));
            TreeNode target = databaseTree.GetNodeAt(point);
            string targetFolder = "";
            if (target != null)
            {
                FolderInfo folder = target.Tag as FolderInfo;
                DatabaseInfo info = target.Tag as DatabaseInfo;
                if (folder != null) targetFolder = folder.Path;
                else if (info != null) targetFolder = info.FolderPath ?? "";
            }
            MoveNodeToFolder(dragged, targetFolder);
        }

        private void EnsureRecordColumns(string tableName)
        {
            List<string> all = GetAllColumns(tableName);
            if (!all.Contains("_edited_at"))
                db.Execute("ALTER TABLE " + SqliteDb.QuoteIdent(tableName) +
                    " ADD COLUMN \"_edited_at\" TEXT", null);
            if (!all.Contains("_deleted"))
                db.Execute("ALTER TABLE " + SqliteDb.QuoteIdent(tableName) +
                    " ADD COLUMN \"_deleted\" INTEGER NOT NULL DEFAULT 0", null);
            if (!all.Contains("_uuid"))
                db.Execute("ALTER TABLE " + SqliteDb.QuoteIdent(tableName) +
                    " ADD COLUMN \"_uuid\" TEXT", null);
            // Give every record a stable unique ID (used to merge copies
            // edited on different devices). Backfill rows that lack one.
            List<string[]> missingUuidRows = db.Query(
                "SELECT rowid FROM " + SqliteDb.QuoteIdent(tableName) +
                " WHERE \"_uuid\" IS NULL OR \"_uuid\" = ''", null);
            foreach (string[] missingUuidRow in missingUuidRows)
            {
                db.Execute("UPDATE " + SqliteDb.QuoteIdent(tableName) +
                    " SET \"_uuid\" = ? WHERE rowid = ?",
                    new string[] { Guid.NewGuid().ToString("D"),
                        missingUuidRow[0] });
            }
            try
            {
                db.Execute("CREATE UNIQUE INDEX IF NOT EXISTS " +
                    SqliteDb.QuoteIdent(tableName + "_uuid_idx") +
                    " ON " + SqliteDb.QuoteIdent(tableName) +
                    " (\"_uuid\")", null);
            }
            catch (Exception uuidIndexError)
            {
                Logger.Write("UUID index failed for " + tableName + ": " +
                    uuidIndexError.Message);
            }
        }

        private List<string> GetAllColumns(string tableName)
        {
            List<string> columns = new List<string>();
            List<string[]> rows = db.Query(
                "PRAGMA table_info(" + SqliteDb.QuoteIdent(tableName) + ")", null);
            foreach (string[] row in rows)
            {
                if (row.Length > 1) columns.Add(row[1]);
            }
            return columns;
        }

        private List<string> GetColumns(string tableName)
        {
            List<string> columns = new List<string>();
            foreach (string column in GetAllColumns(tableName))
            {
                if (column != "_edited_at" && column != "_deleted" &&
                    column != "_uuid" && column != "_parent_uuid")
                    columns.Add(column);
            }
            return columns;
        }

        private void LoadCurrent()
        {
            if (current == null)
            {
                currentColumns = new List<string>();
                displayedRows = new List<RowData>();
                displayedColumns = new List<string>();
                grid.Columns.Clear();
                grid.Rows.Clear();
                countLabel.Text = "データベースがありません";
                statusLabel.Text = dbPath;
                UpdateButtons();
                return;
            }
            currentColumns = GetColumns(current.TableName);
            string selectedTarget = targetCombo.SelectedItem as string;
            targetCombo.Items.Clear();
            targetCombo.Items.Add("全項目");
            foreach (string column in currentColumns) targetCombo.Items.Add(column);
            int index = selectedTarget == null ? 0 : targetCombo.Items.IndexOf(selectedTarget);
            targetCombo.SelectedIndex = index >= 0 ? index : 0;
            SearchAndDisplay();
        }

        private static string EscapeLike(string term)
        {
            return term.Replace("\\", "\\\\").Replace("%", "\\%").Replace("_", "\\_");
        }

        private bool CrossSearchEnabled()
        {
            return crossSearchCheck != null && crossSearchCheck.Checked;
        }

        private bool ChooseCrossTargets()
        {
            using (CrossTargetDialog dialog = new CrossTargetDialog(
                LoadDatabaseInfos(), LoadFolders(), crossTargets))
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return false;
                crossTargets = dialog.SelectedNames;
                crossTargetsChosen = true;
                if (CrossSearchEnabled()) SearchAndDisplay();
                return true;
            }
        }

        private void SearchAndDisplay()
        {
            RowData selectedBefore = SelectedRow();
            preserveSelectionUuid = selectedBefore != null
                ? selectedBefore.Uuid : null;
            bool cross = CrossSearchEnabled();
            if (!cross && (current == null || currentColumns.Count == 0))
            {
                if (current != null)
                {
                    countLabel.Text = "項目がありません";
                    statusLabel.Text = current.Name + " / " + dbPath;
                }
                UpdateButtons();
                return;
            }

            List<DatabaseInfo> scope = new List<DatabaseInfo>();
            if (cross)
            {
                foreach (DatabaseInfo info in LoadDatabaseInfos())
                {
                    if (crossTargets == null || crossTargets.Contains(info.Name))
                        scope.Add(info);
                }
            }
            else
            {
                scope.Add(current);
            }

            string targetName = targetCombo.SelectedIndex > 0
                ? targetCombo.SelectedItem as string : null;
            Regex regex = null;
            string[] terms = new string[0];
            if (regexCheck != null && regexCheck.Checked &&
                searchBox.Text.Trim().Length > 0)
            {
                try
                {
                    regex = new Regex(searchBox.Text,
                        RegexOptions.IgnoreCase);
                }
                catch (ArgumentException ex)
                {
                    countLabel.Text = "正規表現が正しくありません";
                    statusLabel.Text = ex.Message;
                    return;
                }
            }
            else
            {
                terms = searchBox.Text.Split(
                    new char[] { ' ', '\t', '　' },
                    StringSplitOptions.RemoveEmptyEntries);
            }

            displayedRows = new List<RowData>();
            displayedColumns = new List<string>();
            if (cross) displayedColumns.Add("データベース");
            long totalCount = 0;
            try
            {
                foreach (DatabaseInfo info in scope)
                {
                    EnsureRecordColumns(info.TableName);
                    List<string> columns = GetColumns(info.TableName);
                    foreach (string column in columns)
                    {
                        if (!displayedColumns.Contains(column))
                            displayedColumns.Add(column);
                    }
                    StringBuilder sql = new StringBuilder();
                    sql.Append("SELECT rowid");
                    foreach (string column in columns)
                        sql.Append(", ").Append(SqliteDb.QuoteIdent(column));
                    sql.Append(", \"_edited_at\", \"_uuid\" FROM ")
                       .Append(SqliteDb.QuoteIdent(info.TableName))
                       .Append(" WHERE COALESCE(\"_deleted\", 0) = 0");
                    string[] queryParameters = null;
                    if (!cross && linkParentUuid != null &&
                        GetAllColumns(info.TableName).Contains("_parent_uuid"))
                    {
                        sql.Append(" AND \"_parent_uuid\" = ?");
                        queryParameters = new string[] { linkParentUuid };
                    }
                    sql.Append(" ORDER BY rowid");
                    List<string[]> rows = db.Query(sql.ToString(),
                        queryParameters);
                    totalCount += rows.Count;
                    foreach (string[] row in rows)
                    {
                        RowData data = new RowData();
                        long.TryParse(row[0], out data.Id);
                        data.DatabaseName = info.Name;
                        data.TableName = info.TableName;
                        data.Columns = columns;
                        data.Values = new string[columns.Count];
                        for (int i = 0; i < columns.Count; i++)
                            data.Values[i] = i + 1 < row.Length ? row[i + 1] : "";
                        data.EditedAt = row.Length > columns.Count + 1
                            ? row[columns.Count + 1] : "";
                        data.Uuid = row.Length > columns.Count + 2
                            ? row[columns.Count + 2] : "";
                        if (MatchesSearch(data, terms, regex, targetName) &&
                            (cellFilterColumn == null ||
                             string.Equals(DisplayValue(data, cellFilterColumn),
                                 cellFilterValue, StringComparison.Ordinal)))
                            displayedRows.Add(data);
                    }
                }
            }
            catch (Exception ex)
            {
                Logger.Write("Search failed: " + ex);
                MessageBox.Show("検索に失敗しました。\n\n" + ex.Message,
                    "pico Database", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            if (showEditedCheck != null && showEditedCheck.Checked)
                displayedColumns.Add("編集日時");

            if (sortColumn >= 0 && sortColumn < displayedColumns.Count)
            {
                string columnName = displayedColumns[sortColumn];
                bool ascending = sortAscending;
                displayedRows.Sort(delegate(RowData a, RowData b)
                {
                    int result = CompareValues(
                        DisplayValue(a, columnName), DisplayValue(b, columnName));
                    if (result == 0)
                        result = string.Compare(a.DatabaseName, b.DatabaseName,
                            StringComparison.CurrentCulture);
                    return ascending ? result : -result;
                });
            }

            PopulateGrid();
            countLabel.Text = "表示 " + displayedRows.Count.ToString("N0", CultureInfo.CurrentCulture) +
                "件 / 全" + totalCount.ToString("N0", CultureInfo.CurrentCulture) + "件" +
                (linkParentUuid != null
                    ? "（" + (linkParentLabel ?? "") + "で絞り込み中）" : "") +
                (cellFilterColumn != null
                    ? "（" + cellFilterColumn + " = " +
                      (cellFilterValue.Length == 0 ? "空" : cellFilterValue) +
                      " で絞り込み中）" : "");
            if (clearLinkButton != null)
                clearLinkButton.Enabled = linkParentUuid != null ||
                    cellFilterColumn != null;
            statusLabel.Text = cross
                ? "横断検索: " + scope.Count.ToString(CultureInfo.InvariantCulture) +
                    "データベース / " + dbPath
                : current.Name +
                    (string.IsNullOrEmpty(current.UpdatedAt) ? "" : " / 更新 " + current.UpdatedAt) +
                    " / " + dbPath;
            UpdateButtons();
        }

        private static string DisplayValue(RowData row, string columnName)
        {
            if (columnName == "データベース") return row.DatabaseName ?? "";
            if (columnName == "編集日時") return row.EditedAt ?? "";
            if (row.Columns == null) return "";
            int index = row.Columns.IndexOf(columnName);
            return index >= 0 && index < row.Values.Length
                ? row.Values[index] ?? "" : "";
        }

        private static bool MatchesSearch(RowData row, string[] terms,
            Regex regex, string targetName)
        {
            List<string> values = new List<string>();
            if (targetName != null)
            {
                if (row.Columns == null || !row.Columns.Contains(targetName))
                    return false;
                values.Add(DisplayValue(row, targetName));
            }
            else
            {
                foreach (string value in row.Values) values.Add(value ?? "");
            }
            if (regex != null)
            {
                foreach (string value in values)
                    if (regex.IsMatch(value)) return true;
                return false;
            }
            foreach (string term in terms)
            {
                bool found = false;
                foreach (string value in values)
                {
                    if (value.IndexOf(term,
                            StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        found = true;
                        break;
                    }
                }
                if (!found) return false;
            }
            return true;
        }

        // Natural order: digit runs compare as numbers, so
        // 2 < 10, 劇場版2 < 劇場版10, 2026年9月 < 2026年10月.
        public static int CompareNatural(string a, string b)
        {
            return CompareValues(a, b);
        }

        private static int CompareValues(string a, string b)
        {
            if (string.IsNullOrEmpty(a) && string.IsNullOrEmpty(b)) return 0;
            if (string.IsNullOrEmpty(a)) return 1;
            if (string.IsNullOrEmpty(b)) return -1;
            int ia = 0, ib = 0;
            while (ia < a.Length && ib < b.Length)
            {
                if (char.IsDigit(a[ia]) && char.IsDigit(b[ib]))
                {
                    int startA = ia, startB = ib;
                    while (ia < a.Length && char.IsDigit(a[ia])) ia++;
                    while (ib < b.Length && char.IsDigit(b[ib])) ib++;
                    string numA = a.Substring(startA, ia - startA).TrimStart('0');
                    string numB = b.Substring(startB, ib - startB).TrimStart('0');
                    if (numA.Length != numB.Length)
                        return numA.Length.CompareTo(numB.Length);
                    int digitCompare = string.Compare(numA, numB,
                        StringComparison.Ordinal);
                    if (digitCompare != 0) return digitCompare;
                }
                else
                {
                    int charCompare = string.Compare(
                        a.Substring(ia, 1), b.Substring(ib, 1),
                        CultureInfo.CurrentCulture, CompareOptions.IgnoreCase);
                    if (charCompare != 0) return charCompare;
                    ia++;
                    ib++;
                }
            }
            if (ia < a.Length) return 1;
            if (ib < b.Length) return -1;
            return string.Compare(a, b, CultureInfo.CurrentCulture,
                CompareOptions.IgnoreCase);
        }

        // When no saved widths are in play and the fitted columns are
        // wider than the grid, shrink them proportionally so no
        // horizontal scrollbar is needed.
        private void ShrinkColumnsToFit()
        {
            if (grid.Columns.Count == 0 || grid.ClientSize.Width <= 0)
                return;
            foreach (DataGridViewColumn column in grid.Columns)
            {
                int index = column.Index;
                if (index < displayedColumns.Count &&
                    GetSetting(ColumnWidthKey(displayedColumns[index])) != null)
                    return; // user-set widths win
            }
            int total = 0;
            foreach (DataGridViewColumn column in grid.Columns)
                total += column.Width;
            int available = grid.ClientSize.Width - 4;
            if (total <= available) return;
            foreach (DataGridViewColumn column in grid.Columns)
            {
                int shrunk = column.Width * available / total;
                column.Width = shrunk < 50 ? 50 : shrunk;
            }
        }

        private string GetSetting(string key)
        {
            try
            {
                List<string[]> rows = db.Query(
                    "SELECT \"value\" FROM \"_title_settings\" " +
                    "WHERE \"key\" = ?", new string[] { key });
                return rows.Count > 0 ? rows[0][0] : null;
            }
            catch { return null; }
        }

        private void SetSetting(string key, string value)
        {
            try
            {
                db.Execute("INSERT OR REPLACE INTO \"_title_settings\" " +
                    "(\"key\", \"value\") VALUES (?, ?)",
                    new string[] { key, value });
            }
            catch (Exception ex) { Logger.Write("Save setting failed: " + ex); }
        }

        private string ColumnWidthKey(string columnName)
        {
            string scope = CrossSearchEnabled() || current == null
                ? "横断" : current.Name;
            return "colwidth|" + scope + "|" + columnName;
        }

        // Width that fits the longest displayed value (and the header).
        private int FitColumnWidth(string columnName)
        {
            string longest = columnName;
            foreach (RowData row in displayedRows)
            {
                string value = DisplayValue(row, columnName);
                if (value.Length > longest.Length) longest = value;
            }
            int width = TextRenderer.MeasureText(longest, grid.Font).Width + 18;
            if (width < 50) width = 50;
            return width;
        }

        private void FitTreeWidth()
        {
            int widest = 180;
            Stack<TreeNode> stack = new Stack<TreeNode>();
            foreach (TreeNode node in databaseTree.Nodes) stack.Push(node);
            while (stack.Count > 0)
            {
                TreeNode node = stack.Pop();
                int width = TextRenderer.MeasureText(node.Text,
                    databaseTree.Font).Width + node.Level * 20 + 60;
                if (width > widest) widest = width;
                foreach (TreeNode child in node.Nodes) stack.Push(child);
            }
            if (widest > 900) widest = 900;
            splitContainer.SplitterDistance = widest;
        }

        private void OnGridCellMouseDown(object sender,
            DataGridViewCellMouseEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0) return;
            if (e.Button == MouseButtons.Left)
            {
                Keys modifiers = Control.ModifierKeys;
                int rowIndex = e.RowIndex;
                int colIndex = e.ColumnIndex;
                BeginInvoke(new MethodInvoker(delegate
                {
                    MoveActiveCell(rowIndex, colIndex);
                    if ((modifiers & Keys.Alt) != 0)
                    {
                        if (anchorRow < 0)
                        {
                            anchorRow = rowIndex;
                            anchorCol = colIndex;
                        }
                        SelectCellRange(anchorRow, anchorCol, rowIndex,
                            colIndex, false);
                    }
                    else if ((modifiers & Keys.Shift) != 0)
                    {
                        if (anchorRow < 0) anchorRow = rowIndex;
                        SelectWholeRows(anchorRow, rowIndex, false);
                    }
                    else if ((modifiers & Keys.Control) != 0)
                    {
                        ToggleWholeRow(rowIndex);
                        anchorRow = rowIndex;
                        anchorCol = colIndex;
                    }
                    else
                    {
                        anchorRow = rowIndex;
                        anchorCol = colIndex;
                        SelectWholeRows(rowIndex, rowIndex, false);
                    }
                    UpdateButtons();
                }));
                return;
            }
            if (e.Button != MouseButtons.Right) return;
            if (!grid.Rows[e.RowIndex].Cells[e.ColumnIndex].Selected)
            {
                SelectWholeRows(e.RowIndex, e.RowIndex, false);
                anchorRow = activeRow = e.RowIndex;
                anchorCol = activeCol = e.ColumnIndex;
            }
            string columnName = displayedColumns[e.ColumnIndex];
            string value = Convert.ToString(
                grid.Rows[e.RowIndex].Cells[e.ColumnIndex].Value) ?? "";
            ContextMenuStrip menu = new ContextMenuStrip();
            ToolStripMenuItem editItem = new ToolStripMenuItem("編集する");
            editItem.Click += delegate { EditRow(); };
            menu.Items.Add(editItem);
            string label = value.Length == 0
                ? "「" + columnName + "」が空の行で絞り込む"
                : "「" + columnName + "」が「" + value + "」の行で絞り込む";
            ToolStripMenuItem filterItem = new ToolStripMenuItem(label);
            filterItem.Click += delegate
            {
                cellFilterColumn = columnName;
                cellFilterValue = value;
                SearchAndDisplay();
            };
            menu.Items.Add(filterItem);
            if (cellFilterColumn != null)
            {
                ToolStripMenuItem clearItem =
                    new ToolStripMenuItem("絞り込みを解除する");
                clearItem.Click += delegate
                {
                    cellFilterColumn = null;
                    cellFilterValue = null;
                    SearchAndDisplay();
                };
                menu.Items.Add(clearItem);
            }
            menu.Show(grid, grid.PointToClient(Cursor.Position));
        }

        private void PopulateGrid()
        {
            populatingGrid = true;
            grid.SuspendLayout();
            grid.Columns.Clear();
            grid.Rows.Clear();
            for (int i = 0; i < displayedColumns.Count; i++)
            {
                DataGridViewTextBoxColumn column = new DataGridViewTextBoxColumn();
                column.HeaderText = displayedColumns[i];
                column.Name = "col" + i.ToString(CultureInfo.InvariantCulture);
                column.SortMode = DataGridViewColumnSortMode.Programmatic;
                int savedWidth;
                column.Width = int.TryParse(
                    GetSetting(ColumnWidthKey(displayedColumns[i])),
                    out savedWidth) && savedWidth >= 30
                    ? savedWidth : FitColumnWidth(displayedColumns[i]);
                grid.Columns.Add(column);
                if (i == sortColumn)
                {
                    column.HeaderCell.SortGlyphDirection = sortAscending
                        ? SortOrder.Ascending : SortOrder.Descending;
                }
            }
            foreach (RowData row in displayedRows)
            {
                string[] cells = new string[displayedColumns.Count];
                for (int i = 0; i < displayedColumns.Count; i++)
                    cells[i] = DisplayValue(row, displayedColumns[i]);
                int index = grid.Rows.Add(cells);
                grid.Rows[index].Tag = row;
            }
            ShrinkColumnsToFit();
            if (!string.IsNullOrEmpty(preserveSelectionUuid))
            {
                foreach (DataGridViewRow gridRow in grid.Rows)
                {
                    RowData rowData = gridRow.Tag as RowData;
                    if (rowData != null && string.Equals(rowData.Uuid,
                            preserveSelectionUuid, StringComparison.Ordinal))
                    {
                        SelectWholeRows(gridRow.Index, gridRow.Index,
                            false);
                        anchorRow = activeRow = gridRow.Index;
                        anchorCol = activeCol = 0;
                        if (gridRow.Cells.Count > 0)
                            grid.CurrentCell = gridRow.Cells[0];
                        break;
                    }
                }
            }
            grid.ResumeLayout();
            populatingGrid = false;
            grid.SelectionChanged -= OnGridSelectionChanged;
            grid.SelectionChanged += OnGridSelectionChanged;
            UpdateButtons();
        }

        private int EstimateColumnWidth(string columnName)
        {
            int maxLength = columnName.Length;
            int checkedRows = 0;
            foreach (RowData row in displayedRows)
            {
                int length = DisplayValue(row, columnName).Length;
                if (length > maxLength) maxLength = length;
                if (++checkedRows >= 200) break;
            }
            int width = 40 + maxLength * 14;
            if (width < 80) width = 80;
            if (width > 420) width = 420;
            return width;
        }

        private void OnGridSelectionChanged(object sender, EventArgs e)
        {
            UpdateButtons();
        }

        private int EstimateColumnWidth(int columnIndex)
        {
            int maxLength = currentColumns[columnIndex].Length;
            int checkedRows = 0;
            foreach (RowData row in displayedRows)
            {
                int length = row.Values[columnIndex].Length;
                if (length > maxLength) maxLength = length;
                checkedRows++;
                if (checkedRows >= 200) break;
            }
            int width = 40 + maxLength * 14;
            if (width < 80) width = 80;
            if (width > 420) width = 420;
            return width;
        }

        private void OnColumnHeaderClick(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (e.ColumnIndex < 0) return;
            if (sortColumn == e.ColumnIndex)
            {
                sortAscending = !sortAscending;
            }
            else
            {
                sortColumn = e.ColumnIndex;
                sortAscending = true;
            }
            SearchAndDisplay();
        }

        // Double-clicking a row opens a child database (one that has a
        // hidden _parent_uuid column) filtered to rows whose
        // _parent_uuid equals the clicked row's UUID. Returns false when
        // no such child database exists, so the caller can edit instead.
        private bool OpenLinkedDatabase()
        {
            RowData row = SelectedRow();
            if (row == null || string.IsNullOrEmpty(row.Uuid) ||
                current == null || CrossSearchEnabled() ||
                linkParentUuid != null)
                return false;
            DatabaseInfo explicitChild = GetLinkedChild(current);
            List<DatabaseInfo> candidates = new List<DatabaseInfo>();
            if (explicitChild != null) candidates.Add(explicitChild);
            foreach (DatabaseInfo info in LoadDatabaseInfos())
            {
                if (explicitChild == null) candidates.Add(info);
            }
            foreach (DatabaseInfo info in candidates)
            {
                if (string.Equals(info.Name, current.Name,
                        StringComparison.OrdinalIgnoreCase))
                    continue;
                if (!GetAllColumns(info.TableName).Contains("_parent_uuid"))
                    continue;
                // Only dive in when the child actually holds rows for
                // this record; otherwise fall through to editing.
                List<string[]> linked = db.Query(
                    "SELECT COUNT(*) FROM " +
                    SqliteDb.QuoteIdent(info.TableName) +
                    " WHERE \"_parent_uuid\" = ? AND " +
                    "COALESCE(\"_deleted\", 0) = 0",
                    new string[] { row.Uuid });
                if (linked.Count == 0 || linked[0][0] == "0")
                    continue;
                string label = row.Values != null && row.Values.Length > 0
                    ? row.Values[0] : current.Name;
                cellFilterColumn = null;
                cellFilterValue = null;
                RefreshDatabases(info.Name);
                linkParentUuid = row.Uuid;
                linkParentLabel = label;
                SearchAndDisplay();
                return true;
            }
            return false;
        }

        private RowData SelectedRow()
        {
            int rowIndex = activeRow;
            if (rowIndex < 0 || rowIndex >= grid.Rows.Count)
            {
                if (grid.CurrentCell != null)
                    rowIndex = grid.CurrentCell.RowIndex;
            }
            if (rowIndex < 0 || rowIndex >= grid.Rows.Count) return null;
            return grid.Rows[rowIndex].Tag as RowData;
        }

        private void SelectCellRange(int row1, int col1, int row2, int col2,
            bool addToSelection)
        {
            if (!addToSelection) grid.ClearSelection();
            int rMin = Math.Min(row1, row2), rMax = Math.Max(row1, row2);
            int cMin = Math.Min(col1, col2), cMax = Math.Max(col1, col2);
            for (int r = rMin; r <= rMax; r++)
            {
                if (r < 0 || r >= grid.Rows.Count) continue;
                for (int c = cMin; c <= cMax; c++)
                {
                    if (c < 0 || c >= grid.Columns.Count) continue;
                    grid.Rows[r].Cells[c].Selected = true;
                }
            }
        }

        private void SelectWholeRows(int row1, int row2, bool addToSelection)
        {
            if (grid.Columns.Count == 0) return;
            SelectCellRange(row1, 0, row2, grid.Columns.Count - 1,
                addToSelection);
        }

        private void ToggleWholeRow(int rowIndex)
        {
            if (rowIndex < 0 || rowIndex >= grid.Rows.Count) return;
            bool allSelected = grid.Columns.Count > 0;
            for (int c = 0; c < grid.Columns.Count; c++)
            {
                if (!grid.Rows[rowIndex].Cells[c].Selected)
                    allSelected = false;
            }
            for (int c = 0; c < grid.Columns.Count; c++)
                grid.Rows[rowIndex].Cells[c].Selected = !allSelected;
        }

        private void MoveActiveCell(int rowIndex, int colIndex)
        {
            activeRow = Math.Max(0, Math.Min(rowIndex, grid.Rows.Count - 1));
            activeCol = Math.Max(0,
                Math.Min(colIndex, grid.Columns.Count - 1));
            if (activeRow >= 0 && grid.Rows.Count > 0)
            {
                try
                {
                    if (activeRow < grid.FirstDisplayedScrollingRowIndex)
                        grid.FirstDisplayedScrollingRowIndex = activeRow;
                    else if (activeRow >= grid.FirstDisplayedScrollingRowIndex +
                        grid.DisplayedRowCount(false))
                        grid.FirstDisplayedScrollingRowIndex = activeRow -
                            grid.DisplayedRowCount(false) + 1;
                }
                catch { }
            }
        }

        private List<RowData> SelectedRowDatas()
        {
            List<RowData> result = new List<RowData>();
            HashSet<int> seen = new HashSet<int>();
            foreach (DataGridViewCell cell in grid.SelectedCells)
            {
                if (!seen.Add(cell.RowIndex)) continue;
                RowData rowData = grid.Rows[cell.RowIndex].Tag as RowData;
                if (rowData != null) result.Add(rowData);
            }
            result.Sort(delegate(RowData a, RowData b)
            {
                return displayedRows.IndexOf(a).CompareTo(
                    displayedRows.IndexOf(b));
            });
            return result;
        }

        private void CopySelectionToClipboard()
        {
            if (grid.SelectedCells.Count == 0) return;
            SortedDictionary<int, SortedDictionary<int, string>> rows =
                new SortedDictionary<int, SortedDictionary<int, string>>();
            foreach (DataGridViewCell cell in grid.SelectedCells)
            {
                SortedDictionary<int, string> cols;
                if (!rows.TryGetValue(cell.RowIndex, out cols))
                {
                    cols = new SortedDictionary<int, string>();
                    rows[cell.RowIndex] = cols;
                }
                cols[cell.ColumnIndex] =
                    Convert.ToString(cell.Value) ?? "";
            }
            StringBuilder sb = new StringBuilder();
            foreach (KeyValuePair<int, SortedDictionary<int, string>> row
                in rows)
            {
                bool first = true;
                foreach (KeyValuePair<int, string> col in row.Value)
                {
                    if (!first) sb.Append('\t');
                    sb.Append(col.Value.Replace("\r", " ")
                        .Replace("\n", " ").Replace("\t", " "));
                    first = false;
                }
                sb.Append("\r\n");
            }
            try { Clipboard.SetText(sb.ToString()); }
            catch (Exception ex)
            {
                Logger.Write("Copy failed: " + ex);
            }
        }

        private void ImportFromFiles()
        {
            using (OpenFileDialog dialog = new OpenFileDialog())
            {
                dialog.Title = "取り込むファイルを選んでください";
                dialog.Filter = "テキストファイル (*.txt;*.tsv;*.csv)|*.txt;*.tsv;*.csv|すべてのファイル (*.*)|*.*";
                dialog.Multiselect = true;
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                foreach (string path in dialog.FileNames) ImportFromFile(path);
            }
        }

        private void ImportFromFile(string path)
        {
            try
            {
                string text = TextImportParser.ReadFileText(path);
                ImportText(text, Path.GetFileName(path),
                    Path.GetFileNameWithoutExtension(path));
            }
            catch (Exception ex)
            {
                Logger.Write("Import read failed: " + path + " " + ex);
                MessageBox.Show("ファイルを読み込めませんでした。\n" + path + "\n\n" + ex.Message,
                    "pico Database", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void EnsureFolder(string path)
        {
            if (string.IsNullOrEmpty(path)) return;
            string[] parts = path.Split('/');
            string current = "";
            foreach (string part in parts)
            {
                string parent = current;
                current = JoinPath(current, part);
                if (db.QuerySingle("SELECT \"path\" FROM \"_title_folders\" " +
                        "WHERE \"path\" = ? AND COALESCE(\"deleted\", 0) = 0", new string[] { current }) == null)
                {
                    db.Execute("INSERT INTO \"_title_folders\" " +
                        "(\"uuid\", \"path\", \"sort_order\", \"edited_at\", " +
                        "\"deleted\") VALUES (?, ?, ?, ?, 0)",
                        new string[] { Guid.NewGuid().ToString("D"), current,
                            NextFolderSortOrder(parent).ToString(
                                CultureInfo.InvariantCulture), NowText() });
                }
            }
        }

        // Explorer-style folder picker (the modern file dialog in
        // folder mode), falling back to the classic dialog.
        private string PickFolderExplorerStyle()
        {
            try
            {
                using (OpenFileDialog dialog = new OpenFileDialog())
                {
                    dialog.Title = "取り込むフォルダを選んでください";
                    dialog.ValidateNames = false;
                    dialog.CheckFileExists = false;
                    dialog.CheckPathExists = true;
                    dialog.FileName = "このフォルダを取り込む";
                    dialog.Filter = "フォルダ|*.none";
                    if (dialog.ShowDialog(this) != DialogResult.OK)
                        return null;
                    string folder = Path.GetDirectoryName(dialog.FileName);
                    return string.IsNullOrEmpty(folder) ? null : folder;
                }
            }
            catch (Exception ex)
            {
                Logger.Write("Explorer folder picker failed: " + ex);
                using (FolderBrowserDialog dialog = new FolderBrowserDialog())
                {
                    dialog.Description = "取り込むフォルダを選んでください。" +
                        "サブフォルダはアプリ内のフォルダになります。";
                    dialog.ShowNewFolderButton = false;
                    return dialog.ShowDialog(this) == DialogResult.OK
                        ? dialog.SelectedPath : null;
                }
            }
        }

        private void ImportFolder()
        {
            string picked = PickFolderExplorerStyle();
            if (picked == null) return;
            {
                string root = picked.TrimEnd(
                    Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                string rootName = Path.GetFileName(root);
                if (rootName.Length == 0) rootName = "取り込み";
                List<string> files = new List<string>();
                foreach (string pattern in new string[] { "*.csv", "*.tsv", "*.txt" })
                    files.AddRange(Directory.GetFiles(root, pattern,
                        SearchOption.AllDirectories));
                files.Sort(StringComparer.CurrentCulture);
                if (files.Count == 0)
                {
                    MessageBox.Show("取り込めるファイル (csv、tsv、txt) がありません。",
                        "フォルダごと取り込む", MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                    return;
                }
                string parent = TargetFolderPath();
                using (BulkImportDialog confirm = new BulkImportDialog(
                    files.Count, JoinPath(parent, rootName)))
                {
                    if (confirm.ShowDialog(this) != DialogResult.OK) return;
                    int created = 0, appended = 0, replaced = 0, skipped = 0;
                    List<string> failures = new List<string>();
                    foreach (string file in files)
                    {
                        try
                        {
                            string relative = file.Substring(root.Length)
                                .TrimStart(Path.DirectorySeparatorChar,
                                    Path.AltDirectorySeparatorChar);
                            string dir = Path.GetDirectoryName(relative) ?? "";
                            string folderPath = JoinPath(parent, rootName);
                            if (dir.Length > 0)
                            {
                                foreach (string part in dir.Split(
                                    Path.DirectorySeparatorChar,
                                    Path.AltDirectorySeparatorChar))
                                    folderPath = JoinPath(folderPath, part);
                            }
                            if (FolderDepth(folderPath) > 5)
                            {
                                failures.Add(relative + ": フォルダが5階層を超えます");
                                skipped++;
                                continue;
                            }
                            string text = TextImportParser.ReadFileText(file);
                            ImportData data = TextImportParser.Parse(text,
                                confirm.UseFirstLineAsName,
                                Path.GetFileNameWithoutExtension(file),
                                confirm.UseHeader,
                                TextImportParser.DelimiterAuto);
                            DatabaseInfo existing = FindDatabase(data.Name);
                            if (existing != null &&
                                confirm.DuplicatePolicy == 0)
                            {
                                skipped++;
                                continue;
                            }
                            EnsureFolder(folderPath);
                            int mode = existing == null ? 0
                                : confirm.DuplicatePolicy == 1 ? 1 : 2;
                            ExecuteImport(data, existing, mode, folderPath);
                            if (mode == 0) created++;
                            else if (mode == 1) appended++;
                            else replaced++;
                        }
                        catch (Exception ex)
                        {
                            Logger.Write("Bulk import failed: " + file + " " + ex);
                            failures.Add(Path.GetFileName(file) + ": " + ex.Message);
                        }
                    }
                    RefreshDatabases(null, JoinPath(parent, rootName));
                    StringBuilder report = new StringBuilder();
                    report.Append("作成 ").Append(created)
                        .Append("、追記 ").Append(appended)
                        .Append("、置き換え ").Append(replaced)
                        .Append("、スキップ ").Append(skipped)
                        .Append("、失敗 ").Append(failures.Count).Append("件");
                    foreach (string failure in failures)
                        report.Append("\n").Append(failure);
                    MessageBox.Show(report.ToString(), "フォルダごと取り込む",
                        MessageBoxButtons.OK,
                        failures.Count == 0 ? MessageBoxIcon.Information
                            : MessageBoxIcon.Warning);
                }
            }
        }

        private void ImportFromPaste()
        {
            using (PasteDialog dialog = new PasteDialog())
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                ImportText(dialog.TextValue, "貼り付け", "");
            }
        }

        private void ImportText(string text, string sourceName, string suggestedName)
        {
            ImportData data;
            using (ImportDialog dialog = new ImportDialog(text, sourceName, suggestedName))
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                data = dialog.ResultData;
            }

            DatabaseInfo existing = FindDatabase(data.Name);
            int mode = 0; // 0=new, 1=append, 2=replace
            if (existing != null)
            {
                using (DuplicateDialog dialog = new DuplicateDialog(existing))
                {
                    dialog.ShowDialog(this);
                    if (dialog.Choice == DuplicateDialog.ChoiceCancel) return;
                    mode = dialog.Choice == DuplicateDialog.ChoiceAppend ? 1 : 2;
                }
                if (mode == 2)
                {
                    DialogResult answer = MessageBox.Show(
                        "「" + existing.Name + "」の既存データ " +
                        existing.Count.ToString("N0", CultureInfo.CurrentCulture) +
                        "件を消して、取り込んだ内容に置き換えます。よろしいですか。",
                        "置き換えの確認", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                    if (answer != DialogResult.Yes) return;
                }
            }

            try
            {
                ExecuteImport(data, existing, mode);
            }
            catch (Exception ex)
            {
                Logger.Write("Import failed: " + ex);
                MessageBox.Show("取り込みに失敗しました。データは変更されていません。\n\n" + ex.Message,
                    "pico Database", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            searchBox.Text = "";
            sortColumn = -1;
            RefreshDatabases(data.Name);
            string action = mode == 1 ? "追記" : (mode == 2 ? "置き換え" : "作成");
            MessageBox.Show("「" + data.Name + "」へ " +
                data.Rows.Count.ToString("N0", CultureInfo.CurrentCulture) +
                "件を" + action + "しました。",
                "取り込み完了", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private DatabaseInfo FindDatabase(string name)
        {
            foreach (DatabaseInfo info in LoadDatabaseInfos())
            {
                if (string.Equals(info.Name, name, StringComparison.OrdinalIgnoreCase))
                    return info;
            }
            return null;
        }

        private string MakeTableName(string databaseName)
        {
            string tableName = databaseName.Trim();
            if (tableName.Length == 0) tableName = "database";
            if (tableName.StartsWith("sqlite_", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(tableName, "_title_databases", StringComparison.OrdinalIgnoreCase))
                tableName = "tbl_" + tableName;
            string candidate = tableName;
            int suffix = 2;
            while (true)
            {
                string found = db.QuerySingle(
                    "SELECT name FROM sqlite_master WHERE type='table' AND name = ? COLLATE NOCASE",
                    new string[] { candidate });
                if (found == null) return candidate;
                candidate = tableName + "_" + suffix.ToString(CultureInfo.InvariantCulture);
                suffix++;
            }
        }

        private static string NowText()
        {
            return DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
        }

        private void CreateTable(string tableName, List<string> columns)
        {
            StringBuilder sql = new StringBuilder();
            sql.Append("CREATE TABLE ").Append(SqliteDb.QuoteIdent(tableName)).Append(" (");
            for (int i = 0; i < columns.Count; i++)
            {
                if (i > 0) sql.Append(", ");
                sql.Append(SqliteDb.QuoteIdent(columns[i])).Append(" TEXT");
            }
            if (columns.Count > 0) sql.Append(", ");
            sql.Append("\"_uuid\" TEXT, \"_edited_at\" TEXT, " +
                "\"_deleted\" INTEGER NOT NULL DEFAULT 0");
            sql.Append(")");
            db.Execute(sql.ToString(), null);
            db.Execute("CREATE UNIQUE INDEX " +
                SqliteDb.QuoteIdent(tableName + "_uuid_idx") +
                " ON " + SqliteDb.QuoteIdent(tableName) +
                " (\"_uuid\")", null);
        }

        private void InsertRows(string tableName, List<string> targetColumns,
            List<string[]> rows, int[] mapping)
        {
            InsertRows(tableName, targetColumns, rows, mapping, null);
        }

        private void InsertRows(string tableName, List<string> targetColumns,
            List<string[]> rows, int[] mapping, string[] suppliedUuids)
        {
            if (rows.Count == 0 || targetColumns.Count == 0) return;
            bool fillParentUuid = linkParentUuid != null &&
                !targetColumns.Contains("_parent_uuid") &&
                GetAllColumns(tableName).Contains("_parent_uuid");
            StringBuilder sql = new StringBuilder();
            sql.Append("INSERT INTO ").Append(SqliteDb.QuoteIdent(tableName)).Append(" (");
            for (int i = 0; i < targetColumns.Count; i++)
            {
                if (i > 0) sql.Append(", ");
                sql.Append(SqliteDb.QuoteIdent(targetColumns[i]));
            }
            if (fillParentUuid) sql.Append(", \"_parent_uuid\"");
            sql.Append(", \"_uuid\", \"_edited_at\", \"_deleted\") VALUES (");
            for (int i = 0; i < targetColumns.Count; i++)
            {
                if (i > 0) sql.Append(", ");
                sql.Append("?");
            }
            sql.Append(fillParentUuid ? ", ?, ?, ?, 0)" : ", ?, ?, 0)");

            List<string[]> parameterSets = new List<string[]>();
            int rowIndex = 0;
            foreach (string[] row in rows)
            {
                string[] parameters = new string[targetColumns.Count +
                    (fillParentUuid ? 3 : 2)];
                for (int i = 0; i < targetColumns.Count; i++)
                {
                    int source = mapping == null ? i : mapping[i];
                    parameters[i] = source >= 0 && source < row.Length ? row[source] : "";
                }
                int parameterIndex = targetColumns.Count;
                if (fillParentUuid)
                    parameters[parameterIndex++] = linkParentUuid;
                string suppliedUuid = suppliedUuids != null &&
                    rowIndex < suppliedUuids.Length
                    ? suppliedUuids[rowIndex] : null;
                Guid parsedUuid;
                parameters[parameterIndex++] =
                    !string.IsNullOrEmpty(suppliedUuid) &&
                    Guid.TryParse(suppliedUuid, out parsedUuid)
                    ? parsedUuid.ToString("D")
                    : Guid.NewGuid().ToString("D");
                rowIndex++;
                parameters[parameterIndex] = NowText();
                parameterSets.Add(parameters);
            }
            db.ExecuteMany(sql.ToString(), parameterSets);
        }

        private void ExecuteImport(ImportData data, DatabaseInfo existing, int mode)
        {
            ExecuteImport(data, existing, mode, null);
        }

        private void ExecuteImport(ImportData data, DatabaseInfo existing,
            int mode, string folderOverride)
        {
            // A _uuid column in the import file supplies each record's
            // UUID, so another database can link to these records by
            // _parent_uuid. It is not stored as a visible column.
            string[] suppliedUuids = null;
            int uuidColumnIndex = -1;
            for (int i = 0; i < data.Columns.Count; i++)
            {
                if (string.Equals(data.Columns[i], "_uuid",
                        StringComparison.OrdinalIgnoreCase))
                    uuidColumnIndex = i;
            }
            if (uuidColumnIndex >= 0)
            {
                suppliedUuids = new string[data.Rows.Count];
                for (int r = 0; r < data.Rows.Count; r++)
                {
                    suppliedUuids[r] = uuidColumnIndex < data.Rows[r].Length
                        ? data.Rows[r][uuidColumnIndex] : "";
                }
                data.Columns.RemoveAt(uuidColumnIndex);
            }
            db.Execute("BEGIN IMMEDIATE", null);
            try
            {
                if (mode == 1 && existing != null)
                {
                    // Append: map by column name when a header was used,
                    // otherwise by position. Add columns that are missing.
                    List<string> existingColumns = GetColumns(existing.TableName);
                    List<string> targetColumns = new List<string>();
                    List<int> mappingList = new List<int>();
                    for (int i = 0; i < data.Columns.Count; i++)
                    {
                        int sourceIndex = uuidColumnIndex >= 0 &&
                            i >= uuidColumnIndex ? i + 1 : i;
                        string columnName;
                        if (data.UseHeader)
                        {
                            columnName = data.Columns[i];
                        }
                        else if (i < existingColumns.Count)
                        {
                            columnName = existingColumns[i];
                        }
                        else
                        {
                            columnName = TextImportParser.NormalizeColumns(
                                new List<string>(existingColumns) { "項目" +
                                    (i + 1).ToString(CultureInfo.InvariantCulture) },
                                existingColumns.Count + 1)[existingColumns.Count];
                        }

                        bool exists = false;
                        foreach (string c in existingColumns)
                        {
                            if (string.Equals(c, columnName,
                                    StringComparison.OrdinalIgnoreCase))
                                exists = true;
                        }
                        if (!exists)
                        {
                            db.Execute("ALTER TABLE " + SqliteDb.QuoteIdent(existing.TableName) +
                                " ADD COLUMN " + SqliteDb.QuoteIdent(columnName) + " TEXT", null);
                            existingColumns.Add(columnName);
                        }
                        targetColumns.Add(columnName);
                        mappingList.Add(sourceIndex);
                    }
                    InsertRows(existing.TableName, targetColumns, data.Rows,
                        mappingList.ToArray(), suppliedUuids);
                    if (folderOverride != null)
                    {
                        db.Execute("UPDATE \"_title_databases\" SET \"updated_at\" = ?, " +
                            "\"folder_path\" = ?, \"sort_order\" = ? WHERE \"name\" = ? AND COALESCE(\"deleted\", 0) = 0",
                            new string[] { NowText(), folderOverride,
                                NextDatabaseSortOrder(folderOverride).ToString(
                                    CultureInfo.InvariantCulture),
                                existing.Name });
                    }
                    else
                    {
                        db.Execute("UPDATE \"_title_databases\" SET \"updated_at\" = ? WHERE \"name\" = ? AND COALESCE(\"deleted\", 0) = 0",
                            new string[] { NowText(), existing.Name });
                    }
                }
                else
                {
                    if (mode == 2 && existing != null)
                    {
                        // Keep the old database as a deletion record (its
                        // table stays until optimize) so a later merge
                        // knows it was replaced, not merely missing.
                        db.Execute("UPDATE \"_title_databases\" " +
                            "SET \"deleted\" = 1, \"edited_at\" = ? " +
                            "WHERE \"name\" = ? " +
                            "AND COALESCE(\"deleted\", 0) = 0",
                            new string[] { NowText(), existing.Name });
                    }
                    string tableName = MakeTableName(data.Name);
                    CreateTable(tableName, data.Columns);
                    string folderPath = folderOverride != null
                        ? folderOverride
                        : existing != null
                            ? existing.FolderPath ?? "" : TargetFolderPath();
                    long sortOrder = existing != null && folderOverride == null
                        ? existing.SortOrder
                        : NextDatabaseSortOrder(folderPath);
                    db.Execute("INSERT INTO \"_title_databases\" " +
                        "(\"uuid\", \"name\", \"table_name\", \"created_at\", " +
                        "\"updated_at\", \"folder_path\", \"sort_order\", " +
                        "\"edited_at\", \"deleted\") " +
                        "VALUES (?, ?, ?, ?, ?, ?, ?, ?, 0)",
                        new string[] { Guid.NewGuid().ToString("D"),
                            data.Name, tableName, NowText(), NowText(),
                            folderPath,
                            sortOrder.ToString(CultureInfo.InvariantCulture),
                            NowText() });
                    int[] createMapping = null;
                    if (uuidColumnIndex >= 0)
                    {
                        createMapping = new int[data.Columns.Count];
                        for (int i = 0; i < data.Columns.Count; i++)
                            createMapping[i] = i >= uuidColumnIndex
                                ? i + 1 : i;
                    }
                    InsertRows(tableName, data.Columns, data.Rows,
                        createMapping, suppliedUuids);
                }
                db.Execute("COMMIT", null);
            }
            catch
            {
                try { db.Execute("ROLLBACK", null); } catch { }
                throw;
            }
        }

        private static string IniPath()
        {
            return Path.Combine(AppDomain.CurrentDomain.BaseDirectory,
                "pico-database.ini");
        }

        private static string ReadLastDbPath()
        {
            string fallback = Path.Combine(
                AppDomain.CurrentDomain.BaseDirectory,
                "pico-database.sqlite3");
            try
            {
                string iniPath = IniPath();
                if (!File.Exists(iniPath))
                {
                    string oldIniPath = Path.Combine(
                        AppDomain.CurrentDomain.BaseDirectory,
                        "title-database.ini");
                    if (File.Exists(oldIniPath)) iniPath = oldIniPath;
                }
                if (File.Exists(iniPath))
                {
                    foreach (string line in File.ReadAllLines(iniPath))
                    {
                        if (line.StartsWith("dbPath=") &&
                            line.Length > 7)
                        {
                            string path = line.Substring(7).Trim();
                            if (path.Length > 0) return path;
                        }
                    }
                }
            }
            catch { }
            return fallback;
        }

        private void SwitchDbFile(string path)
        {
            try
            {
                SqliteDb newDb = new SqliteDb(path);
                db.Dispose();
                db = newDb;
                dbPath = path;
                current = null;
                currentColumns = new List<string>();
                linkParentUuid = null;
                linkParentLabel = null;
                cellFilterColumn = null;
                cellFilterValue = null;
                crossTargets = null;
                crossTargetsChosen = false;
                try { File.WriteAllText(IniPath(), "dbPath=" + path); }
                catch { }
                Logger.Write("Switched database: " + path);
                RefreshDatabases(null);
            }
            catch (Exception ex)
            {
                Logger.Write("Switch database failed: " + ex);
                MessageBox.Show("データベースファイルを開けませんでした。\n\n" +
                    ex.Message, "pico Database",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void OpenDbFile()
        {
            using (OpenFileDialog dialog = new OpenFileDialog())
            {
                dialog.Title = "データベースファイルを開く";
                dialog.Filter =
                    "SQLiteデータベース (*.sqlite3;*.db)|*.sqlite3;*.db|" +
                    "すべてのファイル (*.*)|*.*";
                string directory = Path.GetDirectoryName(dbPath);
                if (!string.IsNullOrEmpty(directory) &&
                    Directory.Exists(directory))
                    dialog.InitialDirectory = directory;
                if (dialog.ShowDialog(this) == DialogResult.OK)
                    SwitchDbFile(dialog.FileName);
            }
        }

        private void CreateDbFile()
        {
            using (SaveFileDialog dialog = new SaveFileDialog())
            {
                dialog.Title = "新規データベースファイル";
                dialog.Filter = "SQLiteデータベース (*.sqlite3)|*.sqlite3";
                dialog.FileName = "pico-database.sqlite3";
                if (dialog.ShowDialog(this) == DialogResult.OK)
                    SwitchDbFile(dialog.FileName);
            }
        }

        private DatabaseInfo GetLinkedChild(DatabaseInfo parent)
        {
            if (parent == null || string.IsNullOrEmpty(parent.Uuid))
                return null;
            List<string[]> rows = db.Query(
                "SELECT \"child_uuid\" FROM \"_title_links\" " +
                "WHERE \"parent_uuid\" = ?",
                new string[] { parent.Uuid });
            if (rows.Count == 0) return null;
            foreach (DatabaseInfo info in LoadDatabaseInfos())
            {
                if (string.Equals(info.Uuid, rows[0][0],
                        StringComparison.OrdinalIgnoreCase))
                    return info;
            }
            return null;
        }

        private DatabaseInfo GetLinkedParent(DatabaseInfo child)
        {
            if (child == null || string.IsNullOrEmpty(child.Uuid))
                return null;
            List<string[]> rows = db.Query(
                "SELECT \"parent_uuid\" FROM \"_title_links\" " +
                "WHERE \"child_uuid\" = ?",
                new string[] { child.Uuid });
            if (rows.Count == 0) return null;
            foreach (DatabaseInfo info in LoadDatabaseInfos())
            {
                if (string.Equals(info.Uuid, rows[0][0],
                        StringComparison.OrdinalIgnoreCase))
                    return info;
            }
            return null;
        }

        private string LinkMarker(DatabaseInfo info,
            List<DatabaseInfo> infos)
        {
            string marker = "";
            DatabaseInfo child = GetLinkedChild(info);
            if (child != null) marker += " →" + child.Name;
            DatabaseInfo parent = GetLinkedParent(info);
            if (parent != null) marker += " ←" + parent.Name;
            return marker;
        }

        private void SetLink(DatabaseInfo parent, DatabaseInfo child)
        {
            if (parent != null)
                db.Execute("DELETE FROM \"_title_links\" " +
                    "WHERE \"parent_uuid\" = ?",
                    new string[] { parent.Uuid });
            if (child != null)
                db.Execute("DELETE FROM \"_title_links\" " +
                    "WHERE \"child_uuid\" = ?",
                    new string[] { child.Uuid });
            if (parent == null || child == null) return;
            if (!GetAllColumns(child.TableName).Contains("_parent_uuid"))
                db.Execute("ALTER TABLE " +
                    SqliteDb.QuoteIdent(child.TableName) +
                    " ADD COLUMN \"_parent_uuid\" TEXT", null);
            db.Execute("INSERT INTO \"_title_links\" " +
                "(\"parent_uuid\", \"child_uuid\") VALUES (?, ?)",
                new string[] { parent.Uuid, child.Uuid });
        }

        private void EditLinks()
        {
            if (current == null)
            {
                MessageBox.Show("先にデータベースを選んでください。",
                    "関連付け", MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return;
            }
            List<DatabaseInfo> infos = LoadDatabaseInfos();
            DatabaseInfo childNow = GetLinkedChild(current);
            DatabaseInfo parentNow = GetLinkedParent(current);
            using (LinkDialog dialog = new LinkDialog(current, infos,
                childNow, parentNow))
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    SetLink(current, dialog.ChildDb);
                    SetLink(dialog.ParentDb, current);
                }
                catch (Exception ex)
                {
                    Logger.Write("Edit links failed: " + ex);
                    MessageBox.Show("関連付けに失敗しました。\n\n" +
                        ex.Message, "関連付け", MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                    return;
                }
                RefreshDatabases(current.Name);
            }
        }

        private void CreateDatabase()
        {
            using (NameColumnsDialog dialog = new NameColumnsDialog(true, "", "話数, 題名"))
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                if (FindDatabase(dialog.DatabaseName) != null)
                {
                    MessageBox.Show("同じ名前のデータベースがすでにあります。",
                        "pico Database", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                try
                {
                    db.Execute("BEGIN IMMEDIATE", null);
                    try
                    {
                        string tableName = MakeTableName(dialog.DatabaseName);
                        CreateTable(tableName, dialog.Columns);
                        string folderPath = TargetFolderPath();
                        db.Execute("INSERT INTO \"_title_databases\" " +
                            "(\"uuid\", \"name\", \"table_name\", \"created_at\", " +
                            "\"updated_at\", \"folder_path\", \"sort_order\", " +
                            "\"edited_at\", \"deleted\") " +
                            "VALUES (?, ?, ?, ?, ?, ?, ?, ?, 0)",
                            new string[] { Guid.NewGuid().ToString("D"),
                                dialog.DatabaseName, tableName,
                                NowText(), NowText(), folderPath,
                                NextDatabaseSortOrder(folderPath).ToString(
                                    CultureInfo.InvariantCulture), NowText() });
                        db.Execute("COMMIT", null);
                    }
                    catch
                    {
                        try { db.Execute("ROLLBACK", null); } catch { }
                        throw;
                    }
                }
                catch (Exception ex)
                {
                    Logger.Write("Create database failed: " + ex);
                    MessageBox.Show("作成に失敗しました。\n\n" + ex.Message,
                        "pico Database", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                RefreshDatabases(dialog.DatabaseName);
            }
        }

        private void RenameDatabase()
        {
            if (current == null) return;
            using (NameColumnsDialog dialog =
                new NameColumnsDialog(false, current.Name, ""))
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                string newName = dialog.DatabaseName;
                if (string.Equals(newName, current.Name, StringComparison.Ordinal)) return;
                DatabaseInfo other = FindDatabase(newName);
                if (other != null &&
                    !string.Equals(other.Name, current.Name, StringComparison.OrdinalIgnoreCase))
                {
                    MessageBox.Show("同じ名前のデータベースがすでにあります。",
                        "pico Database", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                try
                {
                    db.Execute("BEGIN IMMEDIATE", null);
                    try
                    {
                        string newTable = MakeTableName(newName);
                        db.Execute("ALTER TABLE " + SqliteDb.QuoteIdent(current.TableName) +
                            " RENAME TO " + SqliteDb.QuoteIdent(newTable), null);
                        db.Execute("UPDATE \"_title_databases\" SET \"name\" = ?, " +
                            "\"table_name\" = ?, \"updated_at\" = ? WHERE \"name\" = ? AND COALESCE(\"deleted\", 0) = 0",
                            new string[] { newName, newTable, NowText(), current.Name });
                        db.Execute("COMMIT", null);
                    }
                    catch
                    {
                        try { db.Execute("ROLLBACK", null); } catch { }
                        throw;
                    }
                }
                catch (Exception ex)
                {
                    Logger.Write("Rename failed: " + ex);
                    MessageBox.Show("名前の変更に失敗しました。\n\n" + ex.Message,
                        "pico Database", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                RefreshDatabases(newName);
            }
        }

        private void DeleteDatabase()
        {
            if (current == null) return;
            DialogResult answer = MessageBox.Show(
                "「" + current.Name + "」と、その " +
                current.Count.ToString("N0", CultureInfo.CurrentCulture) +
                "件のデータを削除します。削除の記録は最適化するまで保持されます。" +
                "よろしいですか。",
                "データベースの削除", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            if (answer != DialogResult.Yes) return;
            try
            {
                db.Execute("BEGIN IMMEDIATE", null);
                try
                {
                    // Keep the table and a deletion record until optimize,
                    // so merging another copy does not resurrect it.
                    db.Execute("UPDATE \"_title_databases\" " +
                        "SET \"deleted\" = 1, \"edited_at\" = ?, " +
                        "\"updated_at\" = ? WHERE \"name\" = ? " +
                        "AND COALESCE(\"deleted\", 0) = 0",
                        new string[] { NowText(), NowText(), current.Name });
                    db.Execute("COMMIT", null);
                }
                catch
                {
                    try { db.Execute("ROLLBACK", null); } catch { }
                    throw;
                }
            }
            catch (Exception ex)
            {
                Logger.Write("Delete database failed: " + ex);
                MessageBox.Show("削除に失敗しました。\n\n" + ex.Message,
                    "pico Database", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            current = null;
            RefreshDatabases(null);
        }

        private void AddColumn()
        {
            if (current == null) return;
            using (InputDialog dialog = new InputDialog("項目を追加",
                "「" + current.Name + "」へ追加する項目名", ""))
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                string name = dialog.Value.Trim();
                if (name.Length == 0) return;
                if (name == "_edited_at" || name == "_deleted" || name == "_uuid" ||
                    string.Equals(name, "rowid", StringComparison.OrdinalIgnoreCase))
                {
                    MessageBox.Show("その項目名は使えません。",
                        "項目を追加", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                foreach (string column in currentColumns)
                {
                    if (string.Equals(column, name,
                            StringComparison.OrdinalIgnoreCase))
                    {
                        MessageBox.Show("同じ項目がすでにあります。",
                            "項目を追加", MessageBoxButtons.OK,
                            MessageBoxIcon.Warning);
                        return;
                    }
                }
                try
                {
                    db.Execute("ALTER TABLE " +
                        SqliteDb.QuoteIdent(current.TableName) +
                        " ADD COLUMN " + SqliteDb.QuoteIdent(name) + " TEXT",
                        null);
                }
                catch (Exception ex)
                {
                    Logger.Write("Add column failed: " + ex);
                    MessageBox.Show("追加に失敗しました。\n\n" + ex.Message,
                        "項目を追加", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                RefreshDatabases(current.Name);
            }
        }

        private void OptimizeDatabase()
        {
            long deleted = 0;
            foreach (DatabaseInfo info in LoadDatabaseInfos())
            {
                EnsureRecordColumns(info.TableName);
                string value = db.QuerySingle("SELECT COUNT(*) FROM " +
                    SqliteDb.QuoteIdent(info.TableName) +
                    " WHERE COALESCE(\"_deleted\", 0) <> 0", null);
                long count;
                long.TryParse(value, out count);
                deleted += count;
            }
            long deletedDatabases = 0, deletedFolders = 0;
            long.TryParse(db.QuerySingle(
                "SELECT COUNT(*) FROM \"_title_databases\" " +
                "WHERE COALESCE(\"deleted\", 0) <> 0", null),
                out deletedDatabases);
            long.TryParse(db.QuerySingle(
                "SELECT COUNT(*) FROM \"_title_folders\" " +
                "WHERE COALESCE(\"deleted\", 0) <> 0", null),
                out deletedFolders);
            DialogResult answer = MessageBox.Show(
                "削除済みのレコード " +
                deleted.ToString("N0", CultureInfo.CurrentCulture) +
                "件、削除済みのデータベース " +
                deletedDatabases.ToString("N0", CultureInfo.CurrentCulture) +
                "件、削除済みのフォルダ " +
                deletedFolders.ToString("N0", CultureInfo.CurrentCulture) +
                "件を完全に消し、データベースファイルを最適化します。" +
                "元に戻せません。複数端末のコピーを統合する予定がある場合は、" +
                "削除の記録が消えるため実行しないでください。よろしいですか。",
                "最適化", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            if (answer != DialogResult.Yes) return;
            try
            {
                foreach (DatabaseInfo info in LoadDatabaseInfos())
                {
                    db.Execute("DELETE FROM " +
                        SqliteDb.QuoteIdent(info.TableName) +
                        " WHERE COALESCE(\"_deleted\", 0) <> 0", null);
                }
                List<string[]> tombstoneTables = db.Query(
                    "SELECT \"table_name\" FROM \"_title_databases\" " +
                    "WHERE COALESCE(\"deleted\", 0) <> 0", null);
                foreach (string[] tombstoneTable in tombstoneTables)
                {
                    db.Execute("DROP TABLE IF EXISTS " +
                        SqliteDb.QuoteIdent(tombstoneTable[0]), null);
                }
                db.Execute("DELETE FROM \"_title_databases\" " +
                    "WHERE COALESCE(\"deleted\", 0) <> 0", null);
                db.Execute("DELETE FROM \"_title_folders\" " +
                    "WHERE COALESCE(\"deleted\", 0) <> 0", null);
                db.Execute("VACUUM", null);
            }
            catch (Exception ex)
            {
                Logger.Write("Optimize failed: " + ex);
                MessageBox.Show("最適化に失敗しました。\n\n" + ex.Message,
                    "最適化", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            RefreshDatabases(current != null ? current.Name : null);
            MessageBox.Show("最適化しました。", "最適化",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void AddRow()
        {
            if (current == null) return;
            string[] empty = new string[currentColumns.Count];
            for (int i = 0; i < empty.Length; i++) empty[i] = "";
            using (EditRowDialog dialog = new EditRowDialog(currentColumns, empty, true))
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    InsertRows(current.TableName, currentColumns,
                        new List<string[]> { dialog.Values }, null);
                    TouchCurrent();
                }
                catch (Exception ex)
                {
                    Logger.Write("Add row failed: " + ex);
                    MessageBox.Show("追加に失敗しました。\n\n" + ex.Message,
                        "pico Database", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                RefreshDatabases(current.Name);
            }
        }

        private void EditRow()
        {
            RowData row = SelectedRow();
            if (row == null) return;
            List<string> columns = row.Columns ?? currentColumns;
            string tableName = row.TableName ??
                (current != null ? current.TableName : null);
            if (tableName == null) return;
            using (EditRowDialog dialog =
                new EditRowDialog(columns, row.Values, false))
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                StringBuilder sql = new StringBuilder();
                sql.Append("UPDATE ").Append(SqliteDb.QuoteIdent(tableName))
                   .Append(" SET ");
                List<string> parameters = new List<string>();
                for (int i = 0; i < columns.Count; i++)
                {
                    if (i > 0) sql.Append(", ");
                    sql.Append(SqliteDb.QuoteIdent(columns[i])).Append(" = ?");
                    parameters.Add(dialog.Values[i]);
                }
                if (columns.Count > 0) sql.Append(", ");
                sql.Append("\"_edited_at\" = ?");
                parameters.Add(NowText());
                sql.Append(" WHERE rowid = ?");
                parameters.Add(row.Id.ToString(CultureInfo.InvariantCulture));
                try
                {
                    db.Execute(sql.ToString(), parameters.ToArray());
                    TouchCurrent();
                }
                catch (Exception ex)
                {
                    Logger.Write("Edit row failed: " + ex);
                    MessageBox.Show("保存に失敗しました。\n\n" + ex.Message,
                        "pico Database", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                RefreshDatabases(current != null ? current.Name : row.DatabaseName);
            }
        }

        private void DeleteRow()
        {
            List<RowData> rows = SelectedRowDatas();
            if (rows.Count == 0)
            {
                RowData single = SelectedRow();
                if (single != null) rows.Add(single);
            }
            if (rows.Count == 0) return;
            string message = rows.Count == 1
                ? "選択した行を削除します。最適化するまでは保持されます。" +
                    "よろしいですか。\n\n" +
                    string.Join(" / ", rows[0].Values)
                : "選択した" + rows.Count.ToString(
                    CultureInfo.InvariantCulture) +
                    "行を削除します。最適化するまでは保持されます。" +
                    "よろしいですか。";
            DialogResult answer = MessageBox.Show(message,
                "行の削除", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (answer != DialogResult.Yes) return;
            try
            {
                foreach (RowData row in rows)
                {
                    string tableName = row.TableName ??
                        (current != null ? current.TableName : null);
                    if (tableName == null) continue;
                    db.Execute("UPDATE " + SqliteDb.QuoteIdent(tableName) +
                        " SET \"_deleted\" = 1, \"_edited_at\" = ? WHERE rowid = ?",
                        new string[] { NowText(),
                            row.Id.ToString(CultureInfo.InvariantCulture) });
                }
                TouchCurrent();
            }
            catch (Exception ex)
            {
                Logger.Write("Delete row failed: " + ex);
                MessageBox.Show("削除に失敗しました。\n\n" + ex.Message,
                    "pico Database", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            RefreshDatabases(current != null ? current.Name
                : rows[0].DatabaseName);
        }

        private void TouchCurrent()
        {
            if (current == null) return;
            db.Execute("UPDATE \"_title_databases\" SET \"updated_at\" = ? WHERE \"name\" = ? AND COALESCE(\"deleted\", 0) = 0",
                new string[] { NowText(), current.Name });
        }

        private void ExportCsv()
        {
            if (current == null && !CrossSearchEnabled()) return;
            using (SaveFileDialog dialog = new SaveFileDialog())
            {
                dialog.Title = "表示中の内容をCSVに書き出します";
                dialog.Filter = "CSVファイル (*.csv)|*.csv";
                dialog.FileName = SanitizeFileName(current != null ? current.Name : "横断検索") + ".csv";
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    StringBuilder sb = new StringBuilder();
                    sb.Append(CsvLine(displayedColumns.ToArray())).Append("\r\n");
                    foreach (RowData row in displayedRows)
                    {
                        string[] cells = new string[displayedColumns.Count];
                        for (int i = 0; i < displayedColumns.Count; i++)
                            cells[i] = DisplayValue(row, displayedColumns[i]);
                        sb.Append(CsvLine(cells)).Append("\r\n");
                    }
                    File.WriteAllText(dialog.FileName, sb.ToString(),
                        new UTF8Encoding(true));
                    MessageBox.Show("書き出しました。\n" + dialog.FileName,
                        "CSV書き出し", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    Logger.Write("Export failed: " + ex);
                    MessageBox.Show("書き出しに失敗しました。\n\n" + ex.Message,
                        "pico Database", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private static string CsvLine(string[] values)
        {
            List<string> escaped = new List<string>();
            foreach (string value in values)
            {
                string v = value ?? "";
                if (v.IndexOfAny(new char[] { ',', '"', '\r', '\n' }) >= 0)
                    v = "\"" + v.Replace("\"", "\"\"") + "\"";
                escaped.Add(v);
            }
            return string.Join(",", escaped.ToArray());
        }

        private static string SanitizeFileName(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
                name = name.Replace(c, '_');
            return name.Trim().Length == 0 ? "pico-database" : name.Trim();
        }

        private void ShowHelp()
        {
            MessageBox.Show(
                "取り込みファイルの形式\n" +
                "1行目: データベース名\n" +
                "2行目: 項目名 (話数、題名など)\n" +
                "3行目以降: データ\n\n" +
                "取り込むときに、1行目をデータベース名にするか、" +
                "2行目を項目名にするかを確認します。" +
                "同じ名前のデータベースがある場合は、追記か置き換えかを確認します。\n\n" +
                "「関連付け」でデータベース同士を結び付けると、" +
                "親の行をダブルクリックしたときに子のデータベースが" +
                "その行で絞り込まれて表示されます。絞り込み中に行を" +
                "追加すると、その行に自動で結び付きます。\n\n" +
                "左側ではフォルダを5階層まで作ってデータベースを分けられます。" +
                "ドラッグや「フォルダへ移動」で移動し、「上へ」「下へ」で" +
                "表示順を変えられます。「複数選択」にチェックすると、" +
                "チェックしたものをまとめて移動・並べ替えできます" +
                " (Shiftクリックで範囲選択)。「まとめて並べ替え」では" +
                "名前順や放送日順にもできます。フォルダを選んだ状態で" +
                "取り込むと、そのフォルダに入ります。\n\n" +
                "「フォルダごと取り込む」では、選んだフォルダとサブフォルダが" +
                "アプリ内のフォルダになり、確認は最初に1回だけです。\n\n" +
                "検索は空白区切りで複数語のAND検索になります。" +
                "「横断検索」で全データベースや指定したデータベースを" +
                "まとめて検索でき、「正規表現」で正規表現検索もできます。" +
                "列見出しの並べ替えは自然順です (2の次が10など)。\n\n" +
                "各レコードの編集日時は自動で保存され、「編集日時を表示」で" +
                "見られます。削除したレコードは「最適化」するまで保持されます。\n\n" +
                "列見出しのクリックで並べ替え、行のダブルクリックで編集できます。" +
                "Shift+クリックやShift+上下で間の行をまとめて選択、" +
                "Ctrl+クリックやCtrl+上下とスペースで複数行選択、" +
                "Alt+クリックやAlt+上下左右で矩形選択ができます。" +
                "選択範囲はDeleteでまとめて削除、Ctrl+Cでコピーできます。\n\n" +
                "データは pico-database.sqlite3 に保存されます。" +
                "バックアップは、アプリを閉じてこのファイルをコピーしてください。",
                "使い方", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }

    internal sealed class SortOrderDialog : Form
    {
        private readonly ListBox listBox;
        public List<SortItem> Items
        {
            get
            {
                List<SortItem> items = new List<SortItem>();
                foreach (object item in listBox.Items)
                    items.Add((SortItem)item);
                return items;
            }
        }

        public SortOrderDialog(string folderLabel, List<SortItem> items)
        {
            Text = "まとめて並べ替え: " + folderLabel;
            Width = 520;
            Height = 520;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            Font = new Font("Yu Gothic UI", 9.5f);

            Label caption = new Label();
            caption.Text = "複数選んでまとめて動かせます。" +
                "フォルダはフォルダ同士、データベースはデータベース同士の" +
                "順序として保存されます。";
            caption.Dock = DockStyle.Top;
            caption.Height = 40;
            caption.Padding = new Padding(10, 8, 10, 0);
            Controls.Add(caption);

            listBox = new ListBox();
            listBox.Dock = DockStyle.Fill;
            listBox.SelectionMode = SelectionMode.MultiExtended;
            foreach (SortItem item in items) listBox.Items.Add(item);
            Controls.Add(listBox);

            FlowLayoutPanel tools = new FlowLayoutPanel();
            tools.Dock = DockStyle.Bottom;
            tools.Padding = new Padding(6);
            tools.WrapContents = true;
            tools.Controls.Add(MakeToolButton("上へ", delegate { MoveItems(-1); }));
            tools.Controls.Add(MakeToolButton("下へ", delegate { MoveItems(1); }));
            tools.Controls.Add(MakeToolButton("先頭へ", delegate { MoveTo(true); }));
            tools.Controls.Add(MakeToolButton("末尾へ", delegate { MoveTo(false); }));
            tools.Controls.Add(MakeToolButton("名前順", delegate { SortBy(false); }));
            tools.Controls.Add(MakeToolButton("放送日順", delegate { SortBy(true); }));
            Controls.Add(tools);

            FlowLayoutPanel buttons = new FlowLayoutPanel();
            buttons.Dock = DockStyle.Bottom;
            buttons.FlowDirection = FlowDirection.RightToLeft;
            buttons.Padding = new Padding(6);
            Button ok = new Button();
            ok.Text = "この順序にする";
            ok.AutoSize = true;
            ok.DialogResult = DialogResult.OK;
            Button cancel = new Button();
            cancel.Text = "キャンセル";
            cancel.DialogResult = DialogResult.Cancel;
            buttons.Controls.Add(ok);
            buttons.Controls.Add(cancel);
            Controls.Add(buttons);
            listBox.BringToFront();
            AcceptButton = ok;
            CancelButton = cancel;
        }

        private Button MakeToolButton(string text, EventHandler handler)
        {
            Button button = new Button();
            button.Text = text;
            button.AutoSize = true;
            button.Margin = new Padding(3);
            button.Click += handler;
            return button;
        }

        private List<int> SelectedIndexes()
        {
            List<int> indexes = new List<int>();
            foreach (int index in listBox.SelectedIndices) indexes.Add(index);
            indexes.Sort();
            return indexes;
        }

        private void Reselect(List<SortItem> selected)
        {
            listBox.ClearSelected();
            for (int i = 0; i < listBox.Items.Count; i++)
            {
                if (selected.Contains((SortItem)listBox.Items[i]))
                    listBox.SetSelected(i, true);
            }
        }

        private void MoveItems(int delta)
        {
            List<int> indexes = SelectedIndexes();
            if (indexes.Count == 0) return;
            List<SortItem> selected = new List<SortItem>();
            foreach (int index in indexes)
                selected.Add((SortItem)listBox.Items[index]);
            if (delta < 0)
            {
                foreach (int index in indexes)
                {
                    if (index > 0 && !indexes.Contains(index - 1))
                    {
                        object swap = listBox.Items[index - 1];
                        listBox.Items[index - 1] = listBox.Items[index];
                        listBox.Items[index] = swap;
                    }
                }
            }
            else
            {
                for (int i = indexes.Count - 1; i >= 0; i--)
                {
                    int index = indexes[i];
                    if (index < listBox.Items.Count - 1 &&
                        !indexes.Contains(index + 1))
                    {
                        object swap = listBox.Items[index + 1];
                        listBox.Items[index + 1] = listBox.Items[index];
                        listBox.Items[index] = swap;
                    }
                }
            }
            Reselect(selected);
        }

        private void MoveTo(bool top)
        {
            List<int> indexes = SelectedIndexes();
            if (indexes.Count == 0) return;
            List<SortItem> selected = new List<SortItem>();
            List<SortItem> rest = new List<SortItem>();
            for (int i = 0; i < listBox.Items.Count; i++)
            {
                if (indexes.Contains(i))
                    selected.Add((SortItem)listBox.Items[i]);
                else
                    rest.Add((SortItem)listBox.Items[i]);
            }
            listBox.Items.Clear();
            List<SortItem> ordered = top
                ? new List<SortItem>(selected) : new List<SortItem>(rest);
            ordered.AddRange(top ? rest : selected);
            foreach (SortItem item in ordered) listBox.Items.Add(item);
            Reselect(selected);
        }

        private void SortBy(bool byDate)
        {
            List<SortItem> folders = new List<SortItem>();
            List<SortItem> databases = new List<SortItem>();
            foreach (object obj in listBox.Items)
            {
                SortItem item = (SortItem)obj;
                if (item.FolderPath != null) folders.Add(item);
                else databases.Add(item);
            }
            Comparison<SortItem> compare = delegate(SortItem a, SortItem b)
            {
                if (byDate)
                {
                    bool aEmpty = a.EarliestDate.Length == 0;
                    bool bEmpty = b.EarliestDate.Length == 0;
                    if (aEmpty != bEmpty) return aEmpty ? 1 : -1;
                    int byEarliest = MainForm.CompareNatural(
                        a.EarliestDate, b.EarliestDate);
                    if (byEarliest != 0) return byEarliest;
                }
                return MainForm.CompareNatural(a.Name, b.Name);
            };
            folders.Sort(compare);
            databases.Sort(compare);
            listBox.Items.Clear();
            foreach (SortItem item in folders) listBox.Items.Add(item);
            foreach (SortItem item in databases) listBox.Items.Add(item);
        }
    }

    internal sealed class BulkImportDialog : Form
    {
        private readonly CheckBox firstLineCheck;
        private readonly CheckBox headerCheck;
        private readonly RadioButton skipRadio;
        private readonly RadioButton appendRadio;
        private readonly RadioButton replaceRadio;
        public bool UseFirstLineAsName { get { return firstLineCheck.Checked; } }
        public bool UseHeader { get { return headerCheck.Checked; } }
        // 0=skip, 1=append, 2=replace
        public int DuplicatePolicy
        {
            get { return appendRadio.Checked ? 1 : replaceRadio.Checked ? 2 : 0; }
        }

        public BulkImportDialog(int fileCount, string folderPath)
        {
            Text = "フォルダごと取り込む";
            Width = 460;
            Height = 340;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            Font = new Font("Yu Gothic UI", 9.5f);

            Label summary = new Label();
            summary.Text = fileCount.ToString(CultureInfo.InvariantCulture) +
                "ファイルを「" + folderPath + "」へ取り込みます。";
            summary.Dock = DockStyle.Top;
            summary.Height = 44;
            summary.Padding = new Padding(12, 10, 12, 0);
            Controls.Add(summary);

            FlowLayoutPanel panel = new FlowLayoutPanel();
            panel.Dock = DockStyle.Fill;
            panel.FlowDirection = FlowDirection.TopDown;
            panel.Padding = new Padding(12, 4, 12, 4);
            firstLineCheck = new CheckBox();
            firstLineCheck.Text = "1行目をデータベース名にする";
            firstLineCheck.Checked = true;
            firstLineCheck.AutoSize = true;
            panel.Controls.Add(firstLineCheck);
            headerCheck = new CheckBox();
            headerCheck.Text = "2行目を項目名にする";
            headerCheck.Checked = true;
            headerCheck.AutoSize = true;
            panel.Controls.Add(headerCheck);
            Label duplicateLabel = new Label();
            duplicateLabel.Text = "同じ名前のデータベースがある場合";
            duplicateLabel.AutoSize = true;
            duplicateLabel.Margin = new Padding(0, 10, 0, 2);
            panel.Controls.Add(duplicateLabel);
            skipRadio = new RadioButton();
            skipRadio.Text = "スキップする";
            skipRadio.Checked = true;
            skipRadio.AutoSize = true;
            panel.Controls.Add(skipRadio);
            appendRadio = new RadioButton();
            appendRadio.Text = "追記する";
            appendRadio.AutoSize = true;
            panel.Controls.Add(appendRadio);
            replaceRadio = new RadioButton();
            replaceRadio.Text = "置き換える";
            replaceRadio.AutoSize = true;
            panel.Controls.Add(replaceRadio);
            Controls.Add(panel);
            panel.BringToFront();

            FlowLayoutPanel buttons = new FlowLayoutPanel();
            buttons.Dock = DockStyle.Bottom;
            buttons.FlowDirection = FlowDirection.RightToLeft;
            buttons.Padding = new Padding(6);
            Button ok = new Button();
            ok.Text = "取り込む";
            ok.DialogResult = DialogResult.OK;
            Button cancel = new Button();
            cancel.Text = "キャンセル";
            cancel.DialogResult = DialogResult.Cancel;
            buttons.Controls.Add(ok);
            buttons.Controls.Add(cancel);
            Controls.Add(buttons);
            AcceptButton = ok;
            CancelButton = cancel;
        }
    }

    internal sealed class CrossTargetDialog : Form
    {
        private readonly TreeView tree;
        private readonly List<string> allNames = new List<string>();
        private bool updating;

        public HashSet<string> SelectedNames
        {
            get
            {
                HashSet<string> selected = new HashSet<string>();
                CollectChecked(tree.Nodes, selected);
                return selected.Count == allNames.Count ? null : selected;
            }
        }

        private static void CollectChecked(TreeNodeCollection nodes,
            HashSet<string> selected)
        {
            foreach (TreeNode node in nodes)
            {
                DatabaseInfo info = node.Tag as DatabaseInfo;
                if (info != null && node.Checked) selected.Add(info.Name);
                CollectChecked(node.Nodes, selected);
            }
        }

        public CrossTargetDialog(List<DatabaseInfo> infos,
            List<FolderInfo> folders, HashSet<string> currentSelection)
        {
            Text = "横断検索の対象";
            Width = 460;
            Height = 520;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            Font = new Font("Yu Gothic UI", 9.5f);

            tree = new TreeView();
            tree.Dock = DockStyle.Fill;
            tree.CheckBoxes = true;
            tree.AfterCheck += delegate(object sender, TreeViewEventArgs e)
            {
                if (updating) return;
                updating = true;
                SetCheckedRecursive(e.Node, e.Node.Checked);
                updating = false;
            };
            Dictionary<string, TreeNode> folderNodes =
                new Dictionary<string, TreeNode>();
            folders.Sort(delegate(FolderInfo a, FolderInfo b)
            {
                return a.Path.Split('/').Length.CompareTo(
                    b.Path.Split('/').Length);
            });
            foreach (FolderInfo folder in folders)
            {
                string name = folder.Path;
                int slash = name.LastIndexOf('/');
                if (slash >= 0) name = name.Substring(slash + 1);
                TreeNode node = new TreeNode(name);
                node.Tag = folder;
                string parent = slash >= 0
                    ? folder.Path.Substring(0, slash) : "";
                TreeNode parentNode;
                if (parent.Length > 0 &&
                    folderNodes.TryGetValue(parent, out parentNode))
                    parentNode.Nodes.Add(node);
                else
                    tree.Nodes.Add(node);
                folderNodes[folder.Path] = node;
            }
            foreach (DatabaseInfo info in infos)
            {
                allNames.Add(info.Name);
                TreeNode node = new TreeNode(info.Name);
                node.Tag = info;
                node.Checked = currentSelection == null ||
                    currentSelection.Contains(info.Name);
                TreeNode parentNode;
                if (!string.IsNullOrEmpty(info.FolderPath) &&
                    folderNodes.TryGetValue(info.FolderPath, out parentNode))
                    parentNode.Nodes.Add(node);
                else
                    tree.Nodes.Add(node);
            }
            tree.ExpandAll();
            Controls.Add(tree);

            FlowLayoutPanel buttons = new FlowLayoutPanel();
            buttons.Dock = DockStyle.Bottom;
            buttons.FlowDirection = FlowDirection.RightToLeft;
            buttons.Padding = new Padding(6);
            buttons.AutoSize = true;
            Button ok = new Button();
            ok.Text = "OK";
            ok.DialogResult = DialogResult.OK;
            Button cancel = new Button();
            cancel.Text = "キャンセル";
            cancel.DialogResult = DialogResult.Cancel;
            Button all = new Button();
            all.Text = "すべて選ぶ";
            all.AutoSize = true;
            all.Click += delegate { SetAllChecked(true); };
            Button none = new Button();
            none.Text = "すべて外す";
            none.AutoSize = true;
            none.Click += delegate { SetAllChecked(false); };
            buttons.Controls.Add(ok);
            buttons.Controls.Add(cancel);
            buttons.Controls.Add(all);
            buttons.Controls.Add(none);
            Controls.Add(buttons);
            tree.BringToFront();
            AcceptButton = ok;
            CancelButton = cancel;
        }

        private void SetAllChecked(bool value)
        {
            updating = true;
            foreach (TreeNode node in tree.Nodes)
            {
                node.Checked = value;
                SetCheckedRecursive(node, value);
            }
            updating = false;
        }

        private static void SetCheckedRecursive(TreeNode node, bool value)
        {
            foreach (TreeNode child in node.Nodes)
            {
                child.Checked = value;
                SetCheckedRecursive(child, value);
            }
        }
    }

    internal sealed class LinkDialog : Form
    {
        private readonly ComboBox childCombo;
        private readonly ComboBox parentCombo;
        private readonly List<DatabaseInfo> others;

        public DatabaseInfo ChildDb
        {
            get
            {
                return childCombo.SelectedIndex <= 0
                    ? null : others[childCombo.SelectedIndex - 1];
            }
        }

        public DatabaseInfo ParentDb
        {
            get
            {
                return parentCombo.SelectedIndex <= 0
                    ? null : others[parentCombo.SelectedIndex - 1];
            }
        }

        public LinkDialog(DatabaseInfo current, List<DatabaseInfo> infos,
            DatabaseInfo childNow, DatabaseInfo parentNow)
        {
            others = new List<DatabaseInfo>();
            foreach (DatabaseInfo info in infos)
            {
                if (!string.Equals(info.Name, current.Name,
                        StringComparison.OrdinalIgnoreCase))
                    others.Add(info);
            }
            Text = "関連付け: " + current.Name;
            Width = 460;
            Height = 240;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            Font = new Font("Yu Gothic UI", 9.5f);

            Label childLabel = new Label();
            childLabel.Text = "行をダブルクリックしたときに開く子データベース";
            childLabel.SetBounds(14, 14, 420, 22);
            Controls.Add(childLabel);
            childCombo = MakeCombo(others, childNow);
            childCombo.SetBounds(14, 40, 420, 26);
            Controls.Add(childCombo);

            Label parentLabel = new Label();
            parentLabel.Text = "このデータベースの親データベース";
            parentLabel.SetBounds(14, 80, 420, 22);
            Controls.Add(parentLabel);
            parentCombo = MakeCombo(others, parentNow);
            parentCombo.SetBounds(14, 106, 420, 26);
            Controls.Add(parentCombo);

            FlowLayoutPanel buttons = new FlowLayoutPanel();
            buttons.Dock = DockStyle.Bottom;
            buttons.FlowDirection = FlowDirection.RightToLeft;
            buttons.Padding = new Padding(6);
            Button ok = new Button();
            ok.Text = "OK";
            ok.DialogResult = DialogResult.OK;
            Button cancel = new Button();
            cancel.Text = "キャンセル";
            cancel.DialogResult = DialogResult.Cancel;
            buttons.Controls.Add(ok);
            buttons.Controls.Add(cancel);
            Controls.Add(buttons);
            AcceptButton = ok;
            CancelButton = cancel;
        }

        private static ComboBox MakeCombo(List<DatabaseInfo> others,
            DatabaseInfo selected)
        {
            ComboBox combo = new ComboBox();
            combo.DropDownStyle = ComboBoxStyle.DropDownList;
            combo.Items.Add("(なし)");
            int index = 0;
            for (int i = 0; i < others.Count; i++)
            {
                combo.Items.Add(others[i].Name);
                if (selected != null && string.Equals(others[i].Name,
                        selected.Name, StringComparison.OrdinalIgnoreCase))
                    index = i + 1;
            }
            combo.SelectedIndex = index;
            return combo;
        }
    }

    internal sealed class InputDialog : Form
    {
        private readonly TextBox inputBox;
        public string Value { get { return inputBox.Text; } }

        public InputDialog(string title, string label, string initial)
        {
            Text = title;
            Width = 420;
            Height = 170;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            Font = new Font("Yu Gothic UI", 9.5f);

            Label caption = new Label();
            caption.Text = label;
            caption.Dock = DockStyle.Top;
            caption.Height = 28;
            caption.Padding = new Padding(10, 8, 10, 0);
            Controls.Add(caption);

            inputBox = new TextBox();
            inputBox.Text = initial ?? "";
            inputBox.Dock = DockStyle.Top;
            inputBox.Margin = new Padding(10);
            Controls.Add(inputBox);
            inputBox.BringToFront();

            FlowLayoutPanel buttons = new FlowLayoutPanel();
            buttons.Dock = DockStyle.Bottom;
            buttons.FlowDirection = FlowDirection.RightToLeft;
            buttons.Padding = new Padding(6);
            Button ok = new Button();
            ok.Text = "OK";
            ok.DialogResult = DialogResult.OK;
            Button cancel = new Button();
            cancel.Text = "キャンセル";
            cancel.DialogResult = DialogResult.Cancel;
            buttons.Controls.Add(ok);
            buttons.Controls.Add(cancel);
            Controls.Add(buttons);
            AcceptButton = ok;
            CancelButton = cancel;
            Shown += delegate { inputBox.Focus(); inputBox.SelectAll(); };
        }
    }

    internal sealed class FolderPickerDialog : Form
    {
        private readonly ListBox listBox;
        private readonly List<string> paths;
        public string SelectedPath
        {
            get
            {
                int index = listBox.SelectedIndex;
                return index <= 0 ? "" : paths[index - 1];
            }
        }

        public FolderPickerDialog(List<string> folderPaths, string currentPath)
        {
            paths = folderPaths;
            Text = "フォルダへ移動";
            Width = 440;
            Height = 420;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            Font = new Font("Yu Gothic UI", 9.5f);

            listBox = new ListBox();
            listBox.Dock = DockStyle.Fill;
            listBox.Items.Add("(一番上)");
            foreach (string path in paths)
            {
                int depth = path.Split('/').Length;
                listBox.Items.Add(new string(' ', (depth - 1) * 2) + path);
            }
            int selected = paths.IndexOf(currentPath ?? "");
            listBox.SelectedIndex = selected >= 0 ? selected + 1 : 0;
            listBox.DoubleClick += delegate
            {
                DialogResult = DialogResult.OK;
                Close();
            };
            Controls.Add(listBox);

            FlowLayoutPanel buttons = new FlowLayoutPanel();
            buttons.Dock = DockStyle.Bottom;
            buttons.FlowDirection = FlowDirection.RightToLeft;
            buttons.Padding = new Padding(6);
            Button ok = new Button();
            ok.Text = "移動";
            ok.DialogResult = DialogResult.OK;
            Button cancel = new Button();
            cancel.Text = "キャンセル";
            cancel.DialogResult = DialogResult.Cancel;
            buttons.Controls.Add(ok);
            buttons.Controls.Add(cancel);
            Controls.Add(buttons);
            listBox.BringToFront();
            AcceptButton = ok;
            CancelButton = cancel;
        }
    }

    internal sealed class ImportDialog : Form
    {
        private readonly string text;
        private CheckBox useFirstLineCheck;
        private TextBox nameBox;
        private CheckBox useHeaderCheck;
        private ComboBox delimiterCombo;
        private DataGridView preview;
        private Label infoLabel;
        private Button okButton;

        public ImportData ResultData { get; private set; }

        public ImportDialog(string text, string sourceName, string suggestedName)
        {
            this.text = text;
            Text = "取り込みの確認";
            Width = 780;
            Height = 580;
            MinimumSize = new Size(620, 460);
            StartPosition = FormStartPosition.CenterParent;
            Font = new Font("Yu Gothic UI", 9.5f);
            ShowInTaskbar = false;

            TableLayoutPanel layout = new TableLayoutPanel();
            layout.Dock = DockStyle.Fill;
            layout.ColumnCount = 1;
            layout.RowCount = 4;
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 28));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 118));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
            layout.Padding = new Padding(10);
            Controls.Add(layout);

            Label sourceLabel = new Label();
            sourceLabel.Text = "取り込み元: " + sourceName;
            sourceLabel.Dock = DockStyle.Fill;
            layout.Controls.Add(sourceLabel, 0, 0);

            TableLayoutPanel options = new TableLayoutPanel();
            options.Dock = DockStyle.Fill;
            options.ColumnCount = 2;
            options.RowCount = 3;
            options.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 55));
            options.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 45));
            layout.Controls.Add(options, 0, 1);

            useFirstLineCheck = new CheckBox();
            useFirstLineCheck.Text = "1行目をデータベース名にする";
            useFirstLineCheck.Checked = true;
            useFirstLineCheck.AutoSize = true;
            useFirstLineCheck.CheckedChanged += delegate { UpdatePreview(); };
            options.Controls.Add(useFirstLineCheck, 0, 0);

            nameBox = new TextBox();
            nameBox.Dock = DockStyle.Fill;
            nameBox.Text = suggestedName ?? "";
            nameBox.TextChanged += delegate { UpdatePreview(); };
            options.Controls.Add(nameBox, 1, 0);

            useHeaderCheck = new CheckBox();
            useHeaderCheck.Text = "2行目を項目名にする";
            useHeaderCheck.Checked = true;
            useHeaderCheck.AutoSize = true;
            useHeaderCheck.CheckedChanged += delegate { UpdatePreview(); };
            options.Controls.Add(useHeaderCheck, 0, 1);

            Label headerNote = new Label();
            headerNote.Text = "外すと2行目もデータとして取り込みます";
            headerNote.AutoSize = true;
            options.Controls.Add(headerNote, 1, 1);

            Label delimiterLabel = new Label();
            delimiterLabel.Text = "区切り文字";
            delimiterLabel.AutoSize = true;
            options.Controls.Add(delimiterLabel, 0, 2);

            delimiterCombo = new ComboBox();
            delimiterCombo.Dock = DockStyle.Fill;
            delimiterCombo.DropDownStyle = ComboBoxStyle.DropDownList;
            delimiterCombo.Items.AddRange(new object[]
            {
                "自動判定", "タブ", "カンマ", "セミコロン",
                "空白 (最初の空白で分割)", "区切らない"
            });
            delimiterCombo.SelectedIndex = 0;
            delimiterCombo.SelectedIndexChanged += delegate { UpdatePreview(); };
            options.Controls.Add(delimiterCombo, 1, 2);

            preview = new DataGridView();
            preview.Dock = DockStyle.Fill;
            preview.ReadOnly = true;
            preview.AllowUserToAddRows = false;
            preview.AllowUserToDeleteRows = false;
            preview.RowHeadersVisible = false;
            preview.AutoGenerateColumns = false;
            layout.Controls.Add(preview, 0, 2);

            FlowLayoutPanel bottom = new FlowLayoutPanel();
            bottom.Dock = DockStyle.Fill;
            bottom.FlowDirection = FlowDirection.RightToLeft;
            infoLabel = new Label();
            infoLabel.AutoSize = true;
            infoLabel.Margin = new Padding(3, 9, 12, 3);
            okButton = new Button();
            okButton.Text = "取り込む";
            okButton.Width = 110;
            okButton.Height = 32;
            okButton.Click += OnOk;
            Button cancelButton = new Button();
            cancelButton.Text = "中止";
            cancelButton.Width = 90;
            cancelButton.Height = 32;
            cancelButton.DialogResult = DialogResult.Cancel;
            bottom.Controls.Add(okButton);
            bottom.Controls.Add(cancelButton);
            bottom.Controls.Add(infoLabel);
            layout.Controls.Add(bottom, 0, 3);
            CancelButton = cancelButton;

            UpdatePreview();
        }

        private void UpdatePreview()
        {
            nameBox.Enabled = !useFirstLineCheck.Checked;
            preview.Columns.Clear();
            preview.Rows.Clear();
            try
            {
                ImportData data = TextImportParser.Parse(text,
                    useFirstLineCheck.Checked, nameBox.Text,
                    useHeaderCheck.Checked, delimiterCombo.SelectedIndex);
                ResultData = data;
                foreach (string column in data.Columns)
                {
                    DataGridViewTextBoxColumn col = new DataGridViewTextBoxColumn();
                    col.HeaderText = column;
                    col.Width = 150;
                    col.SortMode = DataGridViewColumnSortMode.NotSortable;
                    preview.Columns.Add(col);
                }
                int shown = 0;
                foreach (string[] row in data.Rows)
                {
                    if (shown >= 10) break;
                    preview.Rows.Add(row);
                    shown++;
                }
                infoLabel.ForeColor = SystemColors.ControlText;
                infoLabel.Text = "「" + data.Name + "」へ " +
                    data.Rows.Count.ToString("N0", CultureInfo.CurrentCulture) + "件" +
                    (data.SkippedEmptyLines > 0
                        ? " (空行" + data.SkippedEmptyLines + "行を除外)" : "");
                okButton.Enabled = true;
            }
            catch (Exception ex)
            {
                ResultData = null;
                infoLabel.ForeColor = Color.DarkRed;
                infoLabel.Text = ex.Message;
                okButton.Enabled = false;
            }
        }

        private void OnOk(object sender, EventArgs e)
        {
            UpdatePreview();
            if (ResultData == null) return;
            DialogResult = DialogResult.OK;
            Close();
        }
    }

    internal sealed class PasteDialog : Form
    {
        private TextBox textBox;
        public string TextValue { get { return textBox.Text; } }

        public PasteDialog()
        {
            Text = "貼り付けて取り込む";
            Width = 720;
            Height = 520;
            StartPosition = FormStartPosition.CenterParent;
            Font = new Font("Yu Gothic UI", 9.5f);
            ShowInTaskbar = false;

            Label label = new Label();
            label.Text = "1行目にデータベース名、2行目に項目名、3行目以降にデータを貼り付けてください。";
            label.Dock = DockStyle.Top;
            label.Height = 28;
            label.Padding = new Padding(8, 6, 8, 0);
            Controls.Add(label);

            textBox = new TextBox();
            textBox.Multiline = true;
            textBox.ScrollBars = ScrollBars.Both;
            textBox.AcceptsReturn = true;
            textBox.AcceptsTab = true;
            textBox.WordWrap = false;
            textBox.Dock = DockStyle.Fill;
            Controls.Add(textBox);
            textBox.BringToFront();

            FlowLayoutPanel bottom = new FlowLayoutPanel();
            bottom.Dock = DockStyle.Bottom;
            bottom.Height = 48;
            bottom.FlowDirection = FlowDirection.RightToLeft;
            bottom.Padding = new Padding(6);
            Button okButton = new Button();
            okButton.Text = "次へ";
            okButton.Width = 100;
            okButton.Height = 32;
            okButton.Click += delegate
            {
                if (textBox.Text.Trim().Length == 0)
                {
                    MessageBox.Show("貼り付ける内容がありません。",
                        "貼り付けて取り込む", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                DialogResult = DialogResult.OK;
                Close();
            };
            Button cancelButton = new Button();
            cancelButton.Text = "中止";
            cancelButton.Width = 90;
            cancelButton.Height = 32;
            cancelButton.DialogResult = DialogResult.Cancel;
            bottom.Controls.Add(okButton);
            bottom.Controls.Add(cancelButton);
            Controls.Add(bottom);
            CancelButton = cancelButton;
        }
    }

    internal sealed class EditRowDialog : Form
    {
        private readonly List<TextBox> boxes = new List<TextBox>();
        public string[] Values
        {
            get
            {
                string[] values = new string[boxes.Count];
                for (int i = 0; i < boxes.Count; i++) values[i] = boxes[i].Text;
                return values;
            }
        }

        public EditRowDialog(List<string> columns, string[] values, bool isNew)
        {
            Text = isNew ? "行を追加" : "行を編集";
            Width = 560;
            Height = Math.Min(640, 150 + columns.Count * 38);
            MinimumSize = new Size(420, 240);
            StartPosition = FormStartPosition.CenterParent;
            Font = new Font("Yu Gothic UI", 9.5f);
            ShowInTaskbar = false;

            TableLayoutPanel layout = new TableLayoutPanel();
            layout.Dock = DockStyle.Fill;
            layout.ColumnCount = 2;
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 150));
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            layout.Padding = new Padding(10);
            layout.AutoScroll = true;
            Controls.Add(layout);

            for (int i = 0; i < columns.Count; i++)
            {
                layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
                Label label = new Label();
                label.Text = columns[i];
                label.Dock = DockStyle.Fill;
                label.Padding = new Padding(0, 6, 6, 0);
                layout.Controls.Add(label, 0, i);
                TextBox box = new TextBox();
                box.Dock = DockStyle.Fill;
                box.Text = i < values.Length ? values[i] : "";
                layout.Controls.Add(box, 1, i);
                boxes.Add(box);
            }

            FlowLayoutPanel bottom = new FlowLayoutPanel();
            bottom.Dock = DockStyle.Bottom;
            bottom.Height = 48;
            bottom.FlowDirection = FlowDirection.RightToLeft;
            bottom.Padding = new Padding(6);
            Button okButton = new Button();
            okButton.Text = "保存";
            okButton.Width = 100;
            okButton.Height = 32;
            okButton.DialogResult = DialogResult.OK;
            Button cancelButton = new Button();
            cancelButton.Text = "中止";
            cancelButton.Width = 90;
            cancelButton.Height = 32;
            cancelButton.DialogResult = DialogResult.Cancel;
            bottom.Controls.Add(okButton);
            bottom.Controls.Add(cancelButton);
            Controls.Add(bottom);
            AcceptButton = okButton;
            CancelButton = cancelButton;
        }
    }

    internal sealed class NameColumnsDialog : Form
    {
        private TextBox nameBox;
        private TextBox columnsBox;

        public string DatabaseName { get { return nameBox.Text.Trim(); } }
        public List<string> Columns
        {
            get
            {
                string[] raw = columnsBox.Text.Split(
                    new char[] { ',', '\t', ';', '、' },
                    StringSplitOptions.RemoveEmptyEntries);
                List<string> list = new List<string>();
                foreach (string item in raw) list.Add(item.Trim());
                if (list.Count == 0) list.Add("題名");
                return TextImportParser.NormalizeColumns(list, list.Count);
            }
        }

        public NameColumnsDialog(bool withColumns, string initialName, string initialColumns)
        {
            Text = withColumns ? "新規データベース" : "名前を変更";
            Width = 520;
            Height = withColumns ? 260 : 200;
            StartPosition = FormStartPosition.CenterParent;
            Font = new Font("Yu Gothic UI", 9.5f);
            ShowInTaskbar = false;

            TableLayoutPanel layout = new TableLayoutPanel();
            layout.Dock = DockStyle.Fill;
            layout.ColumnCount = 2;
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 130));
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            layout.Padding = new Padding(10);
            Controls.Add(layout);

            Label nameLabel = new Label();
            nameLabel.Text = "データベース名";
            nameLabel.Dock = DockStyle.Fill;
            nameLabel.Padding = new Padding(0, 6, 6, 0);
            layout.Controls.Add(nameLabel, 0, 0);
            nameBox = new TextBox();
            nameBox.Dock = DockStyle.Fill;
            nameBox.Text = initialName ?? "";
            layout.Controls.Add(nameBox, 1, 0);

            columnsBox = new TextBox();
            if (withColumns)
            {
                Label columnsLabel = new Label();
                columnsLabel.Text = "項目名";
                columnsLabel.Dock = DockStyle.Fill;
                columnsLabel.Padding = new Padding(0, 6, 6, 0);
                layout.Controls.Add(columnsLabel, 0, 1);
                columnsBox.Dock = DockStyle.Fill;
                columnsBox.Text = initialColumns ?? "";
                layout.Controls.Add(columnsBox, 1, 1);
                Label note = new Label();
                note.Text = "カンマ区切りで入力してください。例: 話数, 題名, 放送日";
                note.AutoSize = true;
                layout.Controls.Add(note, 1, 2);
            }

            FlowLayoutPanel bottom = new FlowLayoutPanel();
            bottom.Dock = DockStyle.Bottom;
            bottom.Height = 48;
            bottom.FlowDirection = FlowDirection.RightToLeft;
            bottom.Padding = new Padding(6);
            Button okButton = new Button();
            okButton.Text = "保存";
            okButton.Width = 100;
            okButton.Height = 32;
            okButton.Click += delegate
            {
                if (DatabaseName.Length == 0)
                {
                    MessageBox.Show("データベース名を入力してください。",
                        Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                DialogResult = DialogResult.OK;
                Close();
            };
            Button cancelButton = new Button();
            cancelButton.Text = "中止";
            cancelButton.Width = 90;
            cancelButton.Height = 32;
            cancelButton.DialogResult = DialogResult.Cancel;
            bottom.Controls.Add(okButton);
            bottom.Controls.Add(cancelButton);
            Controls.Add(bottom);
            CancelButton = cancelButton;
        }
    }

    internal sealed class DuplicateDialog : Form
    {
        public const int ChoiceCancel = 0;
        public const int ChoiceAppend = 1;
        public const int ChoiceReplace = 2;
        public int Choice { get; private set; }

        public DuplicateDialog(DatabaseInfo existing)
        {
            Choice = ChoiceCancel;
            Text = "同じ名前のデータベースがあります";
            Width = 560;
            Height = 230;
            StartPosition = FormStartPosition.CenterParent;
            Font = new Font("Yu Gothic UI", 9.5f);
            ShowInTaskbar = false;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;

            Label label = new Label();
            label.Text = "「" + existing.Name + "」はすでにあります (現在 " +
                existing.Count.ToString("N0", CultureInfo.CurrentCulture) + "件)。\n" +
                "取り込んだ内容を追記しますか。";
            label.Dock = DockStyle.Top;
            label.Height = 70;
            label.Padding = new Padding(14, 14, 14, 0);
            Controls.Add(label);

            FlowLayoutPanel bottom = new FlowLayoutPanel();
            bottom.Dock = DockStyle.Bottom;
            bottom.Height = 64;
            bottom.Padding = new Padding(10);
            Button appendButton = MakeChoiceButton("追記する", ChoiceAppend);
            Button replaceButton = MakeChoiceButton("置き換える", ChoiceReplace);
            Button cancelButton = MakeChoiceButton("中止", ChoiceCancel);
            bottom.Controls.Add(appendButton);
            bottom.Controls.Add(replaceButton);
            bottom.Controls.Add(cancelButton);
            Controls.Add(bottom);
            AcceptButton = appendButton;
            CancelButton = cancelButton;
        }

        private Button MakeChoiceButton(string text, int choice)
        {
            Button button = new Button();
            button.Text = text;
            button.Width = 150;
            button.Height = 38;
            button.Margin = new Padding(6);
            button.Click += delegate
            {
                Choice = choice;
                DialogResult = DialogResult.OK;
                Close();
            };
            return button;
        }
    }
}
