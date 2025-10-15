using System;
using System.Data.SQLite;
using System.IO;

/// <summary>
/// Provides database initialization helpers, including schema creation and configuration updates.
/// </summary>
public sealed class DatabaseSetupService
{
    private readonly ConfigService _configService;

    public DatabaseSetupService(ConfigService configService)
    {
        _configService = configService ?? throw new ArgumentNullException(nameof(configService));
    }

    /// <summary>
    /// Normalize a raw database path using the configuration service rules.
    /// </summary>
    public string NormalizeDatabasePath(string rawPath)
    {
        return _configService.NormalizeDatabasePath(rawPath);
    }

    /// <summary>
    /// Determine whether a database already exists at the supplied path.
    /// </summary>
    public bool DatabaseExists(string databasePath)
    {
        return _configService.DatabaseExists(databasePath);
    }

    /// <summary>
    /// Ensure the directory for the database exists, creating it if necessary.
    /// Returns the normalized database path so the caller can continue using it.
    /// </summary>
    public string EnsureDatabaseDirectory(string databasePath)
    {
        string normalizedPath = NormalizeDatabasePath(databasePath);
        string? directory = Path.GetDirectoryName(normalizedPath);

        if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
        {
            Directory.CreateDirectory(directory);
            Console.WriteLine($"Created directory: {directory}");
        }

        return normalizedPath;
    }

    /// <summary>
    /// Create or update the database file at the provided path and ensure the schema is applied.
    /// </summary>
    public void CreateDatabaseWithSchema(string databasePath)
    {
        string normalizedPath = EnsureDatabaseDirectory(databasePath);

        try
        {
            using var connection = new SQLiteConnection($"Data Source={normalizedPath};Version=3;");
            connection.Open();

            CreateDatabaseSchema(connection);
        }
        catch (Exception ex)
        {
            Logger.LogError($"Error creating database: {ex.Message}");
            throw;
        }
    }

    /// <summary>
    /// Apply the provided database path to the configuration and return the normalized value.
    /// </summary>
    public string ApplyDatabasePathToConfiguration(AppConfig config, string databasePath)
    {
        if (config == null)
        {
            throw new ArgumentNullException(nameof(config));
        }

        return _configService.UpdateDatabasePath(config, databasePath);
    }

    private static void CreateDatabaseSchema(SQLiteConnection connection)
    {
        var schemaCommands = new[]
        {
            // Target files table (must be created first as other tables may reference it)
            @"CREATE TABLE IF NOT EXISTS target_files (
                TargetID INTEGER PRIMARY KEY AUTOINCREMENT,
                EngID TEXT,
                file_name TEXT,
                file_path TEXT UNIQUE,
                DrawID TEXT,
                notes TEXT,
                source_directory TEXT,
                folder_name TEXT,
                file_count INTEGER DEFAULT 1,
                created_date DATETIME DEFAULT CURRENT_TIMESTAMP
            )",

            // SolidWorks documents metadata table
            @"CREATE TABLE IF NOT EXISTS sw_documents (
                DocID INTEGER PRIMARY KEY AUTOINCREMENT,
                file_path TEXT NOT NULL UNIQUE,
                file_name TEXT NOT NULL,
                document_type TEXT NOT NULL,
                file_size INTEGER,
                last_modified DATETIME,
                created_date DATETIME DEFAULT CURRENT_TIMESTAMP
            )",

            // Custom properties table
            @"CREATE TABLE IF NOT EXISTS sw_custom_properties (
                property_id INTEGER PRIMARY KEY AUTOINCREMENT,
                DocID INTEGER NOT NULL,
                property_name TEXT NOT NULL,
                property_value TEXT,
                created_date DATETIME DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (DocID) REFERENCES sw_documents (DocID) ON DELETE CASCADE,
                UNIQUE(DocID, property_name)
            )",

            // BOM items table for assembly components
            @"CREATE TABLE IF NOT EXISTS sw_bom_items (
                bom_item_id INTEGER PRIMARY KEY AUTOINCREMENT,
                Parent_DocID INTEGER NOT NULL,
                component_name TEXT NOT NULL,
                file_name TEXT NOT NULL,
                file_path TEXT NOT NULL,
                configuration TEXT,
                quantity INTEGER DEFAULT 1,
                level INTEGER DEFAULT 0,
                is_suppressed BOOLEAN DEFAULT 0,
                suppression_state TEXT,
                created_date DATETIME DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (Parent_DocID) REFERENCES sw_documents (DocID) ON DELETE CASCADE
            )",

            // Configurations table
            @"CREATE TABLE IF NOT EXISTS sw_configurations (
                configuration_id INTEGER PRIMARY KEY AUTOINCREMENT,
                DocID INTEGER NOT NULL,
                configuration_name TEXT NOT NULL,
                created_date DATETIME DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (DocID) REFERENCES sw_documents (DocID) ON DELETE CASCADE,
                UNIQUE(DocID, configuration_name)
            )",

            // Materials table
            @"CREATE TABLE IF NOT EXISTS sw_materials (
                DocID INTEGER PRIMARY KEY,
                material_name TEXT NOT NULL,
                created_date DATETIME DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (DocID) REFERENCES sw_documents (DocID) ON DELETE CASCADE
            )",

            // Performance indexes
            @"CREATE INDEX IF NOT EXISTS idx_target_files_path ON target_files(file_path)",
            @"CREATE INDEX IF NOT EXISTS idx_documents_filepath ON sw_documents(file_path)",
            @"CREATE INDEX IF NOT EXISTS idx_documents_type ON sw_documents(document_type)",
            @"CREATE INDEX IF NOT EXISTS idx_custom_props_docid ON sw_custom_properties(DocID)",
            @"CREATE INDEX IF NOT EXISTS idx_custom_props_name ON sw_custom_properties(property_name)",
            @"CREATE INDEX IF NOT EXISTS idx_bom_parent_docid ON sw_bom_items(Parent_DocID)",
            @"CREATE INDEX IF NOT EXISTS idx_bom_level ON sw_bom_items(level)",
            @"CREATE INDEX IF NOT EXISTS idx_configurations_docid ON sw_configurations(DocID)",
            @"CREATE INDEX IF NOT EXISTS idx_materials_docid ON sw_materials(DocID)"
        };

        foreach (string commandText in schemaCommands)
        {
            using var command = new SQLiteCommand(commandText, connection);
            command.ExecuteNonQuery();
        }
    }
}
