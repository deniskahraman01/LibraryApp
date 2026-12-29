# Library Management System

A Windows desktop library-management application built with C# Windows Forms, .NET 10, and Microsoft SQL Server.

## Features visible in the source code

- Manage books, authors, countries, genres, and publishers.
- Manage readers, staff members, and staff positions.
- Record book loans and process returns.
- Filter the loan list to show active (unreturned) loans.
- Run reports, including report queries implemented in the application and stored-procedure-backed reports.
- Access the SQL setup script and example SQL queries in the `Database/` directory.

## Technology

- C#
- .NET 10 (`net10.0-windows`)
- Windows Forms
- Microsoft SQL Server
- Microsoft.Data.SqlClient
- T-SQL stored procedures and queries

## Requirements

- Windows (the project targets Windows Forms)
- .NET 10 SDK
- Microsoft SQL Server instance
- Visual Studio is recommended for the Windows Forms visual designer. The source can also be inspected and edited in VS Code with the C# Dev Kit, but the Windows Forms designer workflow is primarily supported by Visual Studio.

## Database setup

1. Start a local SQL Server instance.
2. Open `Database/script.sql` in SQL Server Management Studio or Azure Data Studio.
3. Review the script and execute it to create/populate the database objects expected by the application.
4. The current connection string in `LibraryApp/DatabaseHelper.cs` targets a local SQL Server using Windows authentication and the database name `LibraryDB`:

   ```text
   Server=localhost;Database=LibraryDB;Trusted_Connection=True;TrustServerCertificate=True;
   ```

5. If your SQL Server instance or database name differs, update the connection string before running the application. Do not commit passwords, tokens, or other credentials.

## Build and run

From the repository root, using a Windows machine with the .NET 10 SDK:

```powershell
dotnet restore .\LibraryApp.slnx
dotnet build .\LibraryApp.slnx
dotnet run --project .\LibraryApp\LibraryApp.csproj
```

The application requires a reachable SQL Server database configured as described above.

## Repository structure

```text
LibraryApp/
├── Database/
│   ├── script.sql
│   └── queries.sql
├── LibraryApp/
│   ├── DatabaseHelper.cs
│   ├── Form1.cs
│   ├── Form1.Designer.cs
│   ├── Form1.resx
│   ├── LibraryApp.csproj
│   └── Program.cs
├── docs/                 # Add project documentation here
├── screenshots/          # Add application screenshots here
└── LibraryApp.slnx
```

## Documentation and screenshots

Place your report, user guide, diagrams, and presentation in `docs/`. Add genuine screenshots of the running application to `screenshots/` and embed them here when available.
