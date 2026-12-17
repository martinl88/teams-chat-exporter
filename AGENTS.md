# Teams Chat Exporter

- `dotnet build TeamsExport.sln` builds the .NET 10 solution.
- `dotnet test TeamsExport.sln` runs the offline xUnit suite. It does not sign in to Microsoft Graph.
- `dotnet run --project src/TeamsExport.App` opens the Avalonia desktop app.

`src/TeamsExport.Core` owns Graph sign-in, paging, and offline HTML export.
`src/TeamsExport.App` owns the UI and selection state. Do not put tokens or chat archives in the workspace.
