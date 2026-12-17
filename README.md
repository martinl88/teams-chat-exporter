# Teams Chat Exporter

<p align="center">
  <img src="src/TeamsExport.App/Assets/TeamsExport.png" alt="Teams Chat Exporter logo">
</p>

A desktop app that saves Microsoft Teams chat conversations as offline HTML files.

## Run

With the .NET 10 SDK installed, run:

```sh
dotnet run --project src/TeamsExport.App
```

1. Select **Sign in** and use your Microsoft work or school account in the browser.
2. Select individual chats or **Select all** within a chat type. Search only hides
   rows; it does not change selections, and **Select all** includes hidden chats
   of that type.
3. Set the export folder and choose whether to include images. **Export all
   messages** applies no limits. In limited mode, From and To are inclusive
   local calendar dates, and the optional count limits the latest matching
   messages **per chat**. The archive displays those messages oldest first.
4. Select **Export selected chats**. The activity panel reports files, failures,
   and progress. Cancelling keeps finished files and discards the unfinished
   archive.

By default, files go to `TeamsChatExport` under your home directory. The app
creates one HTML file per chat with matching messages, grouped into `OneOnOne`,
`Group`, `Meeting`, or `Other` subfolders. Repeated or colliding names receive a
numeric suffix instead of overwriting a file.

Only supported Teams-hosted raster images up to 32 MiB are embedded. External
images and file attachments are not downloaded. Archives contain unencrypted
chat content; store and share them accordingly.

Sign-in uses the Microsoft Graph PowerShell public client and requests delegated
`Chat.Read` and `User.Read`. Your organization may restrict this app or require
consent. The app uses the OS-protected Azure Identity token cache; sign-out
forgets the local account selection but does not sign out of your browser or
revoke Microsoft credentials.

## Publish for Windows x64

```sh
dotnet publish src/TeamsExport.App
```

Output goes to `src/TeamsExport.App/bin/Release/net10.0/win-x64/publish`.

## Testing

```sh
dotnet build TeamsExport.sln
dotnet test TeamsExport.sln
```
