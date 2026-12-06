# SMA25 GPX Converter

A Windows desktop utility that converts SMA25 legacy Excel reports to GPX 1.1. The handoff executable runs on 64-bit Windows with the .NET runtime bundled. It works locally without Excel or Python.

## Convert a report

1. Open `SMA25 GPX Converter.exe` and choose **Choose XLS**.
2. Accept the suggested GPX path beside the input, or choose **Save GPX As**.
3. Choose what to include, then select **Convert**.

| Mode | Output |
| --- | --- |
| Waypoints and track | Named waypoints with elevations in meters and one named track |
| Waypoints only | Named waypoints with elevations in meters |
| Track only | One named track with latitude and longitude |

The app reads the **Geodetic Coordinates** table on the **Report** worksheet and preserves its row order. For waypoint elevations, it matches **Local Coordinate** rows by point name and occurrence, then converts from the report's distance unit to meters. Tracks use the input workbook's filename as their name and omit elevation on track points for the onX Hunt workflow. The app asks before replacing an existing GPX.

## Build from source

Use the .NET 10 SDK on Windows. From the repository root, run:

```powershell
dotnet publish .\src\Sma25GpxConverter\Sma25GpxConverter.csproj -c Release -r win-x64 --self-contained true -p:RestoreLockedMode=true -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -p:EnableCompressionInSingleFile=true -p:DebugType=None -o .\artifacts\win-x64
```

Use the handoff ZIP to distribute the executable and its dependency notices. For a new build, package `artifacts\win-x64\SMA25 GPX Converter.exe` with the license and third-party notices from the Microsoft .NET and Windows Desktop runtime packs and the [ExcelDataReader license](https://github.com/ExcelDataReader/ExcelDataReader/blob/v3.9.0/LICENSE).

Build output, survey workbooks, and GPX files are ignored by Git.
