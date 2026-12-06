using System.Globalization;
using System.Text;
using System.Xml;
using ExcelDataReader;

namespace Sma25GpxConverter;

internal enum ExportMode
{
    Both,
    Waypoints,
    Track
}

internal sealed record SurveyPoint(string Name, decimal Latitude, decimal Longitude, decimal? ElevationMeters);

internal static class GpxConverter
{
    private const string GpxNamespace = "http://www.topografix.com/GPX/1/1";

    static GpxConverter()
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
    }

    public static int Convert(string inputPath, string outputPath, ExportMode mode, bool overwrite = false)
    {
        if (!Path.GetExtension(inputPath).Equals(".xls", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("Choose a legacy SMA25 .xls report.");
        if (!Path.GetExtension(outputPath).Equals(".gpx", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("Save the output with a .gpx extension.");

        string destination = Path.GetFullPath(outputPath);
        string directory = Path.GetDirectoryName(destination)!;
        if (!Directory.Exists(directory))
            throw new DirectoryNotFoundException("Choose an existing output folder.");

        var points = ReadReport(inputPath, includeElevations: mode != ExportMode.Track);
        string temporaryPath = Path.Combine(directory, $".{Guid.NewGuid():N}.tmp");
        try
        {
            using (var stream = new FileStream(temporaryPath, FileMode.CreateNew, FileAccess.Write))
                WriteGpx(stream, Path.GetFileNameWithoutExtension(inputPath), points, mode);
            File.Move(temporaryPath, destination, overwrite);
        }
        finally
        {
            File.Delete(temporaryPath);
        }
        return points.Count;
    }

    private static List<SurveyPoint> ReadReport(string path, bool includeElevations)
    {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var reader = ExcelReaderFactory.CreateBinaryReader(stream);
        var rows = new List<object?[]>();
        do
        {
            if (!reader.Name.Equals("Report", StringComparison.OrdinalIgnoreCase))
                continue;
            while (reader.Read())
            {
                var row = new object[reader.FieldCount];
                reader.GetValues(row);
                rows.Add(row);
            }
            break;
        } while (reader.NextResult());

        if (rows.Count == 0)
            throw new InvalidDataException("The workbook must contain a populated Report worksheet.");

        int geodetic = FindSection(rows, "Geodetic Coordinates", 0);
        int local = FindSection(rows, "Local Coordinate", geodetic + 2);
        int nameColumn = FindColumn(rows[geodetic + 1], "Point Name", "Geodetic Coordinates");
        int latitudeColumn = FindColumn(rows[geodetic + 1], "Latitude", "Geodetic Coordinates");
        int longitudeColumn = FindColumn(rows[geodetic + 1], "Longitude", "Geodetic Coordinates");
        var elevations = includeElevations ? ReadElevations(rows, geodetic, local) : null;
        var points = new List<SurveyPoint>();

        for (int index = geodetic + 2; index < local; index++)
        {
            var row = rows[index];
            string name = CellText(row, nameColumn);
            string latitudeText = CellText(row, latitudeColumn);
            string longitudeText = CellText(row, longitudeColumn);
            if (name.Length == 0 && latitudeText.Length == 0 && longitudeText.Length == 0)
                continue;
            if (name.Length == 0 || !TryDecimal(latitudeText, out decimal latitude) ||
                !TryDecimal(longitudeText, out decimal longitude) ||
                latitude is < -90 or > 90 || longitude is < -180 or >= 180)
                throw new InvalidDataException($"Report row {index + 1} has an invalid point name, latitude, or longitude.");

            decimal? elevation = null;
            if (elevations is not null)
            {
                if (!elevations.TryGetValue(name, out var matches) || !matches.TryDequeue(out decimal height))
                    throw new InvalidDataException($"Report row {index + 1} has no matching elevation for {name}.");
                elevation = height;
            }
            points.Add(new SurveyPoint(name, latitude, longitude, elevation));
        }

        if (points.Count == 0)
            throw new InvalidDataException("Geodetic Coordinates contains no survey points.");
        return points;
    }

    private static Dictionary<string, Queue<decimal>> ReadElevations(List<object?[]> rows, int geodetic, int local)
    {
        var unitRow = rows.Take(geodetic).FirstOrDefault(row =>
            CellText(row, 0).Equals("Distance Unit", StringComparison.OrdinalIgnoreCase));
        string unit = unitRow is null ? "" : CellText(unitRow, 1).ToLowerInvariant();
        decimal metersPerUnit = unit switch
        {
            "ft" or "foot" or "feet" => 0.3048m,
            "m" or "meter" or "meters" or "metre" or "metres" => 1m,
            "us-ft" or "ftus" or "us survey foot" or "us survey feet" => 1200m / 3937m,
            _ => throw new InvalidDataException($"Unsupported or missing Report Distance Unit: '{unit}'.")
        };
        int nameColumn = FindColumn(rows[local + 1], "Point Name", "Local Coordinate");
        int elevationColumn = FindColumn(rows[local + 1], "Elevation", "Local Coordinate");
        var elevations = new Dictionary<string, Queue<decimal>>(StringComparer.Ordinal);
        for (int index = local + 2; index < rows.Count; index++)
        {
            var row = rows[index];
            if (row.All(value => string.IsNullOrWhiteSpace(System.Convert.ToString(value, CultureInfo.InvariantCulture))))
                break;
            string name = CellText(row, nameColumn);
            if (name.Length == 0 || !TryDecimal(CellText(row, elevationColumn), out decimal height))
                throw new InvalidDataException($"Report row {index + 1} has an invalid point name or elevation.");

            // Match repeated point names by occurrence in each report table.
            if (!elevations.TryGetValue(name, out var queue))
            {
                queue = new Queue<decimal>();
                elevations.Add(name, queue);
            }
            queue.Enqueue(height * metersPerUnit);
        }
        return elevations;
    }

    private static int FindSection(List<object?[]> rows, string title, int start)
    {
        for (int index = start; index + 1 < rows.Count; index++)
        {
            if (CellText(rows[index], 0).Equals(title, StringComparison.OrdinalIgnoreCase))
                return index;
        }
        throw new InvalidDataException($"The Report worksheet is missing the {title} section.");
    }

    private static int FindColumn(object?[] header, string title, string section)
    {
        int[] matches = Enumerable.Range(0, header.Length).Where(index =>
            CellText(header, index).Equals(title, StringComparison.OrdinalIgnoreCase)).ToArray();
        if (matches.Length != 1)
            throw new InvalidDataException($"{section} must contain exactly one {title} column.");
        return matches[0];
    }

    private static string CellText(object?[] row, int index) =>
        index < row.Length ? System.Convert.ToString(row[index], CultureInfo.InvariantCulture)?.Trim() ?? "" : "";

    private static bool TryDecimal(string text, out decimal value) =>
        decimal.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out value);

    private static string GpxDecimal(decimal value) =>
        value.ToString("0.############################", CultureInfo.InvariantCulture);

    private static void WriteGpx(Stream stream, string name, List<SurveyPoint> points, ExportMode mode)
    {
        using var writer = XmlWriter.Create(stream, new XmlWriterSettings
        {
            Encoding = new UTF8Encoding(false),
            Indent = true
        });
        writer.WriteStartDocument();
        writer.WriteStartElement("gpx", GpxNamespace);
        writer.WriteAttributeString("version", "1.1");
        writer.WriteAttributeString("creator", "SMA25 XLS to GPX");

        if (mode != ExportMode.Track)
        {
            foreach (var point in points)
            {
                StartPoint(writer, "wpt", point);
                writer.WriteElementString("ele", GpxNamespace, GpxDecimal(point.ElevationMeters!.Value));
                writer.WriteElementString("name", GpxNamespace, point.Name);
                writer.WriteEndElement();
            }
        }

        if (mode != ExportMode.Waypoints)
        {
            writer.WriteStartElement("trk", GpxNamespace);
            writer.WriteElementString("name", GpxNamespace, name);
            writer.WriteStartElement("trkseg", GpxNamespace);
            foreach (var point in points)
            {
                StartPoint(writer, "trkpt", point);
                writer.WriteEndElement();
            }
            writer.WriteEndElement();
            writer.WriteEndElement();
        }
        writer.WriteEndDocument();
    }

    private static void StartPoint(XmlWriter writer, string tag, SurveyPoint point)
    {
        writer.WriteStartElement(tag, GpxNamespace);
        writer.WriteAttributeString("lat", GpxDecimal(point.Latitude));
        writer.WriteAttributeString("lon", GpxDecimal(point.Longitude));
    }
}
