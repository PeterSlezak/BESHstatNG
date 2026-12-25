using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Xml;
using Microsoft.Build.Framework;
using Microsoft.Build.Utilities;

public sealed class ProvisionBeshVerificationFixtures : Task
{
    [Required]
    public string Repository { get; set; }

    public override bool Execute()
    {
        try
        {
            var manifest = new XmlDocument { XmlResolver = null };
            using (var reader = XmlReader.Create(Inside("tests/verification-data/manifest.xml"),
                                                  new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit }))
                manifest.Load(reader);
            var root = manifest.DocumentElement;
            Require(root.Name == "verification-fixtures" && root.GetAttribute("version") == "1", "Unsupported fixture manifest.");
            var missing = new List<KeyValuePair<string, XmlElement>>();
            var destinations = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var entries = root.SelectNodes("fixture");
            long totalBytes = 0;
            foreach (XmlElement entry in entries)
            {
                string relative = entry.GetAttribute("destination");
                Require(relative.StartsWith("evidence/", StringComparison.Ordinal) ||
                        relative.StartsWith("TestResults/", StringComparison.Ordinal) ||
                        relative.StartsWith("docs/architecture/", StringComparison.Ordinal), "Unexpected fixture destination " + relative);
                var destination = Inside(relative);
                Require(destinations.Add(destination), "Duplicate fixture destination " + relative);
                Verify(Inside(entry.GetAttribute("source")), entry, "fixture source");
                totalBytes += ParseSize(entry, "bytes");
                if (File.Exists(destination)) Verify(destination, entry, "existing fixture destination");
                else missing.Add(new KeyValuePair<string, XmlElement>(destination, entry));
            }
            Require(entries.Count == 322 && entries.Count == ParseSize(root, "count") &&
                    totalBytes == 4519362 && totalBytes == ParseSize(root, "bytes"), "Incomplete fixture inventory.");
            var dna = (XmlElement)root.SelectSingleNode("dna");
            Require(dna.GetAttribute("path") == "BESHstatNG/BESHStatNG-AddIn.dna", "Unexpected Excel-DNA manifest path.");
            var dnaPath = Inside(dna.GetAttribute("path"));
            Verify(dnaPath, dna, "physical Excel-DNA manifest");
            var canonical = Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(File.ReadAllBytes(dnaPath)).Replace("\r\n", "\n"));
            using (var hash = SHA256.Create())
                Require(canonical.Length == ParseSize(dna, "canonicalBytes") &&
                        HashText(hash.ComputeHash(canonical)) == dna.GetAttribute("canonicalSha256"), "Canonical Excel-DNA manifest differs from the checked fixture pin.");
            foreach (var item in missing) Materialize(item.Key, item.Value);
            Log.LogMessage(MessageImportance.High, "Verified {0} historical inputs ({1} bytes, {2} provisioned) and the canonical and physical Excel-DNA manifest.",
                           entries.Count, totalBytes, missing.Count);
            return true;
        }
        catch (Exception ex)
        {
            Log.LogError("Verification fixture preflight failed. {0}", ex.Message);
            return false;
        }
    }

    private void Materialize(string destination, XmlElement entry)
    {
        var directory = Path.GetDirectoryName(destination);
        Directory.CreateDirectory(directory);
        var temporary = Path.Combine(directory, ".verification-" + Guid.NewGuid().ToString("N") + ".tmp");
        try
        {
            File.Copy(Inside(entry.GetAttribute("source")), temporary, overwrite: false);
            Verify(temporary, entry, "staged fixture");
            try { File.Move(temporary, destination); }
            catch (IOException) when (File.Exists(destination)) { Verify(destination, entry, "concurrently provisioned fixture"); }
        }
        finally
        {
            if (File.Exists(temporary)) File.Delete(temporary);
        }
    }

    private string Inside(string relative)
    {
        var path = Path.GetFullPath(Repository);
        foreach (var segment in relative.Split('/'))
        {
            Require(segment.Length > 0 && segment != "." && segment != ".." &&
                    segment.IndexOfAny(Path.GetInvalidFileNameChars()) < 0 &&
                    segment.IndexOfAny(new[] { '\\', ':' }) < 0, "Unsafe fixture manifest path " + relative);
            path = Path.Combine(path, segment);
            if (File.Exists(path) || Directory.Exists(path))
                Require((File.GetAttributes(path) & FileAttributes.ReparsePoint) == 0, "Fixture path uses a reparse point " + relative);
        }
        return path;
    }

    private static void Verify(string path, XmlElement pin, string label)
    {
        Require(File.Exists(path), "Missing " + label + " " + path);
        using (var file = File.OpenRead(path))
        using (var hash = SHA256.Create())
            Require(file.Length == ParseSize(pin, "bytes") && HashText(hash.ComputeHash(file)) == pin.GetAttribute("sha256"),
                    "Size or SHA-256 mismatch in " + label + " " + path + ". Restore the tracked source or move the mismatched generated file out of the checkout and retry.");
    }

    private static long ParseSize(XmlElement element, string name) => long.Parse(element.GetAttribute(name), NumberStyles.None, CultureInfo.InvariantCulture);
    private static string HashText(byte[] hash) => BitConverter.ToString(hash).Replace("-", "").ToLowerInvariant();
    private static void Require(bool condition, string message) { if (!condition) throw new InvalidDataException(message); }
}
