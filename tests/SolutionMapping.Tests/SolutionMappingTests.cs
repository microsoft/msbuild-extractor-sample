using System.Diagnostics;
using System.Text.Json;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace SolutionMapping.Tests;

[TestClass]
public sealed partial class SolutionMappingTests
{
    [TestMethod]
    [DataRow(false, DisplayName = "ActiveConfigurationInProcess")]
    [DataRow(true, DisplayName = "ActiveConfigurationOutOfProcess")]
    public void SolutionActiveConfigurationDrivesFlagsAndMetadata(bool outOfProcess)
    {
        using var fixture = new Fixture();
        var result = fixture.Run(outOfProcess, "--solution", fixture.Solution, "-c", "Dev", "-a", "x64", "--format", "rich");
        result.AssertSuccess();
        var entries = result.RichEntries();
        Assert.AreEqual(2, entries.Count, result.Output);
        AssertEntry(entries, "Alpha", "Alpha", "Win32", "Alpha_Win32");
        // Bravo has ActiveCfg but deliberately has no Build.0 entry.
        AssertEntry(entries, "Bravo", "Beta", "x64", "Beta_x64");
    }

    [TestMethod]
    [DataRow(false, DisplayName = "CaseInsensitiveInProcess")]
    [DataRow(true, DisplayName = "CaseInsensitiveOutOfProcess")]
    public void SolutionConfigurationLookupIsCaseInsensitive(bool outOfProcess)
    {
        using var fixture = new Fixture();
        var result = fixture.Run(outOfProcess, "--solution", fixture.Solution, "-c", "dEv", "-a", "X64", "--format", "rich");
        result.AssertSuccess();
        var entries = result.RichEntries();
        Assert.AreEqual(2, entries.Count, result.Output);
        AssertEntry(entries, "Alpha", "Alpha", "Win32", "Alpha_Win32");
        AssertEntry(entries, "Bravo", "Beta", "x64", "Beta_x64");
    }

    [TestMethod]
    [DataRow(false, DisplayName = "MissingMappingWarningInProcess")]
    [DataRow(true, DisplayName = "MissingMappingWarningOutOfProcess")]
    public void MissingMappingWarnsAndSkipsOnlyUnmappedProject(bool outOfProcess)
    {
        using var fixture = new Fixture(missingBravoMapping: true);
        var result = fixture.Run(outOfProcess, "--solution", fixture.Solution, "-c", "Dev", "-a", "x64", "--format", "rich");
        result.AssertSuccess();
        Assert.IsTrue(result.Output.Split('\n').Any(line =>
            line.Contains("warning", StringComparison.OrdinalIgnoreCase) &&
            line.Contains("Bravo", StringComparison.OrdinalIgnoreCase)), result.Output);
        var entries = result.RichEntries();
        Assert.AreEqual(1, entries.Count, result.Output);
        AssertEntry(entries, "Alpha", "Alpha", "Win32", "Alpha_Win32");
    }

    [TestMethod]
    [DataRow(false, DisplayName = "MissingMappingStrictInProcess")]
    [DataRow(true, DisplayName = "MissingMappingStrictOutOfProcess")]
    public void MissingMappingFailsInStrictMode(bool outOfProcess)
    {
        using var fixture = new Fixture(missingBravoMapping: true);
        var result = fixture.Run(outOfProcess, "--solution", fixture.Solution, "-c", "Dev", "-a", "x64", "--strict");
        Assert.AreNotEqual(0, result.ExitCode, result.Output);
        Assert.IsTrue(result.Output.Split('\n').Any(line =>
            line.Contains("error", StringComparison.OrdinalIgnoreCase) &&
            line.Contains("Bravo", StringComparison.OrdinalIgnoreCase)), result.Output);
        Assert.IsFalse(File.Exists(result.OutputPath), result.Output);
    }

    [TestMethod]
    [DataRow(false, DisplayName = "AllConfigurationsMissingMappingStrictInProcess")]
    [DataRow(true, DisplayName = "AllConfigurationsMissingMappingStrictOutOfProcess")]
    public void AllConfigurationsMissingMappingFailsInStrictMode(bool outOfProcess)
    {
        using var fixture = new Fixture(missingBravoMapping: true);
        var result = fixture.Run(outOfProcess, "--solution", fixture.Solution, "--all-configurations", "--strict", "--merge");
        Assert.AreNotEqual(0, result.ExitCode, result.Output);
        Assert.IsTrue(result.Output.Split('\n').Any(line =>
            line.Contains("error", StringComparison.OrdinalIgnoreCase) &&
            line.Contains("Bravo", StringComparison.OrdinalIgnoreCase) &&
            line.Contains("Dev|x64", StringComparison.OrdinalIgnoreCase)), result.Output);
        Assert.IsFalse(File.Exists(result.OutputPath), result.Output);
    }

    [TestMethod]
    [DataRow(false, false, DisplayName = "MissingSolutionPairSlnInProcess")]
    [DataRow(true, false, DisplayName = "MissingSolutionPairSlnOutOfProcess")]
    [DataRow(false, true, DisplayName = "MissingDefaultSlnxPairInProcess")]
    [DataRow(true, true, DisplayName = "MissingDefaultSlnxPairOutOfProcess")]
    public void MissingSolutionPairFailsWithAvailablePairs(bool outOfProcess, bool slnx)
    {
        using var fixture = new Fixture();
        var args = slnx
            ? new[] { "--solution", fixture.DefaultSlnx }
            : new[] { "--solution", fixture.Solution, "-c", "Unlisted", "-a", "x64" };
        var result = fixture.Run(outOfProcess, args);
        Assert.AreNotEqual(0, result.ExitCode, result.Output);
        StringAssert.Contains(result.Output.ToLowerInvariant(), "error");
        StringAssert.Contains(result.Output, slnx ? "Debug|x64" : "Unlisted|x64");
        StringAssert.Contains(result.Output, slnx ? "Debug|Any CPU" : "Dev|x64");
        StringAssert.Contains(result.Output, slnx ? "Release|Any CPU" : "Ship|x64");
        Assert.IsFalse(File.Exists(result.OutputPath), result.Output);
    }

    [TestMethod]
    [DataRow(false, DisplayName = "LaterMissingMappingPrevalidatedInProcess")]
    [DataRow(true, DisplayName = "LaterMissingMappingPrevalidatedOutOfProcess")]
    public void StrictAllConfigurationsPrevalidatesBeforeWritingAnyOutput(bool outOfProcess)
    {
        using var fixture = new Fixture(missingBravoShipMapping: true);
        var firstPair = fixture.Run(outOfProcess, "--solution", fixture.Solution, "-c", "Dev", "-a", "x64", "--strict", "--format", "rich");
        firstPair.AssertSuccess();
        var firstEntries = firstPair.RichEntries();
        Assert.AreEqual(2, firstEntries.Count, firstPair.Output);
        AssertEntry(firstEntries, "Alpha", "Alpha", "Win32", "Alpha_Win32");
        AssertEntry(firstEntries, "Bravo", "Beta", "x64", "Beta_x64");

        var result = fixture.Run(outOfProcess, "--solution", fixture.Solution, "--all-configurations", "--strict");
        Assert.AreNotEqual(0, result.ExitCode, result.Output);
        Assert.IsTrue(result.Output.Split('\n').Any(line =>
            line.Contains("error", StringComparison.OrdinalIgnoreCase) &&
            line.Contains("Bravo", StringComparison.OrdinalIgnoreCase) &&
            line.Contains("Ship|x64", StringComparison.OrdinalIgnoreCase)), result.Output);
        Assert.AreEqual(0, fixture.ConfigurationOutputFiles().Length, result.Output);
        Assert.IsFalse(File.Exists(result.OutputPath), result.Output);
    }

    [TestMethod]
    [DataRow(false, DisplayName = "MixedPlatformsIntelliSenseWarningInProcess")]
    [DataRow(true, DisplayName = "MixedPlatformsIntelliSenseWarningOutOfProcess")]
    public void MixedPlatformsWarnIntelliSenseModeIsFallbackAndWriteValidJson(bool outOfProcess)
    {
        using var fixture = new Fixture();
        var result = fixture.Run(outOfProcess, "--solution", fixture.Solution, "-c", "Dev", "-a", "x64", "--c-cpp-properties");
        result.AssertSuccess();
        Assert.IsTrue(result.Output.Split('\n').Any(line =>
            line.Contains("warning", StringComparison.OrdinalIgnoreCase) &&
            line.Contains("platform", StringComparison.OrdinalIgnoreCase) &&
            line.Contains("intellisense", StringComparison.OrdinalIgnoreCase) &&
            line.Contains("fallback", StringComparison.OrdinalIgnoreCase)), result.Output);
        using var commands = JsonDocument.Parse(File.ReadAllText(result.OutputPath));
        var realEntries = commands.RootElement.EnumerateArray()
            .Where(item => item.GetProperty("file").GetString()!.EndsWith(".cpp", StringComparison.OrdinalIgnoreCase)).ToArray();
        Assert.AreEqual(2, realEntries.Length, result.Output);
        foreach (var (file, define) in new[] { ("Alpha.cpp", "/DAlpha_Win32"), ("Bravo.cpp", "/DBeta_x64") })
        {
            var item = realEntries.Single(e => e.GetProperty("file").GetString()!.EndsWith(file, StringComparison.OrdinalIgnoreCase));
            Assert.IsTrue(item.GetProperty("arguments").EnumerateArray().Any(a => a.GetString() == define), result.Output);
        }
        var outputDir = Path.GetDirectoryName(result.OutputPath)!;
        using var properties = JsonDocument.Parse(File.ReadAllText(Path.Combine(outputDir, ".vscode", "c_cpp_properties.json")));
        var configurations = properties.RootElement.GetProperty("configurations").EnumerateArray().ToArray();
        Assert.AreEqual(1, configurations.Length);
        Assert.IsFalse(string.IsNullOrWhiteSpace(configurations[0].GetProperty("intelliSenseMode").GetString()));
        Assert.AreEqual("${workspaceFolder}/" + Path.GetFileName(result.OutputPath),
            configurations[0].GetProperty("compileCommands").GetString());
        using var settings = JsonDocument.Parse(File.ReadAllText(Path.Combine(outputDir, ".vscode", "settings.json")));
        Assert.AreEqual(JsonValueKind.Object, settings.RootElement.ValueKind);
    }

    [TestMethod]
    [DataRow(false, DisplayName = "SingleMappedPlatformIntelliSenseInProcess")]
    [DataRow(true, DisplayName = "SingleMappedPlatformIntelliSenseOutOfProcess")]
    public void SingleMappedProjectPlatformDeterminesIntelliSenseMode(bool outOfProcess)
    {
        using var fixture = new Fixture(missingBravoMapping: true);
        var result = fixture.Run(outOfProcess, "--solution", fixture.Solution, "-c", "Dev", "-a", "x64", "--c-cpp-properties");
        result.AssertSuccess();
        Assert.IsTrue(result.Output.Split('\n').Any(line =>
            line.Contains("warning", StringComparison.OrdinalIgnoreCase) &&
            line.Contains("Bravo", StringComparison.OrdinalIgnoreCase)), result.Output);
        using var commands = JsonDocument.Parse(File.ReadAllText(result.OutputPath));
        var entries = commands.RootElement.EnumerateArray()
            .Where(item => item.GetProperty("file").GetString()!.EndsWith(".cpp", StringComparison.OrdinalIgnoreCase)).ToArray();
        Assert.AreEqual(1, entries.Length, result.Output);
        StringAssert.EndsWith(entries[0].GetProperty("file").GetString()!, "Alpha.cpp");
        Assert.IsTrue(entries[0].GetProperty("arguments").EnumerateArray()
            .Any(a => a.GetString() == "/DAlpha_Win32"), result.Output);
        var outputDir = Path.GetDirectoryName(result.OutputPath)!;
        using var properties = JsonDocument.Parse(File.ReadAllText(Path.Combine(outputDir, ".vscode", "c_cpp_properties.json")));
        var configurations = properties.RootElement.GetProperty("configurations").EnumerateArray().ToArray();
        Assert.AreEqual(1, configurations.Length);
        Assert.AreEqual("msvc-x86", configurations[0].GetProperty("intelliSenseMode").GetString());
    }

    [TestMethod]
    [DataRow(false, "Gamma", "Win32", "Gamma", "x64", DisplayName = "DeduplicatePrefersMappedConfigurationInProcess")]
    [DataRow(true, "Gamma", "Win32", "Gamma", "x64", DisplayName = "DeduplicatePrefersMappedConfigurationOutOfProcess")]
    [DataRow(false, "Unlisted", "x64", "Gamma", "x64", DisplayName = "DeduplicatePrefersMappedPlatformInProcess")]
    [DataRow(true, "Unlisted", "x64", "Gamma", "x64", DisplayName = "DeduplicatePrefersMappedPlatformOutOfProcess")]
    [DataRow(false, "Alpha", "x64", "Alpha", "Win32", DisplayName = "DeduplicatePrefersOtherMappedConfigurationInProcess")]
    [DataRow(true, "Alpha", "x64", "Alpha", "Win32", DisplayName = "DeduplicatePrefersOtherMappedConfigurationOutOfProcess")]
    [DataRow(false, "Unlisted", "Win32", "Alpha", "Win32", DisplayName = "DeduplicatePrefersOtherMappedPlatformInProcess")]
    [DataRow(true, "Unlisted", "Win32", "Alpha", "Win32", DisplayName = "DeduplicatePrefersOtherMappedPlatformOutOfProcess")]
    public void DeduplicationPreferenceUsesMappedProjectPair(bool outOfProcess, string preferConfig, string preferPlatform,
        string expectedConfig, string expectedPlatform)
    {
        using var fixture = new Fixture();
        var result = fixture.Run(outOfProcess, "--solution", fixture.Solution, "--all-configurations", "--merge",
            "--deduplicate", "--prefer-configuration", preferConfig, "--prefer-platform", preferPlatform, "--format", "rich");
        result.AssertSuccess();
        var entries = result.RichEntries();
        Assert.AreEqual(2, entries.Count, result.Output);
        var alpha = entries.Single(e => e.Project == "Alpha");
        Assert.AreEqual(expectedConfig, alpha.Configuration, result.Output);
        Assert.AreEqual(expectedPlatform, alpha.Platform, result.Output);
        var choiceFlags = alpha.Arguments.Where(a => a.StartsWith("/DCHOICE=", StringComparison.OrdinalIgnoreCase)).ToArray();
        CollectionAssert.AreEqual(new[] { $"/DCHOICE={expectedConfig}_{expectedPlatform}" }, choiceFlags, result.Output);
    }

    [TestMethod]
    [DataRow(false, DisplayName = "AllSolutionConfigurationsInProcess")]
    [DataRow(true, DisplayName = "AllSolutionConfigurationsOutOfProcess")]
    public void AllConfigurationsEnumeratesSolutionPairsAndMapsEachProject(bool outOfProcess)
    {
        using var fixture = new Fixture();
        var result = fixture.Run(outOfProcess, "--solution", fixture.Solution, "--all-configurations", "--merge", "--format", "rich");
        result.AssertSuccess();
        StringAssert.Contains(result.Output, "Extracting for 2 configuration(s):");
        StringAssert.Contains(result.Output, "Dev|x64");
        StringAssert.Contains(result.Output, "Ship|x64");
        var entries = result.RichEntries();
        Assert.AreEqual(4, entries.Count, result.Output);
        AssertEntry(entries, "Alpha", "Alpha", "Win32", "Alpha_Win32");
        AssertEntry(entries, "Alpha", "Gamma", "x64", "Gamma_x64");
        AssertEntry(entries, "Bravo", "Beta", "x64", "Beta_x64");
        AssertEntry(entries, "Bravo", "Delta", "Win32", "Delta_Win32");
    }

    [TestMethod]
    [DataRow(false, DisplayName = "StandaloneConfigurationInProcess")]
    [DataRow(true, DisplayName = "StandaloneConfigurationOutOfProcess")]
    public void StandaloneProjectUsesRequestedConfiguration(bool outOfProcess)
    {
        using var fixture = new Fixture();
        var result = fixture.Run(outOfProcess, "--project", fixture.Standalone, "-c", "Dev", "-a", "x64", "--format", "rich");
        result.AssertSuccess();
        var entries = result.RichEntries();
        Assert.AreEqual(1, entries.Count, result.Output);
        AssertEntry(entries, "Standalone", "Dev", "x64", "Dev_x64");
    }

    [TestMethod]
    [DataRow(false, DisplayName = "MixedInputsInProcess")]
    [DataRow(true, DisplayName = "MixedInputsOutOfProcess")]
    public void MixedSolutionAndProjectKeepSeparateConfigurationContexts(bool outOfProcess)
    {
        using var fixture = new Fixture();
        var result = fixture.Run(outOfProcess, "--solution", fixture.Solution, "--project", fixture.Standalone,
            "-c", "Dev", "-a", "x64", "--format", "rich");
        result.AssertSuccess();
        var entries = result.RichEntries();
        Assert.AreEqual(3, entries.Count, result.Output);
        AssertEntry(entries, "Alpha", "Alpha", "Win32", "Alpha_Win32");
        AssertEntry(entries, "Bravo", "Beta", "x64", "Beta_x64");
        AssertEntry(entries, "Standalone", "Dev", "x64", "Dev_x64");
    }

    [TestMethod]
    [DataRow(false, DisplayName = "SlnxMappingInProcess")]
    [DataRow(true, DisplayName = "SlnxMappingOutOfProcess")]
    public void SlnxExplicitMappingAndIdentityDefaultDriveFlags(bool outOfProcess)
    {
        using var fixture = new Fixture();
        var result = fixture.Run(outOfProcess, "--solution", fixture.Slnx, "-c", "Dev", "-a", "x64", "--format", "rich");
        result.AssertSuccess();
        var entries = result.RichEntries();
        Assert.AreEqual(2, entries.Count, result.Output);
        AssertEntry(entries, "Alpha", "Alpha", "Win32", "Alpha_Win32");
        AssertEntry(entries, "Standalone", "Dev", "x64", "Dev_x64");
    }

    [TestMethod]
    [DataRow(false, DisplayName = "SlnxAllConfigurationsInProcess")]
    [DataRow(true, DisplayName = "SlnxAllConfigurationsOutOfProcess")]
    public void SlnxAllConfigurationsUsesSolutionConfigurations(bool outOfProcess)
    {
        using var fixture = new Fixture();
        var result = fixture.Run(outOfProcess, "--solution", fixture.Slnx, "--all-configurations", "--merge", "--format", "rich");
        result.AssertSuccess();
        StringAssert.Contains(result.Output, "Extracting for 2 configuration(s):");
        StringAssert.Contains(result.Output, "Dev|x64");
        StringAssert.Contains(result.Output, "Ship|x64");
        var entries = result.RichEntries();
        Assert.AreEqual(4, entries.Count, result.Output);
        AssertEntry(entries, "Alpha", "Alpha", "Win32", "Alpha_Win32");
        AssertEntry(entries, "Alpha", "Gamma", "x64", "Gamma_x64");
        AssertEntry(entries, "Standalone", "Dev", "x64", "Dev_x64");
        AssertEntry(entries, "Standalone", "Ship", "x64", "Ship_x64");
    }

    [TestMethod]
    [DataRow(false, DisplayName = "RepeatedProjectMappingInProcess")]
    [DataRow(true, DisplayName = "RepeatedProjectMappingOutOfProcess")]
    public void DistinctSolutionPairsCanMapToSameProjectPair(bool outOfProcess)
    {
        using var fixture = new Fixture(sameAlphaMapping: true);
        foreach (var solutionConfiguration in new[] { "Dev", "Ship" })
        {
            var selected = fixture.Run(outOfProcess, "--solution", fixture.Solution, "-c", solutionConfiguration,
                "-a", "x64", "--format", "rich");
            selected.AssertSuccess();
            var selectedEntries = selected.RichEntries();
            Assert.AreEqual(2, selectedEntries.Count, selected.Output);
            AssertEntry(selectedEntries, "Alpha", "Alpha", "Win32", "Alpha_Win32");
        }

        var all = fixture.Run(outOfProcess, "--solution", fixture.Solution, "--all-configurations", "--merge", "--format", "rich");
        all.AssertSuccess();
        StringAssert.Contains(all.Output, "Extracting for 2 configuration(s):");
        StringAssert.Contains(all.Output, "Dev|x64");
        StringAssert.Contains(all.Output, "Ship|x64");
        var entries = all.RichEntries();
        Assert.AreEqual(4, entries.Count, all.Output);
        var repeated = entries.Where(e => e.Project == "Alpha" && e.Configuration == "Alpha" && e.Platform == "Win32").ToArray();
        Assert.AreEqual(2, repeated.Length, all.Output);
        Assert.IsTrue(repeated.All(e => e.Arguments.Contains("/DAlpha_Win32", StringComparer.OrdinalIgnoreCase)), all.Output);
        AssertEntry(entries, "Bravo", "Beta", "x64", "Beta_x64");
        AssertEntry(entries, "Bravo", "Delta", "Win32", "Delta_Win32");
    }

    [TestMethod]
    [DataRow(false, false, DisplayName = "MixedAllConfigurationsInProcess")]
    [DataRow(false, true, DisplayName = "MixedAllConfigurationsStrictInProcess")]
    [DataRow(true, false, DisplayName = "MixedAllConfigurationsOutOfProcess")]
    [DataRow(true, true, DisplayName = "MixedAllConfigurationsStrictOutOfProcess")]
    public void MixedAllConfigurationsSkipsUnrelatedInputsWithoutWarnings(bool outOfProcess, bool strict)
    {
        using var fixture = new Fixture(disjointStandalone: true);
        var args = new List<string> { "--solution", fixture.Solution, "--project", fixture.Standalone,
            "--all-configurations", "--merge", "--format", "rich" };
        if (strict) args.Add("--strict");
        var result = fixture.Run(outOfProcess, args.ToArray());
        result.AssertSuccess();
        StringAssert.Contains(result.Output, "Extracting for 3 configuration(s):");
        StringAssert.Contains(result.Output, "Dev|x64");
        StringAssert.Contains(result.Output, "Ship|x64");
        StringAssert.Contains(result.Output, "Solo|ARM64");
        Assert.IsFalse(result.Output.Contains("No project configuration mapping", StringComparison.OrdinalIgnoreCase), result.Output);
        Assert.IsFalse(result.Output.Contains("not found in", StringComparison.OrdinalIgnoreCase), result.Output);
        Assert.IsFalse(result.Output.Contains("Failed for", StringComparison.OrdinalIgnoreCase), result.Output);
        Assert.IsFalse(result.Output.Split('\n').Any(line =>
            line.Contains("warning", StringComparison.OrdinalIgnoreCase) &&
            (line.Contains("Solo|ARM64", StringComparison.OrdinalIgnoreCase) ||
             line.Contains("Standalone", StringComparison.OrdinalIgnoreCase))), result.Output);
        var entries = result.RichEntries();
        Assert.AreEqual(5, entries.Count, result.Output);
        AssertEntry(entries, "Alpha", "Alpha", "Win32", "Alpha_Win32");
        AssertEntry(entries, "Alpha", "Gamma", "x64", "Gamma_x64");
        AssertEntry(entries, "Bravo", "Beta", "x64", "Beta_x64");
        AssertEntry(entries, "Bravo", "Delta", "Win32", "Delta_Win32");
        AssertEntry(entries, "Standalone", "Solo", "ARM64", "Solo_ARM64");
    }

    [TestMethod]
    [DataRow(false, DisplayName = "SlnxDefaultPlatformInProcess")]
    [DataRow(true, DisplayName = "SlnxDefaultPlatformOutOfProcess")]
    public void SlnxDefaultSolutionPlatformMapsToCppPlatform(bool outOfProcess)
    {
        using var fixture = new Fixture();
        var result = fixture.Run(outOfProcess, "--solution", fixture.DefaultSlnx, "-c", "Debug", "-a", "Any CPU", "--format", "rich");
        result.AssertSuccess();
        var entries = result.RichEntries();
        Assert.AreEqual(1, entries.Count, result.Output);
        AssertEntry(entries, "Defaults", "Debug", "x64", "Debug_x64");
    }

    [TestMethod]
    [DataRow(false, "configuration=Override", null, DisplayName = "SolutionConfigurationOverrideIgnored")]
    [DataRow(false, "platform=ARM64", null, DisplayName = "SolutionPlatformOverrideIgnored")]
    [DataRow(false, "configuration=Override", "platform=ARM64", DisplayName = "SolutionBothOverridesIgnored")]
    [DataRow(true, "configuration=Override", "platform=ARM64", DisplayName = "MixedOverridesRetainStandaloneBehavior")]
    public void SolutionMsbuildOverridesCannotReplaceMappedConfigurations(bool mixedInputs, string firstOverride, string? secondOverride)
    {
        using var fixture = new Fixture();
        var args = new List<string> { "--solution", fixture.Solution };
        if (mixedInputs) args.AddRange(["--project", fixture.Standalone]);
        args.AddRange(["-c", "Dev", "-a", "x64", "--format", "rich",
            "--msbuild-property", firstOverride, "--msbuild-property", "Marker=Preserved"]);
        if (secondOverride != null) args.AddRange(["--msbuild-property", secondOverride]);
        var result = fixture.Run(true, args.ToArray());
        result.AssertSuccess();
        Assert.IsTrue(result.Output.Split('\n').Any(line =>
            line.Contains("warning", StringComparison.OrdinalIgnoreCase) &&
            line.Contains("configuration", StringComparison.OrdinalIgnoreCase) &&
            line.Contains("platform", StringComparison.OrdinalIgnoreCase) &&
            line.Contains("ignored", StringComparison.OrdinalIgnoreCase)), result.Output);
        var entries = result.RichEntries();
        Assert.AreEqual(mixedInputs ? 3 : 2, entries.Count, result.Output);
        AssertEntry(entries, "Alpha", "Alpha", "Win32", "Alpha_Win32");
        AssertEntry(entries, "Bravo", "Beta", "x64", "Beta_x64");
        Assert.IsTrue(entries.All(e => e.Arguments.Contains("/DMarker_Preserved", StringComparer.OrdinalIgnoreCase)), result.Output);
        if (mixedInputs)
            AssertEntry(entries, "Standalone", "Dev", "x64", "Override_ARM64");
    }

    [TestMethod]
    public void StandaloneMsbuildOverridesStillApply()
    {
        using var fixture = new Fixture();
        var result = fixture.Run(true, "--project", fixture.Standalone, "-c", "Dev", "-a", "x64", "--format", "rich",
            "--msbuild-property", "Configuration=Override", "--msbuild-property", "Platform=ARM64");
        result.AssertSuccess();
        Assert.IsFalse(result.Output.Contains("overrides are ignored", StringComparison.OrdinalIgnoreCase), result.Output);
        var entries = result.RichEntries();
        Assert.AreEqual(1, entries.Count, result.Output);
        AssertEntry(entries, "Standalone", "Dev", "x64", "Override_ARM64");
    }

    private static void AssertEntry(List<Entry> entries, string project, string config, string platform, string define)
    {
        var matches = entries.Where(e => e.Project == project &&
            e.Configuration.Equals(config, StringComparison.OrdinalIgnoreCase) &&
            e.Platform.Equals(platform, StringComparison.OrdinalIgnoreCase)).ToArray();
        Assert.AreEqual(1, matches.Length, $"Expected {project} {config}|{platform}; got {string.Join(", ", entries)}");
        Assert.IsTrue(matches[0].Arguments.Any(a => a.Equals("/D" + define, StringComparison.OrdinalIgnoreCase)),
            $"Expected /D{define}; got {string.Join(" ", matches[0].Arguments)}");
    }

    private sealed record Entry(string Project, string Configuration, string Platform, string[] Arguments);

    private sealed record Result(int ExitCode, string Output, string OutputPath)
    {
        public void AssertSuccess() => Assert.AreEqual(0, ExitCode, Output);

        public List<Entry> RichEntries()
        {
            Assert.IsTrue(File.Exists(OutputPath), Output);
            using var json = JsonDocument.Parse(File.ReadAllText(OutputPath));
            var root = json.RootElement;
            var projects = root.GetProperty("solutions").EnumerateArray()
                .SelectMany(s => s.GetProperty("projects").EnumerateArray())
                .Concat(root.GetProperty("standaloneProjects").EnumerateArray());
            return projects.SelectMany(p => p.GetProperty("configurations").EnumerateArray()
                .SelectMany(c => c.GetProperty("compileCommands").EnumerateArray()
                    .Select(command => new Entry(p.GetProperty("name").GetString()!,
                        c.GetProperty("configuration").GetString()!, c.GetProperty("platform").GetString()!,
                        command.GetProperty("arguments").EnumerateArray().Select(a => a.GetString()!).ToArray())))).ToList();
        }
    }

    private sealed partial class Fixture : IDisposable
    {
        private readonly string directory = Path.Combine(Path.GetTempPath(), "solution_mapping_tests", Guid.NewGuid().ToString("N"));
        public string Solution => Path.Combine(directory, "Synthetic.sln");
        public string Slnx => Path.Combine(directory, "Synthetic.slnx");
        public string DefaultSlnx => Path.Combine(directory, "Defaults.slnx");
        public string Standalone => Path.Combine(directory, "Standalone.vcxproj");

        public Fixture(bool missingBravoMapping = false, bool sameAlphaMapping = false, bool disjointStandalone = false,
            bool missingBravoShipMapping = false)
        {
            Directory.CreateDirectory(directory);
            WriteProject("Alpha", ["Alpha|Win32", "Gamma|x64"]);
            WriteProject("Bravo", ["Beta|x64", "Delta|Win32"]);
            WriteProject("Standalone", disjointStandalone ? ["Solo|ARM64"] : ["Dev|x64", "Ship|x64"]);
            WriteProject("Defaults", ["Debug|x64", "Release|x64"]);
            var bravoDev = missingBravoMapping ? "" : "{22222222-2222-2222-2222-222222222222}.Dev|x64.ActiveCfg = Beta|x64";
            var bravoShip = missingBravoShipMapping ? "" : "{22222222-2222-2222-2222-222222222222}.Ship|x64.ActiveCfg = Delta|Win32";
            var alphaShip = sameAlphaMapping ? "Alpha|Win32" : "Gamma|x64";
            File.WriteAllText(Solution, $$"""
                Microsoft Visual Studio Solution File, Format Version 12.00
                # Visual Studio Version 17
                Project("{8BC9CEB8-8B4A-11D0-8D11-00A0C91BC942}") = "Alpha", "Alpha.vcxproj", "{11111111-1111-1111-1111-111111111111}"
                EndProject
                Project("{8BC9CEB8-8B4A-11D0-8D11-00A0C91BC942}") = "Bravo", "Bravo.vcxproj", "{22222222-2222-2222-2222-222222222222}"
                EndProject
                Global
                    GlobalSection(SolutionConfigurationPlatforms) = preSolution
                        Dev|x64 = Dev|x64
                        Ship|x64 = Ship|x64
                    EndGlobalSection
                    GlobalSection(ProjectConfigurationPlatforms) = postSolution
                        {11111111-1111-1111-1111-111111111111}.Dev|x64.ActiveCfg = Alpha|Win32
                        {11111111-1111-1111-1111-111111111111}.Dev|x64.Build.0 = Alpha|Win32
                        {11111111-1111-1111-1111-111111111111}.Ship|x64.ActiveCfg = {{alphaShip}}
                        {{bravoDev}}
                        {{bravoShip}}
                    EndGlobalSection
                EndGlobal
                """);
            File.WriteAllText(Slnx, """
                <Solution>
                  <Configurations>
                    <BuildType Name="Dev" />
                    <BuildType Name="Ship" />
                    <Platform Name="x64" />
                  </Configurations>
                  <Project Path="Alpha.vcxproj">
                    <BuildType Solution="Dev|x64" Project="Alpha" />
                    <Platform Solution="Dev|x64" Project="Win32" />
                    <BuildType Solution="Ship|x64" Project="Gamma" />
                  </Project>
                  <Project Path="Standalone.vcxproj" />
                </Solution>
                """);
            File.WriteAllText(DefaultSlnx, """
                <Solution>
                  <Project Path="Defaults.vcxproj" />
                </Solution>
                """);
        }

        private void WriteProject(string name, string[] configurations)
        {
            var items = string.Join(Environment.NewLine, configurations.Select(c => $"""<ProjectConfiguration Include="{c}" />"""));
            // These targets model MSBuild design-time output only. They never invoke a compiler.
            File.WriteAllText(Path.Combine(directory, name + ".vcxproj"), $$"""
                <Project xmlns="http://schemas.microsoft.com/developer/msbuild/2003">
                  <ItemGroup Label="ProjectConfigurations">
                    {{items}}
                  </ItemGroup>
                  <Target Name="ComputeReferenceCLInput" />
                  <Target Name="GetProjectDirectories" />
                  <Target Name="GetClCommandLines" Returns="@(SyntheticCommand)">
                    <ItemGroup>
                      <SyntheticCommand Include="/D$(Configuration)_$(Platform) /DMarker_$(Marker) /DCHOICE=$(Configuration)_$(Platform)">
                        <Files>{{name}}.cpp</Files>
                        <WorkingDirectory>$(MSBuildProjectDirectory)</WorkingDirectory>
                        <ToolPath>cl.exe</ToolPath>
                      </SyntheticCommand>
                    </ItemGroup>
                  </Target>
                </Project>
                """);
            File.WriteAllText(Path.Combine(directory, name + ".cpp"), "// Synthetic test input.\n");
        }

        public string[] ConfigurationOutputFiles() =>
            Directory.GetFiles(directory, "compile_commands_*.json");

        public Result Run(bool outOfProcess, params string[] arguments)
        {
            var output = Path.Combine(directory, Guid.NewGuid().ToString("N") + ".json");
            var root = FindRepositoryRoot();
            var configuration = new DirectoryInfo(AppContext.BaseDirectory).Parent!.Name;
            var app = Path.Combine(root, "bin", configuration, "net10.0", "msbuild-extractor-sample.dll");
            Assert.IsTrue(File.Exists(app), $"Application not built: {app}");
            var args = new List<string> { app };
            args.AddRange(arguments);
            args.AddRange(["--output", output]);
            if (outOfProcess)
                args.AddRange(["--msbuild-path", FindMsBuild()]);
            var (exit, text) = Execute("dotnet", args, directory);
            return new Result(exit, text, output);
        }

        private static string FindRepositoryRoot()
        {
            for (var dir = new DirectoryInfo(AppContext.BaseDirectory); dir != null; dir = dir.Parent)
                if (File.Exists(Path.Combine(dir.FullName, "msbuild-extractor-sample.csproj")))
                    return dir.FullName;
            throw new InvalidOperationException("Repository root not found.");
        }

        private static string FindMsBuild()
        {
            var (exit, text) = Execute("dotnet", ["--list-sdks"]);
            Assert.AreEqual(0, exit, text);
            var candidates = text.Split('\n', StringSplitOptions.RemoveEmptyEntries)
                .Select(line => line.Trim())
                .Select(line =>
                {
                    var open = line.IndexOf('[');
                    var close = line.LastIndexOf(']');
                    if (open < 0 || close <= open) return "";
                    return Path.Combine(line[(open + 1)..close], line[..open].Trim(), "MSBuild.dll");
                }).Where(File.Exists).ToArray();
            Assert.IsTrue(candidates.Length > 0, "No SDK MSBuild.dll found: " + text);
            return candidates[^1];
        }

        private static (int ExitCode, string Output) Execute(string executable, IEnumerable<string> arguments, string? workingDirectory = null)
        {
            var info = new ProcessStartInfo(executable) { RedirectStandardOutput = true, RedirectStandardError = true, UseShellExecute = false };
            if (workingDirectory != null) info.WorkingDirectory = workingDirectory;
            foreach (var argument in arguments) info.ArgumentList.Add(argument);
            using var process = Process.Start(info) ?? throw new InvalidOperationException("Could not start " + executable);
            var stdout = process.StandardOutput.ReadToEndAsync();
            var stderr = process.StandardError.ReadToEndAsync();
            if (!process.WaitForExit(120000))
            {
                process.Kill(entireProcessTree: true);
                throw new TimeoutException("Timed out waiting for " + executable);
            }
            return (process.ExitCode, stdout.GetAwaiter().GetResult() + stderr.GetAwaiter().GetResult());
        }

        public void Dispose()
        {
            if (Directory.Exists(directory)) Directory.Delete(directory, recursive: true);
        }
    }
}
