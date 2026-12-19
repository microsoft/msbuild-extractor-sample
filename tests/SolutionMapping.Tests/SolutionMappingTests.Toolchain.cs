using System.Text.Json;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace SolutionMapping.Tests;

public sealed partial class SolutionMappingTests
{
    [TestMethod]
    [DataRow(false, DisplayName = "ExplicitVsPathSelectsOnlyItsToolchainInProcess")]
    [DataRow(true, DisplayName = "ExplicitVsPathSelectsOnlyItsToolchainOutOfProcess")]
    public void ExplicitVsPathUsesSelectedInstallationOnly(bool outOfProcess)
    {
        using var fixture = new Fixture();
        var selected = fixture.CreateVsLayout("SelectedVS");
        var alternate = fixture.CreateVsLayout("AlternateVS");
        var project = fixture.CreateToolchainProject();
        var result = fixture.Run(outOfProcess, "--project", project, "-c", "Debug", "-a", "x64",
            "--vs-path", selected.Root, "--format", "rich");
        result.AssertSuccess();
        var entries = result.RichEntries();
        Assert.AreEqual(1, entries.Count, result.Output);
        AssertToolchainArguments(entries[0], selected);
        Assert.IsFalse(entries[0].Arguments.Any(a => a.Contains(alternate.Root, StringComparison.OrdinalIgnoreCase)), result.Output);
    }

    [TestMethod]
    [DataRow(false, DisplayName = "EmptyExplicitVsPathFailsInProcess")]
    [DataRow(true, DisplayName = "EmptyExplicitVsPathFailsOutOfProcess")]
    public void ExplicitVsPathWithoutVcComponentsFailsWithoutDiscovery(bool outOfProcess)
    {
        using var fixture = new Fixture();
        var empty = fixture.CreateEmptyVs("EmptyVS");
        fixture.CreateVsLayout("AlternativeVS");
        var project = fixture.CreateToolchainProject();
        var result = fixture.Run(outOfProcess, "--project", project, "-c", "Debug", "-a", "x64",
            "--vs-path", empty, "--logger");
        Assert.AreNotEqual(0, result.ExitCode, result.Output);
        Assert.IsTrue(result.Output.Split('\n').Any(line =>
            line.Contains("error", StringComparison.OrdinalIgnoreCase) &&
            line.Contains("VC", StringComparison.OrdinalIgnoreCase) &&
            line.Contains(empty, StringComparison.OrdinalIgnoreCase)), result.Output);
        Assert.IsFalse(result.Output.Contains("VsWhere:", StringComparison.OrdinalIgnoreCase), result.Output);
        Assert.IsFalse(File.Exists(result.OutputPath), result.Output);
    }

    [TestMethod]
    public void DifferingExplicitInstallationsWarnAndPreservePaths()
    {
        using var fixture = new Fixture();
        var vc = fixture.CreateVsLayout("VcVS");
        var msbuildVs = fixture.CreateVsLayout("MsbuildVS");
        var proxy = fixture.CreateProxyMsBuild(msbuildVs.Root, recognizedVsLayout: true);
        var project = fixture.CreateToolchainProject();
        var result = fixture.Run(false, "--project", project, "-c", "Debug", "-a", "x64", "--format", "rich",
            "--vs-path", msbuildVs.Root, "--msbuild-path", proxy.Path,
            "--vc-targets-path", vc.Targets, "--vc-tools-install-dir", vc.Tools);
        result.AssertSuccess();
        Assert.IsTrue(result.Output.Split('\n').Any(line =>
            line.Contains("warning", StringComparison.OrdinalIgnoreCase) &&
            line.Contains("different", StringComparison.OrdinalIgnoreCase) &&
            line.Contains(vc.Root, StringComparison.OrdinalIgnoreCase) &&
            line.Contains(msbuildVs.Root, StringComparison.OrdinalIgnoreCase)), result.Output);
        Assert.AreEqual("executed", File.ReadAllText(proxy.Marker));
        var entries = result.RichEntries();
        Assert.AreEqual(1, entries.Count, result.Output);
        AssertToolchainArguments(entries[0], vc);
        Assert.IsFalse(entries[0].Arguments.Any(a => a.Contains(msbuildVs.Tools, StringComparison.OrdinalIgnoreCase)), result.Output);
    }

    [TestMethod]
    public void ArbitraryCustomMsbuildPathIsNotInferredAsVsInstallation()
    {
        using var fixture = new Fixture();
        var vc = fixture.CreateVsLayout("VcVS");
        var customRoot = fixture.CreateEmptyVs("CustomToolchain");
        var proxy = fixture.CreateProxyMsBuild(customRoot, recognizedVsLayout: false);
        var project = fixture.CreateToolchainProject();
        var result = fixture.Run(false, "--project", project, "-c", "Debug", "-a", "x64", "--format", "rich",
            "--msbuild-path", proxy.Path, "--vc-targets-path", vc.Targets, "--vc-tools-install-dir", vc.Tools);
        result.AssertSuccess();
        Assert.IsFalse(result.Output.Contains("different Visual Studio installations", StringComparison.OrdinalIgnoreCase), result.Output);
        Assert.AreEqual("executed", File.ReadAllText(proxy.Marker));
        var entries = result.RichEntries();
        Assert.AreEqual(1, entries.Count, result.Output);
        AssertToolchainArguments(entries[0], vc);
    }

    [TestMethod]
    public void RecognizedMsbuildPathInfersInstallationAndVcPaths()
    {
        using var fixture = new Fixture();
        var vs = fixture.CreateVsLayout("InferredVS");
        var proxy = fixture.CreateProxyMsBuild(vs.Root, recognizedVsLayout: true);
        var project = fixture.CreateToolchainProject();
        var result = fixture.Run(false, "--project", project, "-c", "Debug", "-a", "x64", "--format", "rich",
            "--msbuild-path", proxy.Path);
        result.AssertSuccess();
        Assert.AreEqual("executed", File.ReadAllText(proxy.Marker));
        var entries = result.RichEntries();
        Assert.AreEqual(1, entries.Count, result.Output);
        AssertToolchainArguments(entries[0], vs);
    }

    [TestMethod]
    public void CustomMsbuildInVsShapedPathWithoutMarkersIsNotInferred()
    {
        using var fixture = new Fixture();
        var vc = fixture.CreateVsLayout("VcVS");
        var customRoot = fixture.CreateEmptyVs("CustomToolchain");
        var proxy = fixture.CreateProxyMsBuild(customRoot, recognizedVsLayout: true);
        Assert.IsFalse(Directory.Exists(Path.Combine(customRoot, "Common7")));
        Assert.IsFalse(Directory.Exists(Path.Combine(customRoot, "VC")));
        Assert.IsFalse(Directory.Exists(Path.Combine(customRoot, "MSBuild", "Microsoft", "VC")));
        var project = fixture.CreateToolchainProject();
        var result = fixture.Run(false, "--project", project, "-c", "Debug", "-a", "x64", "--format", "rich",
            "--msbuild-path", proxy.Path, "--vc-targets-path", vc.Targets, "--vc-tools-install-dir", vc.Tools);
        result.AssertSuccess();
        Assert.IsFalse(result.Output.Contains("different Visual Studio installations", StringComparison.OrdinalIgnoreCase), result.Output);
        Assert.AreEqual("executed", File.ReadAllText(proxy.Marker));
        var entries = result.RichEntries();
        Assert.AreEqual(1, entries.Count, result.Output);
        AssertToolchainArguments(entries[0], vc);

        // Strict validation stops before launching MSBuild, so logger output does not leave a binlog.
        var diagnostic = fixture.Run(false, "--project", project, "-c", "Unlisted", "-a", "x64", "--strict", "--logger",
            "--msbuild-path", proxy.Path, "--vc-targets-path", vc.Targets, "--vc-tools-install-dir", vc.Tools);
        Assert.AreNotEqual(0, diagnostic.ExitCode, diagnostic.Output);
        StringAssert.Contains(diagnostic.Output, "Visual Studio toolchain: (not selected)");
        Assert.IsFalse(File.Exists(diagnostic.OutputPath), diagnostic.Output);
    }

    private static void AssertToolchainArguments(Entry entry, VsLayout expected)
    {
        Assert.IsTrue(entry.Arguments.Any(a => a.Equals("/DVC_TOOL=" + Path.Combine(expected.Tools, "probe"),
            StringComparison.OrdinalIgnoreCase)), string.Join(" ", entry.Arguments));
        Assert.IsTrue(entry.Arguments.Any(a =>
            a.Equals("/DVC_TARGETS=" + Path.Combine(expected.Targets, "probe"), StringComparison.OrdinalIgnoreCase) ||
            a.Equals("/DCPP_TARGETS=" + Path.Combine(expected.Targets, "probe"), StringComparison.OrdinalIgnoreCase)),
            string.Join(" ", entry.Arguments));
    }

    private sealed record VsLayout(string Root, string Targets, string Tools);
    private sealed record ProxyMsBuild(string Path, string Marker);

    private sealed partial class Fixture
    {
        public string CreateEmptyVs(string name)
        {
            var root = Path.Combine(directory, name);
            Directory.CreateDirectory(root);
            return root;
        }

        public VsLayout CreateVsLayout(string name)
        {
            var root = CreateEmptyVs(name);
            var targets = Path.Combine(root, "MSBuild", "Microsoft", "VC", "v170");
            var tools = Path.Combine(root, "VC", "Tools", "MSVC", "14.40.1");
            Directory.CreateDirectory(targets);
            Directory.CreateDirectory(tools);
            return new VsLayout(root, targets, tools);
        }

        public string CreateToolchainProject()
        {
            var project = Path.Combine(directory, "Toolchain.vcxproj");
            File.WriteAllText(project, """
                <Project xmlns="http://schemas.microsoft.com/developer/msbuild/2003">
                  <ItemGroup Label="ProjectConfigurations">
                    <ProjectConfiguration Include="Debug|x64" />
                  </ItemGroup>
                  <Target Name="ComputeReferenceCLInput" />
                  <Target Name="GetProjectDirectories" />
                  <Target Name="GetClCommandLines" Returns="@(SyntheticCommand)">
                    <ItemGroup>
                      <SyntheticCommand Include="/DVC_TOOL=&quot;$(VCToolsInstallDir)probe&quot; /DVC_TARGETS=&quot;$(VCTargetsPath)probe&quot; /DCPP_TARGETS=&quot;$(MicrosoftBuildCppTasksCommonPath)probe&quot;">
                        <Files>Toolchain.cpp</Files>
                        <WorkingDirectory>$(MSBuildProjectDirectory)</WorkingDirectory>
                        <ToolPath>cl.exe</ToolPath>
                      </SyntheticCommand>
                    </ItemGroup>
                  </Target>
                </Project>
                """);
            File.WriteAllText(Path.Combine(directory, "Toolchain.cpp"), "// Synthetic test input.\n");
            return project;
        }

        public ProxyMsBuild CreateProxyMsBuild(string root, bool recognizedVsLayout)
        {
            var sourceDir = Path.Combine(directory, "ProxySource");
            Directory.CreateDirectory(sourceDir);
            var outputDir = recognizedVsLayout
                ? Path.Combine(root, "MSBuild", "Current", "Bin")
                : Path.Combine(root, "custom", "bin");
            var marker = Path.Combine(directory, "proxy-invoked.txt");
            var project = Path.Combine(sourceDir, "Proxy.csproj");
            var nugetConfig = Path.Combine(sourceDir, "NuGet.Config");
            File.WriteAllText(project, """
                <Project Sdk="Microsoft.NET.Sdk">
                  <PropertyGroup>
                    <OutputType>Exe</OutputType>
                    <TargetFramework>net10.0</TargetFramework>
                    <ImplicitUsings>enable</ImplicitUsings>
                    <AssemblyName>MSBuild</AssemblyName>
                    <UseAppHost>true</UseAppHost>
                  </PropertyGroup>
                </Project>
                """);
            File.WriteAllText(nugetConfig, """
                <configuration><packageSources><clear /></packageSources></configuration>
                """);
            File.WriteAllText(Path.Combine(sourceDir, "Program.cs"), $$"""
                using System.Diagnostics;
                File.WriteAllText({{JsonSerializer.Serialize(marker)}}, "executed");
                var start = new ProcessStartInfo("dotnet") { UseShellExecute = false };
                start.ArgumentList.Add("exec");
                start.ArgumentList.Add({{JsonSerializer.Serialize(FindMsBuild())}});
                foreach (var argument in args) start.ArgumentList.Add(argument);
                using var process = Process.Start(start) ?? throw new Exception("Could not start SDK MSBuild");
                process.WaitForExit();
                return process.ExitCode;
                """);
            var (exit, output) = Execute("dotnet",
                ["build", project, "--configuration", "Debug", "--output", outputDir, "--configfile", nugetConfig, "--nologo"], directory);
            Assert.AreEqual(0, exit, output);
            var executable = Path.Combine(outputDir, "MSBuild.exe");
            Assert.IsTrue(File.Exists(executable), output);
            return new ProxyMsBuild(executable, marker);
        }
    }
}
