using Microsoft.Build.Construction;
using Microsoft.VisualStudio.SolutionPersistence.Serializer;
using System.Xml.Linq;

namespace MSBuild.CompileCommands.Extractor
{
    /// <summary>
    /// Discovers VC++ projects from solutions and reads project configurations.
    /// Supports .sln, .slnx, and .vcxproj files.
    /// </summary>
    public static class ProjectDiscovery
    {
        public static List<VcProject> GetVcProjectsFromSolution(string solutionPath)
            => GetSolution(solutionPath).Projects;

        public static VcSolution GetSolution(string solutionPath)
        {
            solutionPath = Path.GetFullPath(solutionPath);

            if (!File.Exists(solutionPath))
                throw new FileNotFoundException($"Solution file not found: {solutionPath}");

            if (solutionPath.EndsWith(".slnx", StringComparison.OrdinalIgnoreCase))
                return GetVcProjectsFromSlnx(solutionPath);
            else
                return GetVcProjectsFromSln(solutionPath);
        }

        public static List<string> GetVcProjectPathsFromSolution(string solutionPath) =>
            GetVcProjectsFromSolution(solutionPath).Select(p => p.Path).ToList();

        public static IEnumerable<(VcProject Project, ConfigurationPlatform Configuration)> GetMappedProjects(
            VcSolution solution, string configuration, string platform)
        {
            foreach (var project in solution.Projects)
            {
                var mapped = solution.ResolveConfiguration(project, configuration, platform);
                if (mapped == null)
                {
                    Console.Error.WriteLine($"Warning: No project configuration mapping for '{configuration}|{platform}' in {project.Name}; skipping.");
                    continue;
                }

                yield return (project, mapped);
            }
        }

        private static VcSolution GetVcProjectsFromSln(string solutionPath)
        {
            var solutionFile = SolutionFile.Parse(solutionPath);
            var vcxProjects = new List<VcProject>();

            foreach (var project in solutionFile.ProjectsInOrder)
            {
                if (project.ProjectType == SolutionProjectType.KnownToBeMSBuildFormat &&
                    project.AbsolutePath.EndsWith(".vcxproj", StringComparison.OrdinalIgnoreCase))
                {
                    var configPlatforms = project.ProjectConfigurations.Values
                        .Select(c => new ConfigurationPlatform(c.ConfigurationName, c.PlatformName))
                        .Distinct()
                        .ToArray();

                    vcxProjects.Add(new VcProject(
                        Path: project.AbsolutePath,
                        Name: project.ProjectName,
                        ConfigurationPlatforms: configPlatforms
                    )
                    {
                        SolutionConfigurations = project.ProjectConfigurations.ToDictionary(
                            entry => entry.Key,
                            entry => new ConfigurationPlatform(entry.Value.ConfigurationName, entry.Value.PlatformName),
                            StringComparer.OrdinalIgnoreCase)
                    });
                }
            }

            return new VcSolution(solutionFile.SolutionConfigurations
                .Select(c => new ConfigurationPlatform(c.ConfigurationName, c.PlatformName)).ToArray(), vcxProjects);
        }

        private static VcSolution GetVcProjectsFromSlnx(string solutionPath)
        {
            var solutionDir = Path.GetDirectoryName(solutionPath)!;
            var vcxProjects = new List<VcProject>();
            var solution = SolutionSerializers.SlnXml.OpenAsync(solutionPath, CancellationToken.None).GetAwaiter().GetResult();
            var configurations = solution.BuildTypes
                .SelectMany(c => solution.Platforms.Select(p => new ConfigurationPlatform(c, p)))
                .ToArray();
            foreach (var project in solution.SolutionProjects)
            {
                var relativePath = project.FilePath;
                if (!relativePath.EndsWith(".vcxproj", StringComparison.OrdinalIgnoreCase))
                    continue;

                var absolutePath = Path.GetFullPath(Path.Combine(solutionDir, relativePath));
                var mappings = new Dictionary<string, ConfigurationPlatform>(StringComparer.OrdinalIgnoreCase);
                foreach (var configuration in configurations)
                {
                    var mapped = project.GetProjectConfiguration(configuration.Configuration, configuration.Platform);
                    if (mapped.BuildType != null && mapped.Platform != null)
                        mappings.Add(configuration.ToString(), new ConfigurationPlatform(mapped.BuildType, mapped.Platform));
                }
                vcxProjects.Add(new VcProject(
                    Path: absolutePath,
                    Name: project.ActualDisplayName,
                    ConfigurationPlatforms: mappings.Values.Distinct().ToArray()
                ) { SolutionConfigurations = mappings });
            }

            return new VcSolution(configurations, vcxProjects);
        }

        /// <summary>
        /// Reads ProjectConfiguration items from a .vcxproj file to discover
        /// available configuration/platform pairs.
        /// </summary>
        public static ConfigurationPlatform[] GetProjectConfigurations(string vcxprojPath)
        {
            try
            {
                var doc = XDocument.Load(vcxprojPath);
                var ns = doc.Root?.Name.Namespace ?? XNamespace.None;

                return doc.Descendants(ns + "ProjectConfiguration")
                    .Select(pc =>
                    {
                        // Try Include="Debug|x64" format first
                        var include = pc.Attribute("Include")?.Value;
                        if (include != null && include.Contains('|'))
                        {
                            var parts = include.Split('|', 2);
                            return new ConfigurationPlatform(parts[0], parts[1]);
                        }
                        // Fallback: read child elements
                        var config = pc.Element(ns + "Configuration")?.Value;
                        var platform = pc.Element(ns + "Platform")?.Value;
                        if (config != null && platform != null)
                            return new ConfigurationPlatform(config, platform);
                        return null;
                    })
                    .Where(cp => cp != null)
                    .Cast<ConfigurationPlatform>()
                    .Distinct()
                    .ToArray();
            }
            catch
            {
                return [];
            }
        }

        /// <summary>
        /// Validates that the requested configuration/platform exists.
        /// Returns null if valid, or an error message with available combos if invalid.
        /// </summary>
        public static string? ValidateConfigurationPlatform(
            string projectPath,
            string configuration,
            string platform,
            ConfigurationPlatform[]? knownConfigs = null)
        {
            var configs = knownConfigs ?? GetProjectConfigurations(projectPath);
            if (configs.Length == 0)
                return null; // Cannot validate, no configs found in project

            var match = configs.Any(cp =>
                cp.Configuration.Equals(configuration, StringComparison.OrdinalIgnoreCase) &&
                cp.Platform.Equals(platform, StringComparison.OrdinalIgnoreCase));

            if (match)
                return null;

            var available = string.Join(", ", configs.Select(cp => cp.ToString()));
            return $"Configuration '{configuration}|{platform}' not found in {Path.GetFileName(projectPath)}. Available: {available}";
        }
    }
}
