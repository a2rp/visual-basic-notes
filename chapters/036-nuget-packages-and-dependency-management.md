# Chapter 036: NuGet Packages and Dependency Management

NuGet is the package manager for .NET. A package can provide a library, analyzer, build tool, or other reusable component. Good dependency management makes projects reproducible and helps reduce supply-chain risk. This chapter covers package references, restore, versions, feeds, and security checks.

## Learning goals

You will understand NuGet packages, add a `PackageReference`, restore and update dependencies, use lock files and central version management, inspect package sources, and review vulnerabilities and licensing.

## 1. What a NuGet package contains

A NuGet package (`.nupkg`) is an archive containing assemblies, metadata, and sometimes build assets or content. The package metadata identifies its ID, version, authors, license, dependencies, and target frameworks. A package can depend on other packages, so adding one reference may bring in a dependency graph.

Prefer packages from trusted publishers and official sources. Check ownership, release history, supported frameworks, repository activity, license, and security advisories. Avoid adding a package for a tiny helper that is easy to write safely, but do not reimplement a complex cryptographic or standards-based library casually.

## 2. Add a package reference

SDK-style projects record dependencies in the `.vbproj` file using `PackageReference`:

```xml
<ItemGroup>
  <PackageReference Include="Newtonsoft.Json" Version="13.0.3" />
</ItemGroup>
```

You can add a dependency from Visual Studio’s NuGet interface or a supported .NET CLI command. For example:

```text
dotnet add package Newtonsoft.Json --version 13.0.3
```

Check `dotnet --help` for the syntax supported by your installed SDK. Adding a package changes the project manifest; restore downloads the package and its dependencies to a local cache. Build and test after adding it, and commit the project-file change so others can restore the same dependency.

Do not commit the machine-wide global package cache. It can be recreated by restore and differs by operating system and user.

## 3. Restore and understand dependency resolution

Restore resolves package references for the project’s target frameworks and available package sources. `dotnet build`, `dotnet test`, and other commands generally restore implicitly. A separate `dotnet restore` is useful in continuous integration or when you want to see dependency resolution explicitly.

The `obj/project.assets.json` file records resolved assets for the current project and environment. It is generated output and normally should not be committed. When restore fails, inspect the package ID, version, target framework, source configuration, and network or authentication errors. Do not solve a restore problem by downloading arbitrary DLLs from untrusted sites.

## 4. Choose versions deliberately

Package versions use semantic versioning conventions such as major, minor, and patch. A patch update is usually intended to fix bugs without changing public behavior; a major version may introduce breaking changes. These conventions are guidance, not a guarantee. Read release notes and test upgrades.

Avoid floating versions for production builds when reproducibility matters. Pin or centrally manage versions, then update them deliberately. A direct dependency can also bring transitive dependencies, whose versions may be resolved according to NuGet’s rules. Inspect the full dependency graph when security or compatibility matters.

Central Package Management can store package versions in `Directory.Packages.props` so multiple projects share one version definition:

```xml
<Project>
  <ItemGroup>
    <PackageVersion Include="Newtonsoft.Json" Version="13.0.3" />
  </ItemGroup>
</Project>
```

Projects then reference the package without repeating the version. Use central management when a solution has several projects; for one small project, a local `PackageReference` is simpler.

## 5. Lock files and reproducible restores

`packages.lock.json` records the resolved dependency graph, including transitive versions. Enable lock-file generation with the project’s NuGet settings and use locked restore mode in CI when exact repeatability is important. A lock file does not remove the need to update dependencies; it makes changes visible and reviewable.

When upgrading a package, update the lock file intentionally, inspect the diff, and run tests. Do not manually edit generated lock data unless a documented workflow requires it. A lock file’s value depends on restoring with consistent package sources and project settings.

## 6. Package sources and configuration

NuGet uses configured package feeds such as nuget.org or private organizational feeds. Sources can be configured in `NuGet.Config` files at several scopes. Review source configuration before trusting a package restore. In enterprise environments, use approved feeds and package-source mapping so package IDs resolve only from allowed sources.

Private feeds may require authentication. Store credentials using supported secure credential providers or secret storage; do not commit passwords or personal access tokens in a checked-in `NuGet.Config`. A project can include nonsecret source configuration when that is the team’s policy, but source trust still matters.

## 7. Audit dependencies and licenses

NuGet package auditing can report known vulnerabilities during restore. Review findings, identify which direct or transitive package is affected, and follow the advisory for a patched version or mitigation. A package without a known vulnerability today can still become vulnerable later, so run audits regularly in CI.

Check licenses before distribution. The package’s license metadata is useful but should be verified against its actual license and organizational policy. Keep a software bill of materials or dependency inventory when the project requires one. Security updates should be tested promptly; do not leave high-risk dependencies unreviewed.

## 8. Remove and update packages safely

When removing a package, search for its namespaces and build targets to ensure the project no longer depends on it. Remove unused direct references, restore, build, and run tests. A package may be transitive through another dependency, so removing the direct reference might not remove its assembly from the output.

Use Visual Studio’s package manager or CLI tooling to update packages. Review breaking changes, deprecations, and target framework support. Update one group of related dependencies at a time and preserve a working commit before large upgrades.

## Complete example: add and verify a package

Suppose a console project needs a JSON library. First inspect the library’s documentation, license, current support, and package provenance. Add a chosen version with the supported CLI or project-file editor. The resulting project entry might be:

```xml
<ItemGroup>
  <PackageReference Include="Newtonsoft.Json" Version="13.0.3" />
</ItemGroup>
```

Then restore, build, and run tests. Use it from VB:

```vb
Imports Newtonsoft.Json

Public Class Note
    Public Property Title As String
End Class

Dim note As New Note With {.Title = "NuGet"}
Dim json As String = JsonConvert.SerializeObject(note)
Console.WriteLine(json)
```

This example uses a fixed version for illustration. Before starting a new project, verify the current supported version and whether the built-in `System.Text.Json` already meets the requirement. Avoid copying old version numbers without checking current package guidance.

## Exercises

1. Where does an SDK-style project record a NuGet dependency?
2. What does restore do?
3. Why should `obj/project.assets.json` normally not be committed?
4. What is a transitive dependency?
5. What problem does a lock file help address?
6. Why should package source credentials not be committed?
7. What should you inspect before distributing an application that uses a package?

### Exercise answers

1. In a `<PackageReference>` entry in the project file, or in central package configuration with an accompanying reference.
2. It resolves dependencies and downloads required package assets from configured sources.
3. It is generated for the current restore environment and can be regenerated from the project and sources.
4. A dependency brought in by another package rather than referenced directly by the project.
5. It records resolved versions for more repeatable, reviewable restores.
6. They are secrets and could grant unauthorized access to private feeds.
7. The package’s license, provenance, security advisories, compatibility, and transitive dependencies.

## Challenge: dependency review checklist

Choose a package your project might use. Create a short review note recording its ID, chosen version, package source, license, supported target framework, direct dependencies, known advisories, and reason it is needed. Decide how your team will update and audit it.

### Sample answer

- **ID/version:** a package ID and a deliberately selected stable version.
- **Source:** an approved feed such as nuget.org or an organization feed.
- **License:** verify package metadata and the license text against distribution policy.
- **Compatibility:** confirm it supports the project’s target framework.
- **Dependencies:** inspect the resolved direct and transitive graph.
- **Security:** run restore audit and review advisories before release.
- **Purpose:** document a concrete capability it supplies and why existing platform APIs are insufficient.
- **Maintenance:** set a cadence for updates and run tests after version changes.

The answer depends on the package and project; the key is to record evidence and an owner rather than adding a dependency without review.

## Key takeaways

- Package references belong in project configuration; restore recreates local package assets.
- Review provenance, compatibility, release history, license, and transitive dependencies.
- Pin or centrally manage versions and consider lock files for repeatable builds.
- Protect feed credentials and configure trusted sources.
- Audit vulnerabilities regularly and update dependencies with tests.
- Remove unused packages and keep dependency decisions reviewable.

## References

- [NuGet PackageReference](https://learn.microsoft.com/nuget/consume-packages/package-references-in-project-files)
- [NuGet package restore](https://learn.microsoft.com/nuget/consume-packages/package-restore)
- [dotnet package add](https://learn.microsoft.com/dotnet/core/tools/dotnet-add-package)
- [NuGet package auditing](https://learn.microsoft.com/nuget/concepts/auditing-packages)
- [Central Package Management](https://learn.microsoft.com/nuget/consume-packages/central-package-management)
