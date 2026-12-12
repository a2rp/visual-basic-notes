# Chapter 038: Performance, Publishing, and Deployment

An application is ready for users only when it behaves reliably in its target environment. Performance work should begin with measurement, not guesses. Publishing packages the application for a deployment model, and deployment makes sure users can run it and receive updates. This chapter covers a practical workflow for measuring, publishing, and verifying a Visual Basic .NET application.

## Learning goals

You will profile a slow path, understand Release builds, compare framework-dependent and self-contained publishing, publish for a target runtime, understand single-file and trimming tradeoffs, and verify a release on a clean machine.

## 1. Measure before optimizing

First identify what users experience: slow startup, a delayed screen, high memory usage, or a slow report. Reproduce the issue with representative data. Use a profiler or benchmark to find the work consuming time. A stopwatch around one operation can be a clue, but it is not a reliable benchmark by itself because machine load, JIT compilation, caches, and background work affect results.

Optimize the measured bottleneck. Check algorithm complexity before micro-optimizing syntax. Repeatedly searching a large list may be more expensive than choosing a dictionary; fetching a row at a time from a database may be worse than fixing the query. Avoid caching unless you understand invalidation and memory use.

For repeatable microbenchmarks, tools such as BenchmarkDotNet can warm up code and collect multiple measurements. For whole-application behavior, use Visual Studio profiling tools and real workloads. Never publish performance claims from one unrepeatable run.

## 2. Debug and Release builds

Debug builds preserve information useful for stepping through code and may disable some optimizations. Release builds optimize code and are the normal starting point for deployment. Always test Release output because build configuration can affect behavior and performance.

Use symbols (PDB files) and source commit information so production failures can be diagnosed. Do not remove all diagnostic data merely to make a package smaller. Keep private symbols protected if they could expose implementation details, but retain them in a secure symbol store.

## 3. Publish instead of copying build output

`dotnet publish` prepares application files for deployment. `dotnet build` creates build output for development; publish applies deployment settings and collects required files:

```text
dotnet publish -c Release
```

The result is placed under a publish output directory. Use the exact target framework and runtime identifier required by the destination. A Windows app should be published for a Windows runtime architecture such as `win-x64` or `win-arm64`; do not assume an artifact built on one OS can run everywhere.

Keep deployment artifacts separate from source and do not commit generated build output unless the project’s release process explicitly requires it. Rebuild from a known source revision in CI for a traceable release.

## 4. Framework-dependent versus self-contained

A framework-dependent deployment includes the application and expects the appropriate .NET runtime to be installed on the target system. It is usually smaller, and the platform’s runtime can receive security updates independently. Confirm the required runtime version is available where users will run the app.

A self-contained deployment includes the .NET runtime for a chosen target platform. It can run without a separately installed runtime, but the package is larger and must be republished to pick up runtime security updates. Specify the runtime identifier explicitly and test the result on the target OS and architecture.

These are deployment choices, not “debug vs release” choices. The right option depends on installation rights, update strategy, size, and who maintains runtime patches.

## 5. Single-file and trimming options

Single-file publishing bundles application files into one executable-like output for a target platform. It can simplify distribution, but native libraries or data files may still be handled separately or extracted at runtime. Test startup, file access, antivirus behavior, and update procedures.

Trimming removes code the linker determines is unused, but reflection, dynamic loading, serializers, and framework features may require code the trimmer cannot see. Use trimming only when supported by the target application and dependencies, review warnings, and test all features in the published artifact. A successful build does not prove that trimmed runtime behavior is complete.

## 6. Publishing commands and profiles

A framework-dependent publish can use:

```text
dotnet publish -c Release -r win-x64 --self-contained false
```

A self-contained publish can use:

```text
dotnet publish -c Release -r win-x64 --self-contained true
```

Exact SDK defaults can change, so state important options explicitly and check the current documentation for your SDK. Visual Studio publish profiles store target and deployment settings for repeatable publishing. Protect credentials used by a profile; avoid committing secrets.

For Windows desktop apps, choose an installer or deployment mechanism that fits your audience. A copied folder can be suitable for internal use; broader distribution may need installation, shortcuts, prerequisite checks, signing, and an update path.

## 7. Verify the release package

Test the published directory, not only the IDE’s development output. Verify:

- The program starts on a clean machine with the expected runtime setup.
- Configuration files and required assets are present.
- Database and API endpoints point to the intended environment.
- Logs and data are written to appropriate user or application directories.
- Permissions are least-privilege and no secrets are embedded in the package.
- The app can upgrade safely and users know how to report failures.

Run smoke tests on the actual target operating system and architecture. A package that builds on a developer machine may still rely on an undeclared file, environment variable, runtime, or permission.

## 8. Updates and support

Every deployment needs a plan for updates, rollback, and support. Self-contained deployments need runtime security updates from the application publisher. Framework-dependent deployments rely on the host runtime being serviced. Monitor dependency advisories and build new artifacts from trusted sources.

Use a version number and release notes. Keep a reproducible build pipeline and record the source revision and package checksums. Sign releases where the platform and distribution model support it. Make error reporting useful while protecting user privacy.

## Complete example: publish a console app

From the directory containing the project file, build and publish a Release artifact for a Windows x64 target:

```text
dotnet restore
dotnet test -c Release
dotnet publish -c Release -r win-x64 --self-contained false
```

Then inspect the generated `bin/Release/<target-framework>/win-x64/publish/` directory, copy it to a clean Windows test machine with the required .NET runtime, and run the application. For a self-contained package, repeat with `--self-contained true`, confirm the larger output is expected, and retest without installing the .NET runtime separately.

Do not treat a successful test run as a release approval by itself. Also verify environment settings, migration steps, file paths, logging, and recovery behavior.

## Exercises

1. Why should optimization begin with measurement?
2. What does `dotnet publish` add beyond a development build?
3. What must be available for a framework-dependent application to run?
4. What is a tradeoff of self-contained publishing?
5. Why can trimming break a feature that uses reflection?
6. Why test the published artifact on a clean machine?

### Exercise answers

1. It identifies the real bottleneck and prevents spending effort on irrelevant changes.
2. It prepares a deployment output using target and publishing settings, collecting required runtime and application assets.
3. A compatible .NET runtime version and target platform.
4. The package is larger and the publisher must rebuild and distribute runtime security updates.
5. The trimmer may not detect dynamically accessed code and remove it as apparently unused.
6. A developer machine may have hidden runtime, files, permissions, or settings that the real target lacks.

## Challenge: release checklist

For a Windows desktop app, choose a target architecture and deployment model. Write a checklist covering build configuration, tests, publish command, runtime prerequisites, configuration, secrets, clean-machine validation, signing or installer needs, and update ownership.

### Sample answer

1. Build Release and run unit tests.
2. Publish for the actual Windows architecture; explicitly set self-contained mode.
3. Confirm whether users install the .NET runtime or receive it in the package.
4. Keep production endpoints and secrets outside source code and the artifact.
5. Install and launch on a clean Windows test machine, then test core workflows and logs.
6. Use an installer or managed deployment method, sign where appropriate, and document rollback.
7. Assign an owner to monitor dependency and runtime security updates and publish future releases.

The exact command and installer depend on the application. Test the actual package that users will receive.

## Key takeaways

- Measure bottlenecks before optimizing and validate performance claims repeatably.
- Publish a Release build for a defined OS and architecture.
- Framework-dependent deployments need a compatible installed runtime; self-contained ones are larger and require publisher-managed runtime updates.
- Single-file and trimming features need end-to-end testing, especially with reflection and native dependencies.
- Test the actual published artifact on a clean target machine.
- Plan security updates, signing, installation, rollback, and support before release.

## References

- [.NET application publishing overview](https://learn.microsoft.com/dotnet/core/deploying/)
- [Single-file deployment](https://learn.microsoft.com/dotnet/core/deploying/single-file/)
- [Trim self-contained applications](https://learn.microsoft.com/dotnet/core/deploying/trimming/trim-self-contained)
- [BenchmarkDotNet](https://benchmarkdotnet.org/)
