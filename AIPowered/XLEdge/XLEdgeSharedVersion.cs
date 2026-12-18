// XLEdgeSharedVersion.cs - solution root
//
// Product version of XLEdge. Linked (not copied) into XLEdge (shell), XLEdge.Addin.Core
// and XLEdge.Build through <Compile Include="..\XLEdgeSharedVersion.cs"> with
// <Link>Properties\XLEdgeSharedVersion.cs</Link>, so a release bumps the version here only.
//
// XLEdge.Contracts, XLEdge.Shared and XLEdge.Loader.Core do NOT use this file: their
// AssemblyVersion is frozen in XLEdgeContractsVersion.cs so that a core-only release
// never changes the identity of the types the shell and the core exchange.
//
// Do not add AssemblyVersion/AssemblyFileVersion to any project's Properties\AssemblyInfo.cs.
using System.Reflection;

[assembly: AssemblyVersion("11.1.2.0")]
[assembly: AssemblyFileVersion("11.1.2.0")]

// Date of the MSI this build belongs to (yyyy-MM-dd). Bump it only for an MSI release, the same day as
// <release_date> in orbit-artifacts.xml; never for a DLL-only release. post_build.ps1 writes it into every
// manifest.json as "requiresInstaller", and the shell compares it with its own value to tell "reload" from
// "install the new MSI" (OISR-23149; GLSense docs/superpowers/specs/2026-12-14-installer-aware-updates-design.md).
[assembly: AssemblyMetadata("InstallerRelease", "2026-12-18")]
