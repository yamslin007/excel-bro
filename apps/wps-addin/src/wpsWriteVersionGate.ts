import capabilities from "../../../config/capabilities.json";

export type WpsWriteVersionStatus = "verified" | "development" | "blocked";
export type WpsHostBuildEvidence = { build?: unknown; operatingSystem?: unknown };

export function wpsHostBuildEvidence(application: { Build?: unknown; OperatingSystem?: unknown }): WpsHostBuildEvidence {
  // Unsupported host properties can throw through the JSAPI proxy.
  try { return { build: application.Build, operatingSystem: application.OperatingSystem }; }
  catch { return {}; }
}

export function wpsApplicationWriteVersionStatus(
  application: { Version?: string; Build?: unknown; OperatingSystem?: unknown },
  development = import.meta.env.DEV
): WpsWriteVersionStatus {
  return wpsWriteVersionStatus(application.Version, development, wpsHostBuildEvidence(application));
}

function matchesVersionPrefix(version: string, prefix: string): boolean {
  return version === prefix || version.startsWith(`${prefix}.`);
}

/**
 * Application.Version is the JSAPI-reported ET version, not the installation
 * directory's product version. A production host must match the observed
 * version, build and platform together; a broad "12.0" prefix is insufficient.
 */
export function wpsWriteVersionStatus(
  hostVersion: string | null | undefined,
  development = import.meta.env.DEV,
  evidence: WpsHostBuildEvidence = {}
): WpsWriteVersionStatus {
  const version = (hostVersion ?? "").trim();
  if (!version) return "blocked";
  const buildText = typeof evidence.build === "number" || typeof evidence.build === "string" ? String(evidence.build) : "";
  const build = /^\d+(?:\.0)?$/.test(buildText) ? Number(buildText) : NaN;
  if (capabilities.wpsWrite.verifiedHosts.some(host => host.version === version && host.build === build &&
    host.operatingSystem === evidence.operatingSystem)) return "verified";
  if (capabilities.wpsWrite.verifiedVersionPrefixes.some((prefix) =>
    matchesVersionPrefix(version, prefix)
  )) return "verified";
  if (development && capabilities.wpsWrite.developmentVersionPrefixes.some((prefix) =>
    matchesVersionPrefix(version, prefix)
  )) return "development";
  return "blocked";
}
