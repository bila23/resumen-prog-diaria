/**
 * Firma ad-hoc la app de macOS después de empaquetar.
 *
 * macOS (especialmente Apple Silicon) no ejecuta binarios sin firma alguna.
 * Sin certificado de Apple Developer, una firma ad-hoc ("-") es suficiente
 * para que la app corra localmente (el usuario solo hace clic derecho → Abrir
 * la primera vez, por Gatekeeper).
 *
 * IMPORTANTE: en builds universales NO se firman los empaquetados por
 * arquitectura (dist/*-temp): si se firman, la fusión universal falla porque
 * los CodeResources de cada arquitectura dejan de coincidir. Solo se firma
 * el resultado final.
 */
const { execSync } = require("child_process");

function firmar(appPath) {
  console.log(`  • firma ad-hoc  ${appPath}`);
  execSync(`codesign --force --deep --sign - "${appPath}"`, { stdio: "inherit" });
}

exports.default = async function afterPack(context) {
  if (context.electronPlatformName !== "darwin") return;
  if (context.appOutDir.includes("-temp")) return; // build intermedio por arquitectura
  const appName = context.packager.appInfo.productFilename;
  firmar(`${context.appOutDir}/${appName}.app`);
};
