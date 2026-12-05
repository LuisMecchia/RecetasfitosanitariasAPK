// Genera el proyecto TWA (Android) de la app Combustible con Bubblewrap y compila un APK sin firmar.
const path = require('path');
const fs = require('fs');
const { TwaManifest, TwaGenerator, ConsoleLog, Config, JdkHelper, AndroidSdkTools, GradleWrapper } = require('@bubblewrap/core');

(async () => {
  const log = new ConsoleLog('build');
  const url = 'https://luismecchia.github.io/RecetasfitosanitariasAPK/combustible/manifest.json';
  const m = await TwaManifest.fromWebManifest(url);
  m.packageId = 'io.github.luismecchia.combustible';
  m.name = 'Combustible Mecchia Hnos';
  m.launcherName = 'Combustible';
  m.appVersionCode = parseInt(process.env.VERSION_CODE || '1', 10);
  m.appVersionName = process.env.VERSION_NAME || '1.0.0';
  m.signingKey = { path: './firma.keystore', alias: 'combustible' };
  m.enableNotifications = false;
  console.log(JSON.stringify(m.toJson ? m.toJson() : m, null, 1));
  const dir = path.resolve('twa');
  fs.mkdirSync(dir, { recursive: true });
  await new TwaGenerator().createTwaProject(dir, m, log);
  const config = new Config(process.env.JAVA_HOME_17_X64, process.env.ANDROID_SDK_ROOT || process.env.ANDROID_HOME);
  const jdk = new JdkHelper(process, config);
  const sdk = await AndroidSdkTools.create(process, config, jdk, log);
  if (!(await sdk.checkBuildTools())) await sdk.installBuildTools();
  await new GradleWrapper(process, sdk, dir).assembleRelease();
  const out = path.join(dir, 'app/build/outputs/apk/release/app-release-unsigned.apk');
  await sdk.zipalign(out, path.resolve('combustible-unsigned-aligned.apk'));
  console.log('OK', sdk.getAndroidHome());
})().catch(e => { console.error(e); process.exit(1); });
