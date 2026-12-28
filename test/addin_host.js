/* The C# code of the add-in in the place of chrome.webview: on a made-up Excel (addin/test), or with real on an Excel of its own (addin/test-excel). Needs the .NET SDK */
const { spawnSync, spawn } = require('child_process'), path = require('path'), readline = require('readline');
module.exports = (real, comma) => {
  const project = path.join(__dirname, real ? '../addin/test-excel' : '../addin/test');
  const built = spawnSync('dotnet', ['build', project, '-c', 'Release', '-v', 'q', '-nologo'], { encoding: 'utf8' });
  if (built.status) { console.log(built.stdout, built.stderr); process.exit(1); }
  const addin = real ? spawn(path.join(project, 'bin/Release/net48/RealExcel.exe'), comma ? ['comma'] : [], { stdio: ['pipe', 'pipe', 'inherit'] })
    : spawn('dotnet', [path.join(project, 'bin/Release/net10.0/Test.dll')], { stdio: ['pipe', 'pipe', 'inherit'] });
  let hear = () => {};
  readline.createInterface({ input: addin.stdout }).on('line', data => hear({ data }));
  const tell = line => addin.stdin.write(line + '\n');
  return { tell, close: () => new Promise(ok => { addin.on('exit', ok); addin.stdin.end(); }), webview: { addEventListener: (_, f) => { hear = f; }, postMessage: tell } };
};
