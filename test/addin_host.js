/* The C# code of the add-in on a made-up Excel (addin/test), in the place of chrome.webview. Needs the .NET SDK */
const { spawnSync, spawn } = require('child_process'), path = require('path'), readline = require('readline');
const project = path.join(__dirname, '../addin/test');
const built = spawnSync('dotnet', ['build', project, '-c', 'Release', '-v', 'q', '-nologo'], { encoding: 'utf8' });
if (built.status) { console.log(built.stdout, built.stderr); process.exit(1); }
const addin = spawn('dotnet', [path.join(project, 'bin/Release/net10.0/Test.dll')], { stdio: ['pipe', 'pipe', 'inherit'] });
let hear = () => {};
readline.createInterface({ input: addin.stdout }).on('line', data => hear({ data }));
const tell = line => addin.stdin.write(line + '\n');
module.exports = { tell, webview: { addEventListener: (_, f) => { hear = f; }, postMessage: tell } };
