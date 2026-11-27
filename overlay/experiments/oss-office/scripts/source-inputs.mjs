import ts from 'typescript';
import { mkdir, writeFile } from 'node:fs/promises';
import { resolve, relative } from 'node:path';
import { fileURLToPath } from 'node:url';

const application = fileURLToPath(new URL('../', import.meta.url));
const repository = resolve(application, '../..');
const product = resolve(repository, 'apps/workspace/server/src');
const configFile = ts.readConfigFile(resolve(application, 'tsconfig.json'), ts.sys.readFile);
if (configFile.error) throw new Error(ts.flattenDiagnosticMessageText(configFile.error.messageText, '\n'));
const config = ts.parseJsonConfigFileContent(configFile.config, ts.sys, application);
const program = ts.createProgram(config.fileNames, config.options);
const productFiles = program.getSourceFiles().map(file => resolve(file.fileName))
  .filter(file => file.startsWith(`${product}/`) || file.startsWith(`${product}\\`))
  .map(file => relative(repository, file).replaceAll('\\', '/')).sort();
if (!productFiles.length || productFiles.some(file => file.includes('/integrations/univer/'))) {
  throw new Error('Unexpected product source closure.');
}
await mkdir(resolve(application, '.verification'), { recursive: true });
await writeFile(resolve(application, '.verification/source-inputs.json'), JSON.stringify({ productFiles }, null, 2)+'\n');
console.log(`Standalone source closure: ${productFiles.length} product files, no original content runtime.`);
