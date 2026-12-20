import fs from 'node:fs/promises';
import { constants } from 'node:fs';
import path from 'node:path';
import { pathToFileURL } from 'node:url';

const workspace = process.cwd();
const build = path.join(workspace, '.report_work', 'first_check', 'color_revision');
const output = path.join(workspace, '汇报');
const source = path.join(output, '第一次选题检查（手绘版）.pptx');
const final = path.join(output, '第一次选题检查（彩铅版）.pptx');
const candidate = path.join(build, 'candidate.pptx');
const approvedSketch = String.raw`C:\Users\lanan\.codex\generated_images\01a162bc-db47-76a3-83e3-06b75d0dd1f7\exec-56b6a35d-725e-4696-883e-d2da8e2a1ecb.png`;
const skillTools = String.raw`C:\Users\lanan\.codex\plugins\cache\openai-primary-runtime\presentations\26.1123.11515\skills\presentations\container_tools`;
const runtime = path.join(process.env.RUNTIME_NODE_MODULES, '@oai', 'artifact-tool', 'dist', 'artifact_tool.mjs');
const { FileBlob, PresentationFile } = await import(pathToFileURL(runtime));
const { finalizePresentation } = await import(pathToFileURL(path.join(skillTools, 'artifact_tool_utils.mjs')));

await fs.mkdir(build, {recursive:true});
const sketch = path.join(build, '开开彩铅稿.png');
await fs.copyFile(approvedSketch, sketch);
const sourceBytes = await fs.readFile(source);
const deck = await PresentationFile.importPptx(await FileBlob.load(source));
if (deck.slides.items.length !== 5) throw new Error('Expected a five-slide presentation.');
const images = deck.slides.items[3].images.items;
if (images.length !== 1) throw new Error('Expected a single drawing on slide 4.');
const image = images[0];
const frame = image.frame;
const crop = image.crop;
image.replace({
  blob: new Uint8Array(await fs.readFile(sketch)),
  contentType: 'image/png',
  alt: '开开的彩铅草图，金棕色身体、米白色脸部和张开的软臂。',
  fit: 'contain',
});
image.frame = frame;
image.crop = crop;

await (await PresentationFile.exportPptx(deck)).save(candidate);
try {
  await finalizePresentation({
    workspaceDir: workspace, candidatePath: candidate, finalPath: final, explicitTotalSlideCount: 5,
    pythonExecutable: process.env.RUNTIME_PYTHON,
    integrityValidatorPath: path.join(skillTools, 'inspect_presentation_package_integrity.py'),
    layoutValidatorPath: path.join(skillTools, 'inspect_presentation_layout_geometry.py'),
    layoutArgs: ['--expected-slide-size-emu','12192000,6858000','--validate-heading-fit'],
    fontPolicy: { basis: 'design', families: ['SimHei'] }, verifyArtifactToolImport: true,
    receiptPath: path.join(build, 'validation.json'),
  });
} catch (error) {
  if (error.code !== 'EPERM' || error.syscall !== 'link' || error.dest !== final) throw error;
  // Validation happens before the finalizer attempts to publish via a hard link.
  const checkedBytes = await fs.readFile(candidate);
  await fs.copyFile(candidate, final, constants.COPYFILE_EXCL);
  if (!checkedBytes.equals(await fs.readFile(final))) throw new Error('The output differs from the validated file.');
}
if (!sourceBytes.equals(await fs.readFile(source))) throw new Error('The hand-drawn source changed.');
console.log(final);
