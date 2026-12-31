import { detectSourceFormat, getSharedTargets, MERGEABLE } from './formatters';

export type ToolId = 'merge' | 'split' | 'compress' | 'convert' | 'protect';

/** The tools that can take all of these files together. */
export function toolsFor(files: { name: string; type: string }[]): ToolId[] {
  const formats = files.map((file) => detectSourceFormat(file.name, file.type)).filter((format) => format !== null);
  if (formats.length === 0 || formats.length < files.length) return [];
  const allPdf = formats.every((format) => format === 'pdf');
  const onePdf = allPdf && formats.length === 1;
  return (['merge', 'split', 'compress', 'convert', 'protect'] as const).filter((tool) => {
    if (tool === 'merge') return formats.every((format) => MERGEABLE.includes(format));
    if (tool === 'convert') return getSharedTargets(formats).length > 0;
    return tool === 'compress' ? allPdf : onePdf;
  });
}
