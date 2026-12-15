import { buildTree } from './StudyGuideTree';

const f = (path: string): { path: string; fileRef: string; fileType: string } => ({
  path,
  fileRef: `/sites/liber/Natuurkunde/Vakinhoud/${path}`,
  fileType: path.substring(path.lastIndexOf('.') + 1)
});

describe('buildTree (studiewijzers)', () => {
  test('bestanden in de root en geneste mappen', () => {
    const tree = buildTree([f('Leerlijn.pdf'), f('Leerjaar 1/Studiewijzer.docx'), f('Leerjaar 1/Toetsen/PTA.xlsx'), f('Leerjaar 2/SW.docx')]);
    expect(tree.files.map(x => x.path)).toEqual(['Leerlijn.pdf']);
    expect(Array.from(tree.folders.keys())).toEqual(['Leerjaar 1', 'Leerjaar 2']);
    const jaar1 = tree.folders.get('Leerjaar 1')!;
    expect(jaar1.files.map(x => x.path)).toEqual(['Leerjaar 1/Studiewijzer.docx']);
    expect(jaar1.folders.get('Toetsen')!.files.map(x => x.path)).toEqual(['Leerjaar 1/Toetsen/PTA.xlsx']);
  });

  test('leeg', () => {
    const tree = buildTree([]);
    expect(tree.files).toHaveLength(0);
    expect(tree.folders.size).toBe(0);
  });
});
