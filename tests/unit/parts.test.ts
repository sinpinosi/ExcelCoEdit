import { describe, expect, it } from 'vitest';
import { graphicUris, relRefs } from '../../src/core/parts';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

describe('relRefs', () => {
  it('外側で関係の名前空間に結んだ接頭辞の属性だけを拾う', () => {
    expect(relRefs('<a:blip r:embed="rId1" a:x="y"/><c:chart r:id="rId2"/>', { 'xmlns:r': R, 'xmlns:a': 'urn:a' })).toEqual(['rId1', 'rId2']);
  });
  it('アンカーの中の宣言・別の接頭辞・単引用符も扱う', () => {
    expect(relRefs(`<a:blip xmlns:q='${R}' q:link='rId5'/>`, {})).toEqual(['rId5']);
  });
  it('関係の名前空間でない接頭辞は拾わない', () => {
    expect(relRefs('<a:blip r:embed="rId1"/>', { 'xmlns:r': 'urn:other' })).toEqual([]);
  });
});

describe('graphicUris', () => {
  it('graphicData の uri を引用符に関係なく返す', () => {
    expect(graphicUris(`<a:graphicData uri="u1"/><graphicData  uri='u2'>`)).toEqual(['u1', 'u2']);
  });
});
