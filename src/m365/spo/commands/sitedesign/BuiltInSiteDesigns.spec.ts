import assert from 'assert';
import { builtInSiteDesigns, getBuiltInSiteDesignId, getBuiltInSiteDesignTemplateName, getBuiltInSiteDesignTemplateNames } from './BuiltInSiteDesigns.js';

describe('BuiltInSiteDesigns', () => {
  it('returns the id for a known template name', () => {
    assert.strictEqual(getBuiltInSiteDesignId('Event'), '3d5ef50b-88a0-42a7-9fb2-8036009f6f42');
  });

  it('returns undefined for an unknown template name', () => {
    assert.strictEqual(getBuiltInSiteDesignId('Unknown'), undefined);
  });

  it('returns the template name for a known id', () => {
    assert.strictEqual(getBuiltInSiteDesignTemplateName('3d5ef50b-88a0-42a7-9fb2-8036009f6f42'), 'Event');
  });

  it('returns the template name for a known id regardless of casing', () => {
    assert.strictEqual(getBuiltInSiteDesignTemplateName('3D5EF50B-88A0-42A7-9FB2-8036009F6F42'), 'Event');
  });

  it('returns undefined for an unknown id', () => {
    assert.strictEqual(getBuiltInSiteDesignTemplateName('9b142c22-037f-4a7f-9017-e9d8c0e34b99'), undefined);
  });

  it('excludes the All placeholder from the applicable template names', () => {
    const names = getBuiltInSiteDesignTemplateNames();
    assert(!names.includes('All'));
    assert.strictEqual(names.length, builtInSiteDesigns.length - 1);
  });
});
