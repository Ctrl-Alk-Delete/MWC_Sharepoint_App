// Synthetic creation data shared by the local preview only. Never deployed.
import { creationFields, type CreationMetadata, type Estimate } from '../src/webparts/operations/data/creationModels';
import { defaultConfig } from '../src/webparts/operations/data/defaultConfig';
const labels = ['Job Number', 'Job Name', 'Quartz', 'Tax', 'In-Walls', 'Base Contract Amount', 'Street Address', 'Suite(s)', 'City', 'State', 'ZIP'];
export const creationMetadata: CreationMetadata = {
  permissions: { High: '0', Low: '15' }, estimateAvailable: true,
  fields: Object.fromEntries(creationFields.map((name, index) => [name, { label: labels[index], required: index < 6, readOnly: false, defaultValue: name === 'State' ? 'IL' : '', maxLength: name === 'Job_x0020_Number' ? 7 : 255, ...(name === 'Quartz' ? { choices: ['No', 'Quartz'] } : name === 'Tax' ? { choices: ['No Tax', 'Tax'] } : name === 'In_x002d_Wall' ? { choices: ['No', 'In-Wall Brackets'] } : {}) }])) as CreationMetadata['fields']
};
export const estimates: Estimate[] = [1, 2].map(Id => ({ Id, ProjectNumber: `EST-00${Id}`, FileRef: `${defaultConfig.estimatesRoot}/EST-00${Id} Sample`, FileDirRef: defaultConfig.estimatesRoot!, FileLeafRef: `EST-00${Id} Sample`, ContentTypeId: defaultConfig.estimateContentTypeId!, FSObjType: 1, Status: 'Completed', Street: '100 Main Street', City: 'Chicago', State: 'IL', ZipCode: '60601', EffectiveBasePermissions: { High: '0', Low: '15' }, 'odata.etag': '"1"' }));
