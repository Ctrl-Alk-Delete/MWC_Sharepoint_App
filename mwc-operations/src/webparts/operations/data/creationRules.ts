import { creationFields, type CreateJobDraft, type CreationMetadata, type Estimate } from './creationModels';

export const coreCreationFields = ['Job_x0020_Number', 'Job_x0020_Name', 'Quartz', 'Tax', 'In_x002d_Wall', 'BaseContractAmount'];
export const estimateSuffix = (value: string): string => value.trim().replace(/^EST-/i, '');
export function folderName(draft: CreateJobDraft): string {
  return `${draft.Job_x0020_Number} - ${draft.Job_x0020_Name}`.split('').map(character => /["*:<>?\\/|]/.test(character) || character.charCodeAt(0) < 32 || character.charCodeAt(0) === 127 ? '-' : character).join('').trim().replace(/[. ]+$/, '-');
}
export function creationDefaults(metadata: CreationMetadata): CreateJobDraft {
  return Object.fromEntries(creationFields.map(field => [field, metadata.fields[field].defaultValue])) as CreateJobDraft;
}
export function estimateAddress(estimate: Estimate): Partial<CreateJobDraft> {
  return { Street_x0020_Address: estimate.Street || '', Suite_x0028_s_x0029_: estimate.Suite_x0028_s_x0029_ || '', City: estimate.City || '', State: estimate.State || '', Zip: estimate.ZipCode || '' };
}
function decimalKey(value: string): string {
  const [mantissa, exponent = '0'] = value.toLowerCase().split('e');
  const [whole, fraction = ''] = mantissa.split('.');
  const raw = (whole + fraction).replace(/^0+/, '') || '0';
  const digits = raw.replace(/0+$/, '') || '0';
  return `${digits}:${digits === '0' ? 0 : fraction.length - Number(exponent) - (raw.length - digits.length)}`;
}
export function validateCreation(draft: CreateJobDraft, metadata: CreationMetadata, root: string): void {
  for (const name of creationFields) {
    const field = metadata.fields[name], value = draft[name];
    if (typeof value !== 'string') throw new Error(`Enter ${field.label}.`);
    if ((field.required || coreCreationFields.includes(name)) && !value.trim()) throw new Error(`${field.label} is required.`);
    if (field.readOnly) throw new Error(`${field.label} is read-only. Use the native SharePoint creation form.`);
    if (field.maxLength && value.length > field.maxLength) throw new Error(`${field.label} must be ${field.maxLength} characters or fewer.`);
    if (value && field.choices && !field.choices.includes(value)) throw new Error(`Choose an existing ${field.label}.`);
  }
  if (draft.Job_x0020_Number !== draft.Job_x0020_Number.trim()) throw new Error('Remove surrounding spaces from Job Number.');
  const amount = metadata.fields.BaseContractAmount;
  if (!/^\d+(?:\.\d+)?$/.test(draft.BaseContractAmount) || !Number.isFinite(Number(draft.BaseContractAmount)) || Number(draft.BaseContractAmount) < Math.max(0, amount.minimum ?? 0) || Number(draft.BaseContractAmount) > (amount.maximum ?? Number.MAX_VALUE)) throw new Error('Enter a nonnegative Base Contract Amount within the field limits.');
  if (decimalKey(draft.BaseContractAmount) !== decimalKey(Number(draft.BaseContractAmount).toString())) throw new Error('Base Contract Amount is too large or precise to send without rounding. Review the amount.');
  if (amount.decimals !== undefined && (draft.BaseContractAmount.split('.')[1]?.length || 0) > amount.decimals) throw new Error(`Base Contract Amount allows ${amount.decimals} decimal places.`);
  const name = folderName(draft);
  if (name.length > 255 || `${root}/${name}`.length > 400) throw new Error('The generated folder path is too long. Shorten Job Name.');
  if (/^~\$|_vti_/i.test(name) || /^(CON|PRN|AUX|NUL|COM[0-9]|LPT[0-9])(?:\.|$)/i.test(name)) throw new Error('The generated folder name is reserved. Change Job Name or Job Number.');
}
// SharePoint's existing REST contract requires null to clear optional fields.
// eslint-disable-next-line @rushstack/no-new-null
export function creationValues(draft: CreateJobDraft): Record<string, string | number | null> {
  return { ...Object.fromEntries(creationFields.map(field => [field, field === 'BaseContractAmount' ? Number(draft[field]) : draft[field] || null])), Status: '1 Drafting' };
}
