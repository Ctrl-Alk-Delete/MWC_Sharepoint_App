import * as React from 'react';

const paths: Record<string, string> = {
  repeat: 'M4 8h13l-3-3m3 3-3 3M20 16H7l3 3m-3-3 3-3',
  pencil: 'm5 15 10-10 4 4L9 19H5v-4m8-8 4 4',
  eye: 'M2 12s4-7 10-7 10 7 10 7-4 7-10 7S2 12 2 12m7 0a3 3 0 1 0 6 0 3 3 0 1 0-6 0',
  revise: 'M5 9a8 8 0 1 1 0 7M5 4v6h6',
  ruler: 'm3 15 12-12 6 6L9 21 3 15m10-9 3 3m-6 0 2 2m-5 1 3 3',
  gears: 'M9 3h6l1 4 4 1v8l-4 1-1 4H9l-1-4-4-1V8l4-1 1-4m0 9a3 3 0 1 0 6 0 3 3 0 1 0-6 0',
  check: 'm5 12 4 4L19 6',
  question: 'M9 8a3 3 0 1 1 5 2l-2 2v2m0 3v1',
  invoice: 'M5 3h14v18l-3-2-4 2-4-2-3 2V3m4 5h6m-6 4h6m-6 4h4',
  receipt: 'M5 3h14v18H5V3m4 5h6m-6 4h6m-6 4h6',
  plan: 'M4 4h16v16H4V4m0 7h9V4m0 7v9m0-4h7',
  image: 'M3 4h18v16H3V4m0 12 6-6 5 5 3-3 4 4M7 7h1',
  submit: 'M5 3h14v18H5V3m4 10 3-3 3 3m-3-3v8'
};
const statuses: Record<string, [string, string]> = {
  '0 Recurring': ['slate', 'repeat'], '1 Drafting': ['blue', 'pencil'], '2 Out For Review': ['gold', 'eye'],
  '2.1 Revise & Resubmit': ['purple', 'revise'], '3 Need To Measure': ['teal', 'ruler'],
  '4 Production': ['green', 'gears'], '5 Complete': ['complete', 'check']
};
const documents: Record<string, [string, string]> = {
  'AP - Accounts Payable': ['red', 'invoice'], 'AR - Accounts Receivable': ['teal', 'receipt'],
  'Change Order': ['gold', 'repeat'], 'Approved Shop Drawings': ['green', 'check'],
  'Architectural Drawings': ['blue', 'plan'], 'Field Dimensions': ['purple', 'ruler'],
  Photos: ['cyan', 'image'], Submittals: ['indigo', 'submit']
};
export default function ChoiceBadge({ value, kind = 'status' }: { value?: string; kind?: 'status' | 'document' | 'drafter' }): React.ReactElement {
  if (kind === 'drafter') {
    const unassigned = !value?.trim() || value === 'Not Assigned';
    return <span className={`choiceBadge drafterBadge ${unassigned ? 'tone-red' : 'tone-drafter'}`}><span>{unassigned ? 'Not Assigned' : value}</span></span>;
  }
  const [tone, icon] = (kind === 'status' ? statuses : documents)[value || ''] || ['neutral', 'question'];
  return <span className={`choiceBadge tone-${tone}`}><svg viewBox="0 0 24 24" aria-hidden="true" focusable="false"><path d={paths[icon]} /></svg><span>{value || 'Not set'}</span></span>;
}
