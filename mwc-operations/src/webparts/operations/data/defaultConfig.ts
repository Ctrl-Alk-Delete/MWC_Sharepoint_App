import type { OperationsConfig } from './models';
// Production metadata from the reviewed export. Replace IDs/paths for a test site.
export const defaultConfig: OperationsConfig = {
  siteUrl: 'https://midwestwc.sharepoint.com/sites/MWC',
  jobsListId: 'aa7d02bd-f6d1-49ae-b302-26b305e61d2f', notesListId: 'c091a9fd-f5a3-4209-9f2c-af2ae9214c0a',
  jobsRoot: '/sites/MWC/Active Projects',
  estimatesListId: '1f366538-6687-4b5e-ac48-010467e0355a',
  estimatesRoot: '/sites/MWC/Estimates',
  estimateContentTypeId: '0x0120D52000459B4833EE2C0F48BA41739A8CDBE2A900999B088ABE9683458FCC22B29346A623',
  jobContentTypeId: '0x0120D5200035D3546C0D86584DBF8984B986ACD0320054CF585CD6D65541A2F395698B0F9A0C',
  homePageUrl: '/sites/MWC/SitePages/Operations-Home.aspx', workspacePageUrl: '/sites/MWC/SitePages/Job-Workspace.aspx',
  workflowLinks: [
    { key: 'estimates', label: 'Estimates', url: '/sites/MWC/Estimates/Forms/AllItems.aspx' },
    { key: 'specifications', label: 'Job Specifications', url: '/sites/MWC/Lists/JobSpecifications/AllItems.aspx', jobField: 'JobNumber' },
    { key: 'orders', label: 'Order Items', url: '/sites/MWC/Lists/OrderList/AllItems.aspx', jobField: 'JobNumber' },
    { key: 'jobContacts', label: 'Job Contacts', url: '/sites/MWC/Lists/Job Contacts/AllItems.aspx', jobField: 'JobNumber' }
  ],
  referenceLinks: [
    { key: 'contacts', label: 'Contact Directory', url: '/sites/MWC/Lists/Contacts/AllItems.aspx' },
    { key: 'contractors', label: 'General Contractors', url: '/sites/MWC/Lists/General Contractors/AllItems.aspx' },
    { key: 'architects', label: 'Architectural Firms', url: '/sites/MWC/Lists/Architects/AllItems.aspx' },
    { key: 'products', label: 'Product Catalog', url: '/sites/MWC/Lists/Products/AllItems.aspx' }
  ]
};
