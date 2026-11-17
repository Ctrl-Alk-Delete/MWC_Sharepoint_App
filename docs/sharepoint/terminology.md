# MWC names and terminology

Recommended vocabulary for design and implementation, based on the
[schema export](schema/mwc/raw/mwc-schema-export.json) captured November 17, 2026
at 19:13 UTC. These are application naming recommendations, not SharePoint renames
or an approved data migration. The export contains all ten requested sources:
two document libraries, eight lists, and 1,099 field definitions including system
fields. It contains no sample records; business meanings that need confirmation
are called out below.

## Core vocabulary

Use **Job** for awarded work and **Estimate** for bidding/estimating work. Use
**Job Workspace** for the combined screen showing a job's details, documents,
contacts, specifications, order items, and notes. "Project" can remain in existing
SharePoint names, but should not be a second application name for the same job.
The awarded-versus-bidding distinction is a proposed business convention, not
something the schema alone establishes for every record.

| UI collection | One record / code entity | Existing SharePoint source | Meaning and limits |
|---|---|---|---|
| Jobs; Active Jobs for a filtered view | Job | Active Projects | A `Job Folder` Document Set and its metadata; documents are children, not separate jobs. |
| Estimates | Estimate | Estimates | An `Estimate Folder` Document Set and its metadata; documents are children. |
| Contact Directory | Contact | Contacts | Reusable contact details, with a lookup to a general contractor. Contact Name is a proposed UI label for `Title`. |
| Job Contacts | JobContact | Job Contacts | Job-specific contact details. This list has no lookup to Contacts; do not describe it as a proven assignment/junction table. |
| Job Specifications | JobSpecification | JobSpecifications | A product/material specification item, including mark and review status. This is a list record, not a specification document. |
| Order Items | OrderItem | OrderList | A job-associated ordering record with product, quantity, vendor, PO, and dates. Treating each row as an order item is a working convention pending sample review. |
| Job Notes | JobNote | Notes | A job-associated note with resolution text and a hide flag. |
| General Contractors | GeneralContractor | General Contractors | Contractor organizations; not individual contact people. |
| Architectural Firms | ArchitecturalFirm | Architects | Proposed organization label, based on the title/address structure and job lookup; confirm these are firms rather than individual architects. |
| Product Catalog | Product | Products | Reusable product records, with brand lookup, unit, and unit price. |

Use singular PascalCase for TypeScript types/components (`Job`, `JobContact`,
`JobWorkspace`), camelCase for properties (`jobNumber`, `contactName`), and
human-readable labels in the UI (`Job Number`, `Contact Name`). Preserve existing
SharePoint titles, GUIDs, internal field names, and stored choice values in the
data-access layer. Configure source GUIDs per environment; list titles are useful
for documentation, but should not be the application's only source identity.

## Identity and relationships

| Term | Recommended application property | Exact source field | Rule |
|---|---|---|---|
| SharePoint Item ID | `itemId` | `ID`, within its list/library | Technical record identity; include the source ID when combining sources. |
| Job Number | `jobNumber` | Active Projects: `Job_x0020_Number`; Job Contacts, JobSpecifications, OrderList, Notes: `JobNumber` | Proposed business join key. These fields are Text, not lookup relationships. Preserve leading zeros and formatting. |
| Job Name | `jobName` | Active Projects: `Job_x0020_Name` | Human-readable job name; separate from folder name and item ID. |
| Estimate Number | `estimateNumber` | Estimates: `ProjectNumber` | Despite its internal name, its exported display label is **Estimate Number**. |
| Legacy Project Number | `legacyProjectNumber` | Both libraries: `Project_x0020_Number` | Temporary application alias pending confirmation. It is a separate field; do not equate it with Job Number or Estimate Number. |
| Folder Name / File Name | `folderName` / `fileName` | `FileLeafRef` | Choose label by record kind. Do not assume it is the job name or business number. |
| PO Number | `purchaseOrderNumber` | OrderList: `PO` | Text reference. No separate purchase-order header source or uniqueness rule is established by this export. |
| Product Number | `productNumber` | Products: `Product_x0020_Number`; JobSpecifications and OrderList: `ProductNumber` | Business product reference; not a proven unique key or lookup. |

The Job Number fields do not enforce uniqueness and are not required at the list
level. The Job Folder content type requires `FileLeafRef`, but not Job Number.
The schema also shares Job Number from the Job Folder Document Set to its
documents. Therefore, a library-wide Job Number match can include documents as
well as the parent job. Select the Job Folder content type when constructing job
records; select the Estimate Folder content type for estimate records. Store each
content type ID from the export and match derived types deliberately if supported.

Before enabling cross-list joins, inspect sample values for blanks, duplicate
parent jobs, whitespace, prefixes, and formatting differences. Do not silently
strip punctuation or convert numbers to numeric values. There is no explicit
estimate-to-job lookup in the exported fields; an awarded estimate's conversion
or link to a job needs separate confirmation.

| Relationship | Evidence in schema | Application interpretation |
|---|---|---|
| Job → General Contractor | `Contractor`, single lookup to General Contractors / `Title` | `generalContractorId` plus a display name. |
| Job → Architectural Firm | `Architect`, single lookup to Architects / `Title` | `architecturalFirmId` plus a display name; firm terminology remains proposed. |
| Estimate → General Contractors | `Company`, **multi-value** lookup to General Contractors / `Title` | `generalContractorIds`, an array. Do not flatten to one contractor or imply an awarded contractor. |
| Contact → General Contractor | `Company`, single lookup to General Contractors / `Title` | `generalContractorId`; Company is not a generic vendor field here. |
| Job → contacts/specifications/order items/notes | Text Job Number fields above | Application-level association, requiring data validation. |
| Product → Brand | `Brand`, lookup to list ID `691216c1-ccea-4fb1-b2b5-33f04380eedc`, showing `Brand_x0020_Name` | Referenced brand source is outside this export. A formatting URL points to `/Lists/Brands`; its schema/name has not been verified. |
| Specification/order item → Product | Product-related text columns | No Product lookup is present. Treat these as copied/free-text attributes until actual behavior is confirmed. |
| Job Contact → Contact Directory | No contact lookup present | Matching names/emails is not an established foreign key. |

## Field labels and application mappings

### Job and estimate details

| UI label | Application property | SharePoint internal name / source |
|---|---|---|
| General Contractor | `generalContractorId` | Job: `Contractor` |
| General Contractors | `generalContractorIds` | Estimate: `Company` (multi-value) |
| Architectural Firm | `architecturalFirmId` | Job: `Architect` |
| Job Status | `jobStatus` | Job: `Status` |
| Estimate Status | `estimateStatus` | Estimate: `Status` |
| Drafter | `drafter` | Job: `Drafter` (Choice, not a Person field) |
| Installation Date | `installationDate` | Job: `Install_x0020_Date` |
| Base Contract Amount | `baseContractAmount` | Job: `BaseContractAmount` |
| Bid Due Date | `bidDueDate` | Estimate: `DueDate` |
| Start Date | `startDate` | Estimate: `StartDate`; meaning needs confirmation |
| Importance | `importance` | Estimate: `Importance`; values `1`, `2`, `3`, with no priority meaning defined |
| Street Address | `streetAddress` | Job: `Street_x0020_Address`; Estimate: `Street`; Architectural Firm: `StreetAddress` |
| Suite(s) | `suites` | Libraries and Architectural Firms: `Suite_x0028_s_x0029_` |
| ZIP Code | `postalCode` | Job/Architectural Firm: `Zip`; Estimate: `ZipCode` |
| Tax Treatment | `taxTreatment` | Job: `Tax`; stored values `No Tax`, `Tax` |
| Approved Shop Drawings | `approvedShopDrawings` | Job: `ApprovedShopDrawings` Boolean; exact workflow meaning needs confirmation |
| Tax Exemption Form Received | `taxExemptFormReceived` | Job: `TaxExemptFormReceived` Boolean |
| In-Wall Brackets Installed | `inWallsInstalled` | Job: `InWallsInstalled`; proposed interpretation, confirm scope |
| Quartz Material Reserved | `quartzMaterialReserved` | Job: `QuartzMaterialReserved` Boolean |
| Long Lead Times | `longLeadTimes` | Job: `LongLeadTimes` Boolean |

Do not invent an Estimate Name field: the library has `Title` and `FileLeafRef`,
but no dedicated estimate-name column. Its Document Set hides `Title`; inspect
sample folder names before choosing the UI heading convention.

### Contacts, specifications, orders, and products

| UI label | Application property | SharePoint internal name / source |
|---|---|---|
| Contact Name | `contactName` | Contact Directory: `Title` (proposed); Job Contacts: `ContactName` |
| Email | `email` | Contact Directory: `field_2`; Job Contacts: `Email` |
| Phone | `phone` | Contact Directory: `field_3`; Job Contacts: `Phone` |
| Role | `role` | Contact Directory: `field_4` (Choice); Job Contacts: `Role` (Text) |
| Project Role (existing calculated field) | `projectRole` | Contact Directory: `Project_x0020_Role`, formula `=field_4`; derived, not a second editable role |
| Specification Mark | `mark` | JobSpecifications: `Mark`; exact convention needs sample review |
| Specification Status | `specificationStatus` | JobSpecifications: `Status` |
| Order Status | `orderStatus` | OrderList: `Status` |
| Quantity | `quantityText` | OrderList: `Qty` is **Text**; do not assume numeric arithmetic is safe |
| Vendor | `vendorName` | OrderList: `Vendor` is Text; distinct from the General Contractor lookup |
| Date Ordered / Date Received / Pickup Date | `dateOrdered` / `dateReceived` / `pickupDate` | OrderList: `DateOrdered` / `DateReceived` / `PickupDate` |
| Product Name | `productName` | Products: `Product_x0020_Name`; specifications/orders: `ProductName` |
| Product Type | `productType` | Products: `Product_x0020_Type`; specifications/orders: `ProductType` |
| Brand | `brandId` / `brandName` | Products: `Brand` lookup; specifications/orders: `Brand` Text |
| Finish / Size / Unit | `finish` / `size` / `unit` | Same-name text fields where present; specifications have no Unit field |
| Unit Price | `unitPrice` | Products: `Unit_x0020_Price` Currency; currency/unit/recency need business confirmation |
| Note | `noteText` | Notes/specifications/orders/products/Jobs: `Note`; Estimates: `Notes`; text versus multiline varies by source |
| Resolution | `resolutionText` | Notes: `Resolution`; text alone does not establish a resolved status |
| Hide Note | `isHidden` | Notes: `Hide`; do not relabel as Archived or Resolved without confirmation |
| Completed Job | `isJobCompleted` | Specifications/orders: `CompletedJob`; synchronization with job status is unverified |

Company-name labels should be contextual: General Contractors / `Title` becomes
**General Contractor Name**; Architects / `Title` becomes **Firm Name** if the firm
interpretation is confirmed. Avoid a universal `Title` label. Products already has
a dedicated Product Name; do not use its generic `Title` instead. Preserve `Flag`
on specifications as **Flag** until its intended action/meaning is established.

## Status vocabulary

Keep separate properties and filters for these four workflows. These are the
actual stored values, with XML entities decoded for reading:

| Workflow | Stored values |
|---|---|
| Job Status | `0 Recurring`, `1 Drafting`, `2 Out For Review`, `2.1 Revise & Resubmit`, `3 Need To Measure`, `4 Production`, `5 Complete` |
| Estimate Status | `Not Started`, `In Progress`, `Ready for Review`, `Completed`, `Deferred`, `See note`, `Awarded` |
| Specification Status | `TBD`, `Out For Review`, `Approved`, `Rejected`, `Changed`, `See Note`, `Sample In Hand`, `Sample Ordered`, `For Reference` |
| Order Status | `Not Ordered`, `Ordered`, `Received`, `Hold`, `See Note`, `In-Stock`, `Returned` |

The UI may present a mapped label such as **Drafting** for `1 Drafting`, but writes
must preserve the stored value. Preserve the numeric job-status ordering; do not
sort it alphabetically. Recurring is not proven to be an ordinary sequential
workflow stage. Estimate Completed, Job Complete, and Order Received are different
events. Choice lists describe allowed values, not transition rules.

## Screen and component vocabulary

Recommended sections: **Jobs**, **Estimates**, **Contact Directory**, **General
Contractors**, **Architectural Firms**, and **Product Catalog**. Within a Job
Workspace use **Overview**, **Documents**, **Contacts**, **Specifications**,
**Order Items**, and **Notes**. In that context "Contacts" means Job Contacts;
the global directory is explicitly "Contact Directory."

Use **Table**, **Cards**, **Calendar**, and **Grouped View** for presentation modes.
Reserve **SharePoint View** for a saved view from the source library/list. A
Document is a file; a Document Set is the job/estimate container; a Folder is an
ordinary folder unless its content type establishes otherwise. **Document Type**
is the job document classification field (`Document_x0020_Type`), not the same
as the SharePoint content type.

Do not define Active Jobs merely as "everything in Active Projects": the library
has a Complete view, and its `1 Active Projects` view groups/sorts without a status
filter. A proposed active filter is Job Folder records excluding `5 Complete`;
confirm treatment of blanks and recurring jobs before implementation.

## Review findings and remaining decisions

- Schema review is complete; sample-data/workflow validation is still pending.
  The export cannot prove row cardinality, number formats, completeness, or
  the actual use of Title, Mark, Flag, and PO.
- Confirm Job versus Project as the UI business term; existing sources use both.
  Until confirmed, the mappings above provide a consistent design vocabulary.
- Confirm estimate-to-job conversion and the meaning of both libraries'
  `Project_x0020_Number` fields. Never merge the three different number concepts
  simply because their technical names resemble each other.
- Confirm whether Job Contacts are snapshots, manually entered contacts, or copies
  maintained by automation. No Contact Directory relationship is enforced.
- Confirm whether OrderList rows are individual order items and whether several
  rows share a PO. Avoid a purchase-order header model until verified.
- Export the referenced brand source if brand management is in scope. Product
  formatting also links to Material Invoices for Find Pricing; that library was
  not exported and the link does not establish a price-history relationship.
- Existing navigation/formatting helper fields (`InfoCard`, `JobInfoCard`,
  `Properties`, `Directions`, `FindPricing`, `TestViewLink`) should not automatically
  become business entities or editable UI inputs. Preserve existing functionality
  while deciding which actions the web part should reproduce.
- System, compliance, and migration fields such as `_OldID` are technical metadata.
  Their existence does not make them business keys. Some business fields are
  hidden by the content type even when visible at list level; respect that
  distinction when designing forms.

No SharePoint names, columns, choice values, or content types were changed by this
review. This vocabulary document is the proposed shared reference for subsequent
wireframes and SPFx models.
